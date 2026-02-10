import os
import sys
import traceback
import re
import json
from pathlib import Path
from dotenv import load_dotenv
import aiohttp
import io
import msal

from microsoft_agents.hosting.core import (
    AgentApplication,
    TurnState,
    TurnContext,
    MemoryStorage,
)
from microsoft_agents.activity import (
    load_configuration_from_env,
    Activity,
    ActivityTypes,
    Attachment,
)
from microsoft_agents.hosting.aiohttp import CloudAdapter
from microsoft_agents.authentication.msal import MsalConnectionManager
from openai import AzureOpenAI
from azure.identity import AzureCliCredential, get_bearer_token_provider

from config import Config

# Load .env from project root (one level up from src/)
env_path = Path(__file__).resolve().parent.parent / ".env"
print(f"[agent] Loading .env from: {env_path} (exists: {env_path.exists()})")
load_dotenv(dotenv_path=env_path)

# Load configuration
config = Config(os.environ)
print(f"[agent] Azure OpenAI endpoint: {config.azure_openai_endpoint}")
print(f"[agent] Azure OpenAI deployment: {config.azure_openai_deployment_name}")
agents_sdk_config = load_configuration_from_env(os.environ)

# Use Azure CLI credential for Entra ID auth (key-based auth is disabled)
# Ensure Azure CLI is on PATH for the debug process
az_cli_path = r"C:\Program Files\Microsoft SDKs\Azure\CLI2\wbin"
if az_cli_path not in os.environ.get("PATH", ""):
    os.environ["PATH"] = az_cli_path + ";" + os.environ.get("PATH", "")
    print(f"[agent] Added Azure CLI to PATH")

print("[agent] Initializing AzureCliCredential...")
credential = AzureCliCredential(process_timeout=30)  # Increased timeout for slow CLI
token_provider = get_bearer_token_provider(
    credential, "https://cognitiveservices.azure.com/.default"
)
print("[agent] AzureCliCredential ready.")

client = AzureOpenAI(
    api_version="2024-12-01-preview",
    azure_ad_token_provider=token_provider,
    azure_endpoint=config.azure_openai_endpoint,
    azure_deployment=config.azure_openai_deployment_name,
)
print("[agent] AzureOpenAI client initialized.")

system_prompt = """You are an AI case management agent. You help users create and manage cases.

When a user says "create case", "new case", or similar:
- Respond with a brief acknowledgment
- The system will show them a button to open the Case Workspace where they can upload files and fill in details

When a user asks about a case (e.g., "what's in case CASE-2026-0042"):
- Look up the case details and uploaded files
- Summarize the case information and any file analysis

For general questions, respond helpfully."""

# =====================================================
# In-memory case store (shared with app.py routes)
# =====================================================
# Format: { "CASE-2026-0001": { "title": ..., "files": [...], "analysis": ... } }
case_store = {}

# =====================================================
# Graph API Integration for OneDrive/SharePoint Files
# =====================================================

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"

# Get credentials from environment for OBO flow
BOT_CLIENT_ID = os.environ.get("CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTID", "")
BOT_CLIENT_SECRET = os.environ.get("CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTSECRET", "")
BOT_TENANT_ID = os.environ.get("CONNECTIONS__SERVICE_CONNECTION__SETTINGS__TENANTID", "")


async def exchange_token_for_graph(sso_token: str) -> str | None:
    """
    Exchange SSO token for Graph API token using On-Behalf-Of flow.
    Returns Graph access token or None if exchange fails.
    """
    if not all([BOT_CLIENT_ID, BOT_CLIENT_SECRET, BOT_TENANT_ID]):
        print("[agent] Missing credentials for OBO token exchange")
        return None
    
    authority = f"https://login.microsoftonline.com/{BOT_TENANT_ID}"
    app = msal.ConfidentialClientApplication(
        BOT_CLIENT_ID,
        authority=authority,
        client_credential=BOT_CLIENT_SECRET,
    )
    
    result = app.acquire_token_on_behalf_of(
        user_assertion=sso_token,
        scopes=["https://graph.microsoft.com/Files.Read.All", "https://graph.microsoft.com/Sites.Read.All"]
    )
    
    if "access_token" in result:
        print("[agent] Successfully exchanged token for Graph API")
        return result["access_token"]
    else:
        error = result.get("error_description", result.get("error", "Unknown error"))
        print(f"[agent] Token exchange failed: {error}")
        return None


async def search_onedrive_files(graph_token: str, search_query: str) -> list[dict]:
    """
    Search user's OneDrive for files matching the query.
    Returns list of file metadata.
    """
    headers = {"Authorization": f"Bearer {graph_token}"}
    
    # Search in user's OneDrive
    search_url = f"{GRAPH_BASE_URL}/me/drive/root/search(q='{search_query}')"
    
    async with aiohttp.ClientSession() as session:
        async with session.get(search_url, headers=headers) as response:
            if response.status == 200:
                data = await response.json()
                files = data.get("value", [])
                print(f"[agent] Found {len(files)} files matching '{search_query}'")
                return files
            else:
                error_text = await response.text()
                print(f"[agent] OneDrive search failed: {response.status} - {error_text}")
                return []


async def get_recent_files(graph_token: str, limit: int = 10) -> list[dict]:
    """Get user's recently accessed files."""
    headers = {"Authorization": f"Bearer {graph_token}"}
    
    url = f"{GRAPH_BASE_URL}/me/drive/recent?$top={limit}"
    
    async with aiohttp.ClientSession() as session:
        async with session.get(url, headers=headers) as response:
            if response.status == 200:
                data = await response.json()
                return data.get("value", [])
            return []


async def download_graph_file(graph_token: str, file_id: str) -> tuple[str, bytes]:
    """
    Download file content from OneDrive using file ID.
    Returns (filename, file_bytes).
    """
    headers = {"Authorization": f"Bearer {graph_token}"}
    
    # Get file metadata first
    meta_url = f"{GRAPH_BASE_URL}/me/drive/items/{file_id}"
    async with aiohttp.ClientSession() as session:
        async with session.get(meta_url, headers=headers) as response:
            if response.status != 200:
                return ("", b"")
            metadata = await response.json()
            filename = metadata.get("name", "file")
        
        # Download file content
        download_url = f"{GRAPH_BASE_URL}/me/drive/items/{file_id}/content"
        async with session.get(download_url, headers=headers) as response:
            if response.status == 200:
                file_bytes = await response.read()
                print(f"[agent] Downloaded {filename}: {len(file_bytes)} bytes")
                return (filename, file_bytes)
            return (filename, b"")


def extract_file_reference(text: str) -> str | None:
    """
    Extract potential file name/reference from user message.
    Looks for patterns like "my report.pdf", "the budget file", etc.
    """
    # Pattern for explicit filenames with extensions
    file_pattern = r'[\w\-\s]+\.(pdf|docx?|xlsx?|pptx?|txt|csv|json|md)'
    match = re.search(file_pattern, text, re.IGNORECASE)
    if match:
        return match.group(0).strip()
    
    # Pattern for "my <filename>" or "the <filename>"
    ref_pattern = r'(?:my|the|this)\s+([\w\-\s]+?(?:file|document|report|spreadsheet|presentation))'
    match = re.search(ref_pattern, text, re.IGNORECASE)
    if match:
        return match.group(1).strip()
    
    return None


async def get_sso_token_from_context(context: TurnContext) -> str | None:
    """
    Extract SSO token from the activity context.
    M365 Copilot may include token in different locations.
    """
    # Check channel data for SSO token
    channel_data = context.activity.channel_data or {}
    
    # Teams SSO token location
    if "token" in channel_data:
        return channel_data["token"]
    
    # Check for authorization header in service URL token (advanced)
    if hasattr(context.activity, 'service_url'):
        # Token might be passed differently - check activity properties
        pass
    
    # For M365 Copilot, we may need to trigger consent flow
    # This returns None if no token available
    return None


async def get_app_only_graph_token() -> str | None:
    """
    Get Graph API token using application credentials (client credentials flow).
    This allows accessing tenant-wide SharePoint sites if configured.
    Requires: Sites.Read.All Application permission.
    """
    if not all([BOT_CLIENT_ID, BOT_CLIENT_SECRET, BOT_TENANT_ID]):
        print("[agent] Missing credentials for app-only auth")
        return None
    
    authority = f"https://login.microsoftonline.com/{BOT_TENANT_ID}"
    app = msal.ConfidentialClientApplication(
        BOT_CLIENT_ID,
        authority=authority,
        client_credential=BOT_CLIENT_SECRET,
    )
    
    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )
    
    if "access_token" in result:
        print("[agent] Got app-only Graph token")
        return result["access_token"]
    else:
        error = result.get("error_description", result.get("error", "Unknown error"))
        print(f"[agent] App-only token failed: {error}")
        return None


def extract_sharepoint_url(text: str) -> str | None:
    """
    Extract SharePoint or OneDrive URL from message text.
    Users can paste a link to share their file with the agent.
    """
    # SharePoint/OneDrive URL patterns
    patterns = [
        r'https?://[a-zA-Z0-9\-]+\.sharepoint\.com/[^\s]+',
        r'https?://[a-zA-Z0-9\-]+\-my\.sharepoint\.com/[^\s]+',
        r'https?://onedrive\.live\.com/[^\s]+',
    ]
    
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(0)
    
    return None


async def download_file_from_sharepoint_url(graph_token: str, sharepoint_url: str) -> tuple[str, bytes]:
    """
    Download file from SharePoint/OneDrive URL using Graph API.
    Requires Sites.Read.All application permission.
    """
    headers = {"Authorization": f"Bearer {graph_token}"}
    
    # Convert SharePoint URL to Graph API endpoint
    # SharePoint URLs: https://tenant.sharepoint.com/sites/sitename/Shared Documents/file.docx
    # Graph API: /sites/{hostname}:/sites/{sitename}:/drive/root:/Shared Documents/file.docx:/content
    
    # For simplicity, use the shares endpoint which works with sharing links
    import base64
    encoded_url = base64.b64encode(sharepoint_url.encode()).decode().rstrip("=").replace("/", "_").replace("+", "-")
    shares_url = f"{GRAPH_BASE_URL}/shares/u!{encoded_url}/driveItem"
    
    async with aiohttp.ClientSession() as session:
        async with session.get(shares_url, headers=headers) as response:
            if response.status == 200:
                item_data = await response.json()
                filename = item_data.get("name", "file")
                download_url = item_data.get("@microsoft.graph.downloadUrl")
                
                if download_url:
                    async with session.get(download_url) as dl_response:
                        if dl_response.status == 200:
                            file_bytes = await dl_response.read()
                            print(f"[agent] Downloaded from SharePoint: {filename} ({len(file_bytes)} bytes)")
                            return (filename, file_bytes)
            else:
                error = await response.text()
                print(f"[agent] SharePoint download failed: {response.status} - {error}")
    
    return ("", b"")


# Define storage and application
storage = MemoryStorage()
connection_manager = MsalConnectionManager(**agents_sdk_config)
adapter = CloudAdapter(connection_manager=connection_manager)

agent_app = AgentApplication[TurnState](
    storage=storage, 
    adapter=adapter, 
    **agents_sdk_config
)

@agent_app.conversation_update("membersAdded")
async def on_members_added(context: TurnContext, _state: TurnState):
    print("[agent] Members added event received.")
    await context.send_activity("Hi there! I'm an agent to chat with you.")


# Handle typing indicator - just acknowledge, no action needed
@agent_app.activity(ActivityTypes.typing)
async def on_typing(context: TurnContext, _state: TurnState):
    # Silently ignore typing indicators
    pass


# Get bot endpoint for tab URL (fallback to localhost for local dev)
BOT_ENDPOINT = os.environ.get("BOT_ENDPOINT", "http://localhost:3978")

# Teams deep link to open the static tab INSIDE Teams (not in external browser)
# Format: https://teams.microsoft.com/l/entity/{appId}/{entityId}
TEAMS_APP_ID = os.environ.get("TEAMS_APP_ID", "")
TAB_DEEP_LINK = f"https://teams.microsoft.com/l/entity/{TEAMS_APP_ID}/caseWorkspace" if TEAMS_APP_ID else f"{BOT_ENDPOINT}/tab"
print(f"[agent] Tab deep link: {TAB_DEEP_LINK}")


async def download_file_content(attachment) -> tuple[str, str, bytes]:
    """
    Download file from Teams attachment.
    Returns: (filename, content_type, file_bytes)
    """
    # Teams file attachments have downloadUrl in content
    if hasattr(attachment, 'content') and attachment.content:
        content = attachment.content
        if isinstance(content, dict):
            download_url = content.get('downloadUrl')
            if download_url:
                async with aiohttp.ClientSession() as session:
                    async with session.get(download_url) as response:
                        file_bytes = await response.read()
                        return (attachment.name or "file", attachment.content_type or "", file_bytes)
    
    # Fallback for direct content_url (other channels)
    if hasattr(attachment, 'content_url') and attachment.content_url:
        async with aiohttp.ClientSession() as session:
            async with session.get(attachment.content_url) as response:
                file_bytes = await response.read()
                return (attachment.name or "file", attachment.content_type or "", file_bytes)
    
    return (attachment.name or "file", "", b"")


def extract_text_from_file(filename: str, content_type: str, file_bytes: bytes) -> str:
    """
    Extract text content from various file types.
    For binary formats, returns a placeholder - extend as needed.
    """
    filename_lower = filename.lower()
    
    # Plain text files
    if filename_lower.endswith(('.txt', '.md', '.csv', '.json', '.xml', '.html', '.log')):
        try:
            return file_bytes.decode('utf-8')
        except UnicodeDecodeError:
            return file_bytes.decode('latin-1', errors='ignore')
    
    # For PDF, DOCX, XLSX - you'd need additional libraries:
    # - PyPDF2 or pdfplumber for PDF
    # - python-docx for DOCX
    # - openpyxl for XLSX
    
    if filename_lower.endswith('.pdf'):
        return f"[PDF file: {filename} - {len(file_bytes)} bytes. Install PyPDF2 for text extraction]"
    
    if filename_lower.endswith('.docx'):
        return f"[Word document: {filename} - {len(file_bytes)} bytes. Install python-docx for text extraction]"
    
    if filename_lower.endswith(('.xlsx', '.xls')):
        return f"[Excel file: {filename} - {len(file_bytes)} bytes. Install openpyxl for text extraction]"
    
    if filename_lower.endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp')):
        return f"[Image file: {filename} - {len(file_bytes)} bytes. Use GPT-4 Vision for image analysis]"
    
    # Unknown format
    return f"[Binary file: {filename} - {len(file_bytes)} bytes]"


def create_adaptive_card_response(user_question: str, answer: str, show_create_case: bool = False) -> Activity:
    """Wrap the AI response in an Adaptive Card with optional case workspace button.
    
    Uses Action.Submit with task/fetch to open Case Workspace as a Teams modal dialog.
    Note: task/fetch is Teams-only. In M365 Copilot, users access the workspace via the static tab.
    """
    body = [
        {
            "type": "TextBlock",
            "text": answer,
            "wrap": True,
        },
    ]
    
    actions = []
    
    if show_create_case:
        actions.append({
            "type": "Action.Submit",
            "title": "📋 Open Case Workspace",
            "data": {
                "msteams": {"type": "task/fetch"},
                "action": "openWorkspace"
            }
        })
    else:
        # Show expandable workspace summary
        actions.append({
            "type": "Action.ShowCard",
            "title": "📋 Case Workspace",
            "card": {
                "type": "AdaptiveCard",
                "body": [
                    {
                        "type": "ColumnSet",
                        "columns": [
                            {
                                "type": "Column",
                                "width": "stretch",
                                "items": [
                                    {
                                        "type": "TextBlock",
                                        "text": "📊 Case Overview",
                                        "weight": "Bolder",
                                        "size": "Medium",
                                    },
                                    {
                                        "type": "FactSet",
                                        "facts": [
                                            {"title": "Active Cases", "value": str(len(case_store))},
                                            {"title": "Status", "value": "🟢 Ready"},
                                        ],
                                    },
                                ],
                            },
                        ],
                    },
                ],
                "actions": [
                    {
                        "type": "Action.Submit",
                        "title": "Open Full Workspace",
                        "data": {
                            "msteams": {"type": "task/fetch"},
                            "action": "openWorkspace"
                        }
                    },
                ],
            },
        })

    card = {
        "type": "AdaptiveCard",
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "version": "1.5",
        "body": body,
        "actions": actions,
    }

    attachment = Attachment(
        content_type="application/vnd.microsoft.card.adaptive",
        content=card,
    )

    activity = Activity(type=ActivityTypes.message, attachments=[attachment])
    return activity


# Handle task/fetch and task/submit invokes
@agent_app.activity(ActivityTypes.invoke)
async def on_invoke(context: TurnContext, _state: TurnState):
    """Handle invoke activities like task/fetch and task/submit."""
    invoke_name = context.activity.name
    print(f"[agent] Invoke received: {invoke_name}")
    
    if invoke_name == "task/fetch":
        # Return task module response with the workspace tab
        task_info = {
            "task": {
                "type": "continue",
                "value": {
                    "title": "Case Workspace",
                    "height": "large",
                    "width": "large",
                    "url": f"{BOT_ENDPOINT}/tab"
                }
            }
        }
        await context.send_activity(Activity(
            type=ActivityTypes.invoke_response,
            value={"status": 200, "body": task_info}
        ))
        return
    
    if invoke_name == "task/submit":
        # User submitted case from Task Module
        submit_data = context.activity.value or {}
        data = submit_data.get("data", submit_data)
        case_id = data.get("caseId", "")
        title = data.get("title", "")
        status = data.get("status", "")
        
        print(f"[agent] Task/submit: caseId={case_id}, title={title}, status={status}")
        
        if case_id and case_id in case_store:
            case = case_store[case_id]
            files_count = len(case.get("files", []))
            file_names = ", ".join([f["name"] for f in case.get("files", [])])
            
            # Analyze files with AI
            analysis_text = ""
            if case.get("file_contents"):
                file_context = "\n".join(case["file_contents"])
                print(f"[agent] Analyzing {files_count} file(s) for case {case_id}...")
                
                try:
                    result = client.chat.completions.create(
                        messages=[
                            {"role": "system", "content": system_prompt},
                            {"role": "user", "content": f"A case has been submitted with title '{title}' and description '{case.get('description', '')}'. "
                             f"Priority: {case.get('priority', 'medium')}.\n\n"
                             f"The following files were uploaded:\n{file_context}\n\n"
                             "Please provide a summary analysis of the case and the uploaded files."},
                        ],
                        model="",
                    )
                    analysis_text = result.choices[0].message.content or ""
                except Exception as e:
                    print(f"[agent] AI analysis error: {e}")
                    analysis_text = f"Case created with {files_count} file(s). Analysis pending."
            
            # Send summary back to chat
            summary = (
                f"✅ **Case Submitted: {title}**\n\n"
                f"📋 Case ID: `{case_id}`\n"
                f"📁 Files: {file_names or 'None'} ({files_count} file(s))\n"
                f"🔴 Priority: {case.get('priority', 'medium').title()}\n\n"
            )
            
            if analysis_text:
                summary += f"🤖 **AI Analysis:**\n{analysis_text}"
            
            await context.send_activity(summary)
        
        # Close the task module
        await context.send_activity(Activity(
            type=ActivityTypes.invoke_response,
            value={"status": 200, "body": {"task": {"type": "message", "value": "Case submitted!"}}}
        ))
        return
    
    # Default invoke response
    await context.send_activity(Activity(
        type=ActivityTypes.invoke_response,
        value={"status": 200, "body": {}}
    ))


# Listen for ANY message to be received. MUST BE AFTER ANY OTHER MESSAGE HANDLERS
@agent_app.activity(ActivityTypes.message)
async def on_message(context: TurnContext, _state: TurnState):
    user_text = context.activity.text or ""
    user_text_lower = user_text.lower().strip()
    
    print(f"[agent] === MESSAGE: {user_text} ===")
    
    # =====================================================
    # "Create case" flow - show button to open workspace
    # =====================================================
    create_case_triggers = ["create case", "new case", "open case", "start case", "create a case", "make a case"]
    if any(trigger in user_text_lower for trigger in create_case_triggers):
        card_activity = create_adaptive_card_response(
            user_text,
            "📋 I'll help you create a new case! Click the button below to open the Case Workspace where you can:\n\n"
            "- **Upload documents** (PDF, Word, Excel, etc.)\n"
            "- **Fill in case details** (title, description, priority)\n"
            "- **Submit for AI analysis**\n\n"
            "I'll analyze your files and provide a summary once submitted.",
            show_create_case=True
        )
        await context.send_activity(card_activity)
        return
    
    # =====================================================
    # Case lookup - "what's in case CASE-2026-XXXX"
    # =====================================================
    case_lookup = re.search(r'CASE-\d{4}-\d{4}', user_text, re.IGNORECASE)
    if case_lookup:
        case_id = case_lookup.group(0).upper()
        if case_id in case_store:
            case = case_store[case_id]
            files_list = "\n".join([f"- {f['name']} ({f['size']} bytes)" for f in case.get("files", [])]) or "No files"
            
            case_summary = (
                f"📋 **{case.get('title', 'Untitled Case')}**\n\n"
                f"Case ID: `{case_id}`\n"
                f"Priority: {case.get('priority', 'medium').title()}\n"
                f"Description: {case.get('description', 'N/A')}\n\n"
                f"📁 **Files:**\n{files_list}\n\n"
            )
            
            if case.get("file_contents"):
                # Let AI analyze the case
                file_context = "\n".join(case["file_contents"])
                try:
                    result = client.chat.completions.create(
                        messages=[
                            {"role": "system", "content": system_prompt},
                            {"role": "user", "content": f"The user is asking about case '{case_id}': {user_text}\n\n"
                             f"Case title: {case.get('title', '')}\n"
                             f"Case description: {case.get('description', '')}\n"
                             f"Files:\n{file_context}\n\n"
                             "Please respond to their question about this case."},
                        ],
                        model="",
                    )
                    ai_response = result.choices[0].message.content or ""
                    case_summary += f"🤖 **AI Analysis:**\n{ai_response}"
                except Exception as e:
                    print(f"[agent] AI analysis error: {e}")
            
            await context.send_activity(case_summary)
            return
        else:
            await context.send_activity(f"Case `{case_id}` not found. It may not have been created yet.")
            return
    
    # =====================================================
    # List cases
    # =====================================================
    if any(kw in user_text_lower for kw in ["list cases", "my cases", "show cases", "all cases"]):
        if case_store:
            cases_text = "📋 **Your Cases:**\n\n"
            for cid, case in case_store.items():
                files_count = len(case.get("files", []))
                cases_text += f"- `{cid}` - {case.get('title', 'Untitled')} ({files_count} files, {case.get('priority', 'medium')} priority)\n"
            await context.send_activity(cases_text)
        else:
            await context.send_activity("No cases found. Say **'create case'** to get started!")
        return
    
    # =====================================================
    # Default: Chat with AI
    # =====================================================
    print(f"[agent] Calling Azure OpenAI ({config.azure_openai_deployment_name})...")
    result = client.chat.completions.create(
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_text},
        ],
        model="",
    )
    
    answer = result.choices[0].message.content or ""
    print(f"[agent] Response ({len(answer)} chars): {answer[:100]}...")

    card_activity = create_adaptive_card_response(user_text, answer)
    await context.send_activity(card_activity)

@agent_app.error
async def on_error(context: TurnContext, error: Exception):
    # This check writes out errors to console log .vs. app insights.
    # NOTE: In production environment, you should consider logging this to Azure
    #       application insights.
    print(f"\n [on_turn_error] unhandled error: {error}", file=sys.stderr)
    traceback.print_exc()

    # Send a message to the user
    await context.send_activity("The agent encountered an error or bug.")
