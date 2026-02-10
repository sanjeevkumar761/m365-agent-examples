# Custom Engine Agent Architecture

This document describes the architecture of the Custom Engine Agent for Microsoft 365 and Teams, featuring **file upload via Task Module** and **AI-powered case analysis**.

## Overview

```
┌─────────────────────────────────────────────────────────────────────────────┐
│                              Microsoft 365                                   │
│  ┌─────────────────┐    ┌─────────────────┐    ┌─────────────────┐         │
│  │   M365 Copilot  │    │   Teams Client  │    │   Teams Web     │         │
│  └────────┬────────┘    └────────┬────────┘    └────────┬────────┘         │
│           │                      │                      │                   │
│           └──────────────────────┼──────────────────────┘                   │
│                                  ▼                                          │
│                    ┌─────────────────────────┐                              │
│                    │   Azure Bot Service     │                              │
│                    │   (Bot Framework)       │                              │
│                    └───────────┬─────────────┘                              │
└────────────────────────────────┼────────────────────────────────────────────┘
                                 │ HTTPS POST /api/messages
                                 ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│                           Dev Tunnel                                         │
│                    (your-tunnel.devtunnels.ms)                              │
└────────────────────────────────┬────────────────────────────────────────────┘
                                 │
                                 ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│                        Local Agent Server                                    │
│                         (localhost:3978)                                     │
│  ┌──────────────────────────────────────────────────────────────────────┐   │
│  │                         app.py (aiohttp)                             │   │
│  │  ┌─────────────┐ ┌──────────────┐ ┌──────────┐ ┌──────────────┐    │   │
│  │  │JWT Middleware│ │/api/messages │ │/tab      │ │/api/upload   │    │   │
│  │  │(M365 + anon)│ │(Bot endpoint)│ │(HTML UI) │ │/api/case     │    │   │
│  │  └──────┬──────┘ └──────┬───────┘ └──────────┘ └──────────────┘    │   │
│  │         │               │                                           │   │
│  │         ▼               ▼                                           │   │
│  │  ┌─────────────────────────────────────────────────────────────┐    │   │
│  │  │              Microsoft Agents SDK (Python)                   │    │   │
│  │  │  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐       │    │   │
│  │  │  │ CloudAdapter │  │ TurnContext  │  │ TurnState    │       │    │   │
│  │  │  └──────────────┘  └──────────────┘  └──────────────┘       │    │   │
│  │  └─────────────────────────────┬───────────────────────────────┘    │   │
│  │                                │                                     │   │
│  │                                ▼                                     │   │
│  │  ┌─────────────────────────────────────────────────────────────┐    │   │
│  │  │                      agent.py                                │    │   │
│  │  │  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐       │    │   │
│  │  │  │ Message      │  │ Invoke       │  │ Conversation │       │    │   │
│  │  │  │ Handler      │  │ Handler      │  │ Update       │       │    │   │
│  │  │  │ • create case│  │ • task/fetch │  │ Handler      │       │    │   │
│  │  │  │ • case lookup│  │ • task/submit│  │ • welcome    │       │    │   │
│  │  │  │ • list cases │  │   (AI analyze)│  │   message    │       │    │   │
│  │  │  │ • AI chat    │  │              │  │              │       │    │   │
│  │  │  └──────┬───────┘  └──────────────┘  └──────────────┘       │    │   │
│  │  │         │                                                    │    │   │
│  │  │         ▼                                                    │    │   │
│  │  │  ┌──────────────────────────────────┐                        │    │   │
│  │  │  │       case_store (in-memory)     │                        │    │   │
│  │  │  │  { "CASE-2026-0001": {           │                        │    │   │
│  │  │  │      title, description,         │                        │    │   │
│  │  │  │      priority, files[],          │                        │    │   │
│  │  │  │      file_contents[]             │                        │    │   │
│  │  │  │  }}                              │                        │    │   │
│  │  │  └──────────────────────────────────┘                        │    │   │
│  │  └──────────────────────────────────────────────────────────────┘    │   │
│  └──────────────────────────────────────────────────────────────────────┘   │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
                │
                ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│                          Azure OpenAI Service                                │
│                    (your-resource.openai.azure.com)                         │
│  ┌─────────────────────────────────────────────────────────────────────┐    │
│  │                      GPT-4 Deployment                               │    │
│  │                    (Entra ID Authentication)                        │    │
│  └─────────────────────────────────────────────────────────────────────┘    │
└─────────────────────────────────────────────────────────────────────────────┘
```

## Components

### 1. Microsoft 365 Entry Points

| Entry Point | Description |
|-------------|-------------|
| **M365 Copilot** | Accessible via m365.cloud.microsoft/chat, shows agent in the agents list. Users access the Case Workspace via the static tab. |
| **Teams Client** | Desktop/mobile Teams app. Case Workspace opens as a **Task Module modal** via `task/fetch`. |
| **Teams Web** | Browser-based Teams experience, same Task Module behavior as desktop. |

> **Important:** `Action.Submit` with `msteams.type: "task/fetch"` works in Teams but crashes M365 Copilot's Adaptive Card renderer (`Cannot add property msTeams, object is not extensible`). In M365 Copilot, the Case Workspace is accessible via the static tab at the top of the chat.

### 2. Azure Bot Service

- **Bot ID**: Set via `CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTID`
- **Tenant**: Set via `CONNECTIONS__SERVICE_CONNECTION__SETTINGS__TENANTID`
- Routes messages from M365/Teams to the agent endpoint
- Handles OAuth token exchange for bot authentication

### 3. Dev Tunnel

- Exposes local server to internet for development
- Set `BOT_ENDPOINT` in `.env` to your tunnel URL
- Configured in Azure Bot Service as messaging endpoint
- **Anti-phishing interstitial**: Dev tunnels show a "Continue" page on first access. You must visit the tunnel URL in your browser and click Continue before the Tab/Task Module will render in Teams (iframe can't interact with the interstitial).

### 4. Local Agent Server (app.py)

```
┌─────────────────────────────────────────────────┐
│  custom_jwt_middleware                          │
│  - Validates Bot Framework JWT tokens           │
│  - Allows anonymous access (Playground mode)    │
│  - Bypasses auth for /tab, /api/upload,         │
│    /api/case routes                             │
├─────────────────────────────────────────────────┤
│  Routes:                                        │
│  POST /api/messages  → Bot message handler      │
│  GET  /tab           → Case Workspace HTML      │
│                        (with CSP headers for     │
│                        iframe embedding)         │
│  POST /api/upload    → Multipart file upload    │
│  POST /api/case      → Case metadata submission │
└─────────────────────────────────────────────────┘
```

**Response Headers for `/tab`:**
- `Content-Security-Policy: frame-ancestors teams.microsoft.com *.microsoft.com ...`
- `X-Frame-Options: ALLOWALL`

These headers allow Teams to embed the page in an iframe.

### 5. Agent Logic (agent.py)

```
┌──────────────────────────────────────────────────────────────┐
│  @agent_app.conversation_update                              │
│  - Handles user joining conversation                         │
│  - Sends welcome message with capabilities overview          │
├──────────────────────────────────────────────────────────────┤
│  @agent_app.activity(ActivityTypes.invoke)                   │
│  - task/fetch → Returns Task Module with /tab URL            │
│  - task/submit → Receives case data from Tab UI,             │
│                  calls Azure OpenAI to analyze uploaded       │
│                  files, sends summary back to chat            │
├──────────────────────────────────────────────────────────────┤
│  @agent_app.activity(ActivityTypes.message)                  │
│  - "create case" / "new case" → Adaptive Card with           │
│    "Open Case Workspace" button (task/fetch)                 │
│  - "CASE-XXXX-XXXX" → Looks up case in case_store,          │
│    returns case details and file analysis                     │
│  - "list cases" → Lists all cases in case_store              │
│  - Default → Sends to Azure OpenAI, returns Adaptive Card    │
└──────────────────────────────────────────────────────────────┘
```

### 6. Case Workspace (tab.html)

A single-page HTML application served at `/tab` that provides:

- **File upload** with drag-and-drop support
- **Case form** (title, description, priority)
- **Progress indicators** for uploads
- **Teams JS SDK** integration (`microsoftTeams.app.initialize()`, `notifySuccess()`, `dialog.url.submit()`)
- Auto-generates a Case ID (`CASE-YYYY-NNNN`)
- Posts files to `/api/upload` and case metadata to `/api/case`

```
┌─────────────────────────────────────────────┐
│  📋 Case Workspace                          │
│  ─────────────────────────────────          │
│  Case ID: CASE-2026-0042                    │
│                                             │
│  ┌──────────────────┐  ┌──────────────────┐ │
│  │ 📤 Upload Docs   │  │ 📝 Case Details  │ │
│  │                   │  │                  │ │
│  │ ┌───────────────┐ │  │ Title: [      ]  │ │
│  │ │  Drag & Drop  │ │  │ Desc:  [      ]  │ │
│  │ │  files here   │ │  │ Priority: [Med]  │ │
│  │ └───────────────┘ │  │                  │ │
│  │                   │  │ [Submit Case]    │ │
│  │ 📕 Report.pdf     │  │                  │ │
│  │ 📗 Data.xlsx     │  └──────────────────┘ │
│  │                   │                       │
│  │ [Upload Files]   │  ┌──────────────────┐ │
│  └──────────────────┘  │ 🤖 AI Analysis   │ │
│                         │ (after submit)    │ │
│  ┌──────────────────┐  └──────────────────┘ │
│  │ 📁 Uploaded Files │                       │
│  │ • Report.pdf      │                       │
│  │ • Data.xlsx       │                       │
│  └──────────────────┘                       │
└─────────────────────────────────────────────┘
```

### 7. Azure OpenAI Integration

- **Endpoint**: Set via `AZURE_OPENAI_ENDPOINT` in `.env`
- **Deployment**: Set via `AZURE_OPENAI_DEPLOYMENT_NAME` in `.env`
- **Authentication**: Entra ID via `AzureCliCredential` (or API key)
- **Token Provider**: `get_bearer_token_provider` for automatic token refresh
- **Used for**: Chat responses and file analysis on case submission

### 8. In-Memory Case Store

Cases and uploaded file contents are stored in a Python dictionary:

```python
case_store = {
    "CASE-2026-0042": {
        "title": "Customer complaint",
        "description": "Issue with billing",
        "priority": "high",
        "files": [{"name": "Report.pdf", "size": 12345}],
        "file_contents": ["=== File: Report.pdf ===\n...extracted text..."]
    }
}
```

> **Note:** Data is lost when the agent process restarts. For production, replace with Azure Blob Storage, Cosmos DB, or another persistent store.

## Authentication Flow

```
┌──────────┐     ┌──────────────┐     ┌──────────────┐     ┌──────────┐
│  Teams   │────▶│ Bot Service  │────▶│ Agent Server │────▶│ Azure    │
│  Client  │     │              │     │              │     │ OpenAI   │
└──────────┘     └──────────────┘     └──────────────┘     └──────────┘
     │                  │                    │                   │
     │  1. User sends   │                    │                   │
     │     message      │                    │                   │
     │─────────────────▶│                    │                   │
     │                  │  2. Bot Service    │                   │
     │                  │     adds JWT token │                   │
     │                  │────────────────────▶                   │
     │                  │                    │  3. Validate JWT  │
     │                  │                    │     (custom       │
     │                  │                    │     middleware)   │
     │                  │                    │                   │
     │                  │                    │  4. Get Entra ID  │
     │                  │                    │     token via     │
     │                  │                    │     AzureCliCred  │
     │                  │                    │──────────────────▶│
     │                  │                    │                   │
     │                  │                    │◀──────────────────│
     │                  │                    │  5. GPT response  │
     │                  │◀───────────────────│                   │
     │◀─────────────────│  6. Adaptive Card  │                   │
     │                  │     response       │                   │
```

**Auth modes:**
- **JWT (M365/Teams)**: Bot Service sends JWT → middleware validates audience → processes request
- **Anonymous (Playground)**: No token → middleware creates anonymous `ClaimsIdentity` → processes request
- **Tab/Upload routes**: Auth bypassed entirely (`/tab`, `/api/upload`, `/api/case`)

## File Upload Flow (End-to-End)

```
┌──────────┐     ┌──────────────┐     ┌──────────────┐     ┌──────────┐
│  Teams   │     │ Agent Server │     │  case_store  │     │ Azure    │
│  Client  │     │              │     │  (in-memory) │     │ OpenAI   │
└──────────┘     └──────────────┘     └──────────────┘     └──────────┘
     │                  │                    │                   │
     │  1. "create case"│                    │                   │
     │─────────────────▶│                    │                   │
     │                  │                    │                   │
     │◀─────────────────│                    │                   │
     │  2. Adaptive Card│                    │                   │
     │  [Open Workspace]│                    │                   │
     │                  │                    │                   │
     │  3. Click button │                    │                   │
     │  (Action.Submit  │                    │                   │
     │   task/fetch)    │                    │                   │
     │─────────────────▶│                    │                   │
     │                  │                    │                   │
     │◀─────────────────│                    │                   │
     │  4. Task Module  │                    │                   │
     │  opens /tab      │                    │                   │
     │                  │                    │                   │
     │  5. User uploads │                    │                   │
     │  files via Tab   │                    │                   │
     │─────POST /api/upload──────────────────│                   │
     │                  │  6. Extract text   │                   │
     │                  │─────store──────────▶                   │
     │◀─────────────────│                    │                   │
     │  7. Upload OK    │                    │                   │
     │                  │                    │                   │
     │  8. Submit case  │                    │                   │
     │─────POST /api/case────────────────────│                   │
     │                  │  9. Update case    │                   │
     │                  │─────store──────────▶                   │
     │                  │                    │                   │
     │  10. dialog.url  │                    │                   │
     │      .submit()   │                    │                   │
     │─────────────────▶│                    │                   │
     │                  │  11. AI analyze    │                   │
     │                  │  file contents     │                   │
     │                  │───────────────────────────────────────▶│
     │                  │◀──────────────────────────────────────│
     │                  │  12. GPT analysis  │                   │
     │                  │                    │                   │
     │◀─────────────────│                    │                   │
     │  13. Summary in  │                    │                   │
     │  chat with case  │                   │                   │
     │  ID & analysis   │                    │                   │
```

## Adaptive Card Response

When the agent responds, it returns an Adaptive Card:

**Default response** (AI chat):
```
┌─────────────────────────────────────────────┐
│  [LLM generated answer text]                │
│                                             │
│  ▼ 📋 Case Workspace (Action.ShowCard)      │
│  ┌─────────────────────────────────────┐    │
│  │  📊 Case Overview                   │    │
│  │  Active Cases: 3                    │    │
│  │  Status: 🟢 Ready                   │    │
│  │                                     │    │
│  │  [Open Full Workspace] (task/fetch) │    │
│  └─────────────────────────────────────┘    │
└─────────────────────────────────────────────┘
```

**"Create case" response**:
```
┌─────────────────────────────────────────────┐
│  📋 I'll help you create a new case!        │
│  Upload documents, fill in details, and     │
│  submit for AI analysis.                    │
│                                             │
│  [📋 Open Case Workspace] (task/fetch)      │
└─────────────────────────────────────────────┘
```

## Task Module / File Upload (Teams Modal)

Clicking "Open Case Workspace" triggers:

1. **Action.Submit** with `msteams.type: "task/fetch"` → agent receives invoke
2. Agent returns **task/continue** response with `/tab` URL
3. Teams opens Case Workspace in a **modal popup** (large size)
4. User uploads files → `POST /api/upload` → text extracted and stored in `case_store`
5. User fills case details and submits → `POST /api/case` → metadata stored
6. Tab calls `microsoftTeams.dialog.url.submit()` → agent receives **task/submit** invoke
7. Agent calls **Azure OpenAI** to analyze all uploaded file contents
8. Agent sends **case summary with AI analysis** back to chat

**Supported file formats for text extraction:**
- PDF (`.pdf`) — via PyPDF2
- Word (`.docx`) — via python-docx
- Excel (`.xlsx`) — via openpyxl
- Text/CSV/JSON/Markdown (`.txt`, `.csv`, `.json`, `.md`)
- Images (`.png`, `.jpg`) — logged as binary (GPT-4 Vision ready)

## File Structure

```
ce-agent-py-toolkit/
├── .env                      # Credentials and config
├── ARCHITECTURE.md           # This file
├── appPackage/
│   ├── manifest.json         # Teams app manifest (with ${{}} placeholders)
│   ├── color.png
│   ├── outline.png
│   └── build/
│       ├── manifest.json     # Resolved manifest (actual values)
│       └── appPackage.local.zip  # Built package for upload
├── env/
│   └── .env.local            # Teams Toolkit env variables
├── src/
│   ├── app.py                # HTTP server, middleware, upload/case routes
│   ├── agent.py              # Agent logic, handlers, case_store, AI
│   ├── config.py             # Configuration class
│   └── static/
│       └── tab.html          # Case Workspace HTML (drag-drop upload UI)
└── cvenv/                    # Python virtual environment
```

## Configuration

### Environment Variables (.env)

| Variable | Description |
|----------|-------------|
| `CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTID` | Bot App ID (Entra ID app registration) |
| `CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTSECRET` | Bot client secret |
| `CONNECTIONS__SERVICE_CONNECTION__SETTINGS__TENANTID` | Azure AD tenant ID |
| `AZURE_OPENAI_ENDPOINT` | Azure OpenAI endpoint URL |
| `AZURE_OPENAI_DEPLOYMENT_NAME` | GPT deployment name (e.g., `gpt-4.1`) |
| `BOT_ENDPOINT` | Public URL (dev tunnel, e.g., `https://xxx.devtunnels.ms`) |
| `TEAMS_APP_ID` | Teams app ID (from manifest/provisioning) |
| `PLAYGROUND_MODE` | Set to `true` to skip JWT validation |

### Manifest (manifest.json)

Key sections:
- **bots**: Defines bot with `personal`, `team`, `groupChat` scopes
- **copilotAgents.customEngineAgents**: Enables M365 Copilot visibility
- **staticTabs**: Case Workspace tab (`entityId: "caseWorkspace"`, `contentUrl: ${{BOT_ENDPOINT}}/tab`)
- **validDomains**: Dev tunnel domain

> **Note:** `webApplicationInfo` is intentionally omitted — adding it requires the app registration to be in the target tenant, which causes `AADSTS700016` errors for cross-tenant testing.

## Running Locally

1. **Start dev tunnel**: `devtunnel host -p 3978 --protocol http --allow-anonymous`
2. **Clear interstitial**: Open `https://your-tunnel.devtunnels.ms/tab` in browser and click "Continue"
3. **Update `.env`**: Set `BOT_ENDPOINT` to your tunnel URL
4. **Update Azure Bot Service**: Set messaging endpoint to `https://your-tunnel.devtunnels.ms/api/messages`
5. **Build app package**: Update `appPackage/build/manifest.json` with tunnel URL, bump version, create ZIP
6. **Upload to Teams**: Upload `appPackage.local.zip` via Teams Admin or sideload
7. **Start agent**: `cd src && python app.py`

### Quick Test Commands

| Command | Response |
|---------|----------|
| `create case` | Adaptive Card with "Open Case Workspace" button |
| `new case` | Same as above |
| `what's in case CASE-2026-0042` | Case details and file analysis |
| `list cases` | All cases in case_store |
| Any other text | AI-powered response via Azure OpenAI |

## Deployment Modes

| Mode | Auth | Use Case |
|------|------|----------|
| **Playground** | Anonymous (no JWT) | Local testing with M365 Agents Playground |
| **M365/Teams** | JWT validation | Production use in Teams and M365 Copilot |

## Known Limitations

| Limitation | Details |
|------------|---------|
| **M365 Copilot + task/fetch** | `Action.Submit` with `msteams.type: "task/fetch"` crashes M365 Copilot. Users access Case Workspace via static tab instead. |
| **Dev tunnel interstitial** | First-time visitors see a "Continue" page that blocks iframe rendering. Must click Continue in browser first. |
| **In-memory storage** | `case_store` is lost on restart. Use Azure Blob Storage or Cosmos DB for production. |
| **M365 Copilot file attachments** | M365 Copilot does not forward file attachments to custom engine agents. Files must be uploaded via Tab UI. |
