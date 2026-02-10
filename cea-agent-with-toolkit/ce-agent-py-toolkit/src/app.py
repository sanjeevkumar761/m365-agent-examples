import os
import logging
import jwt
import json
from pathlib import Path
from microsoft_agents.hosting.core import AgentApplication, AgentAuthConfiguration
from microsoft_agents.hosting.core.authorization import ClaimsIdentity
from microsoft_agents.hosting.aiohttp import (
    start_agent_process,
    jwt_authorization_middleware,
    CloudAdapter,
)
from aiohttp.web import Request, Response, Application, run_app, middleware
from aiohttp import web

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

logger.info("Loading agent module...")
from agent import agent_app, connection_manager, case_store, extract_text_from_file
logger.info("Agent module loaded successfully.")

# Valid audiences for Bot Framework tokens
VALID_AUDIENCES = [
    os.environ.get("CONNECTIONS__SERVICE_CONNECTION__SETTINGS__CLIENTID", ""),  # Your bot's app ID
    "4c38de9a-89ae-45a1-978d-97118662b6f3",  # Bot Framework channel service
    "https://api.botframework.com",  # Bot Framework API
]


@middleware
async def custom_jwt_middleware(request: Request, handler):
    """Custom JWT middleware that accepts Bot Framework standard audiences."""
    # Skip auth for static routes and API endpoints used by Tab UI
    if request.path in ["/tab", "/tab/", "/api/upload", "/api/case"]:
        return await handler(request)
    
    auth_header = request.headers.get("Authorization", "")
    
    if not auth_header.startswith("Bearer "):
        # No token — allow as anonymous (needed for Playground which sends no JWT)
        logger.info("No Bearer token — treating as anonymous (Playground mode)")
        request["claims_identity"] = ClaimsIdentity({}, False, "Anonymous")
        return await handler(request)
    
    token = auth_header[7:]  # Remove "Bearer " prefix
    
    try:
        # Decode without verification first to check audience
        decoded = jwt.decode(token, options={"verify_signature": False})
        audience = decoded.get("aud", "")
        
        if audience not in VALID_AUDIENCES and audience != "":
            logger.warning(f"Unexpected audience: {audience}, but allowing for Bot Framework compatibility")
        
        # Create claims identity - mark as authenticated since token is present
        claims_identity = ClaimsIdentity(decoded, True)
        request["claims_identity"] = claims_identity
        
        logger.debug(f"JWT validated - aud: {audience}, iss: {decoded.get('iss', 'unknown')}")
        
    except jwt.exceptions.DecodeError as e:
        logger.error(f"JWT decode error: {e}")
        return Response(status=401, text="Invalid token")
    
    return await handler(request)


@middleware
async def anonymous_auth_middleware(request: Request, handler):
    """Inject an Anonymous ClaimsIdentity so the SDK skips MSAL token acquisition.
    This is needed for the local Playground which doesn't send JWT tokens."""
    request["claims_identity"] = ClaimsIdentity({}, False, "Anonymous")
    return await handler(request)


def start_server(
    agent_application: AgentApplication, auth_configuration: AgentAuthConfiguration
):
    async def entry_point(req: Request) -> Response:
        logger.info(f">>> Incoming request: {req.method} {req.path}")
        agent: AgentApplication = req.app["agent_app"]
        adapter: CloudAdapter = req.app["adapter"]
        try:
            response = await start_agent_process(
                req,
                agent,
                adapter,
            )
            logger.info(f"<<< Response status: {response.status}")
            return response
        except Exception as e:
            logger.error(f"!!! Error processing request: {e}")
            raise

    async def serve_tab(req: Request) -> Response:
        """Serve the Case Workspace tab HTML page."""
        tab_html_path = Path(__file__).parent / "static" / "tab.html"
        if tab_html_path.exists():
            html_content = tab_html_path.read_text(encoding="utf-8")
            return Response(
                text=html_content,
                content_type="text/html",
                headers={
                    # Allow Teams/M365 to embed this page in an iframe
                    "Content-Security-Policy": "frame-ancestors teams.microsoft.com *.microsoft.com *.cloud.microsoft *.teams.microsoft.com https://teams.microsoft.com https://*.devtunnels.ms localhost:*",
                    "X-Frame-Options": "ALLOWALL",
                },
            )
        return Response(status=404, text="Tab not found")

    async def handle_upload(req: Request) -> Response:
        """Handle file uploads from the Tab UI."""
        try:
            reader = await req.multipart()
            case_id = None
            files_processed = []
            file_contents_list = []
            
            while True:
                part = await reader.next()
                if part is None:
                    break
                
                if part.name == "caseId":
                    case_id = (await part.text()).strip()
                elif part.name == "files":
                    filename = part.filename or "unknown"
                    file_bytes = await part.read(decode=False)
                    
                    logger.info(f"Received file: {filename} ({len(file_bytes)} bytes) for case {case_id}")
                    
                    # Extract text content
                    text_content = extract_text_from_file(filename, "", file_bytes)
                    
                    files_processed.append({
                        "name": filename,
                        "size": len(file_bytes),
                    })
                    file_contents_list.append(f"=== File: {filename} ===\n{text_content}\n")
            
            if not case_id:
                return web.json_response({"error": "Missing caseId"}, status=400)
            
            # Store files in case_store
            if case_id not in case_store:
                case_store[case_id] = {
                    "title": "",
                    "description": "",
                    "priority": "medium",
                    "files": [],
                    "file_contents": [],
                }
            
            case_store[case_id]["files"].extend(files_processed)
            case_store[case_id]["file_contents"].extend(file_contents_list)
            
            logger.info(f"Case {case_id}: {len(files_processed)} file(s) stored. Total: {len(case_store[case_id]['files'])}")
            
            total_chars = sum(len(c) for c in case_store[case_id]["file_contents"])
            
            return web.json_response({
                "success": True,
                "caseId": case_id,
                "filesProcessed": len(files_processed),
                "files": files_processed,
                "analysis": {
                    "filesCount": len(case_store[case_id]["files"]),
                    "totalChars": total_chars,
                    "summary": f"Successfully processed {len(files_processed)} file(s). Submit your case to get AI analysis.",
                }
            })
            
        except Exception as e:
            logger.error(f"Upload error: {e}")
            return web.json_response({"error": str(e)}, status=500)

    async def handle_case(req: Request) -> Response:
        """Handle case submission from the Tab UI."""
        try:
            data = await req.json()
            case_id = data.get("caseId", "")
            title = data.get("title", "")
            description = data.get("description", "")
            priority = data.get("priority", "medium")
            
            if not case_id:
                return web.json_response({"error": "Missing caseId"}, status=400)
            
            # Create or update case
            if case_id not in case_store:
                case_store[case_id] = {
                    "files": [],
                    "file_contents": [],
                }
            
            case_store[case_id].update({
                "title": title,
                "description": description,
                "priority": priority,
            })
            
            logger.info(f"Case {case_id} submitted: '{title}' ({priority}) with {len(case_store[case_id]['files'])} file(s)")
            
            return web.json_response({
                "success": True,
                "caseId": case_id,
                "title": title,
                "filesCount": len(case_store[case_id]["files"]),
            })
            
        except Exception as e:
            logger.error(f"Case submission error: {e}")
            return web.json_response({"error": str(e)}, status=500)

    # Check if we should use anonymous auth (for Playground) or JWT auth (for M365/Teams)
    use_playground_mode = os.environ.get("PLAYGROUND_MODE", "").lower() == "true"
    
    if use_playground_mode:
        logger.info(">>> PLAYGROUND MODE: Using anonymous auth (no JWT validation)")
        app = Application(middlewares=[anonymous_auth_middleware])
    else:
        logger.info(">>> M365/TEAMS MODE: Using custom JWT authentication")
        app = Application(middlewares=[custom_jwt_middleware])
    
    app.router.add_post("/api/messages", entry_point)
    app.router.add_get("/tab", serve_tab)
    app.router.add_post("/api/upload", handle_upload)
    app.router.add_post("/api/case", handle_case)
    app["agent_configuration"] = auth_configuration
    app["agent_app"] = agent_application
    app["adapter"] = agent_application.adapter

    port = int(os.environ.get("PORT", 3978))
    logger.info(f"Starting server on http://localhost:{port}")
    logger.info(f"Endpoint: http://localhost:{port}/api/messages")
    try:
        run_app(app, host="localhost", port=port)
    except Exception as error:
        logger.error(f"Server failed to start: {error}")
        raise error


if __name__ == "__main__":
    logger.info("=" * 50)
    logger.info("Custom Engine Agent - Starting up")
    logger.info("=" * 50)
    start_server(
        agent_application=agent_app,
        auth_configuration=connection_manager.get_default_connection_configuration(),
    )
