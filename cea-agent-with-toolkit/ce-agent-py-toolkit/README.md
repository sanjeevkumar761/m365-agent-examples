# Custom Engine Agent for Microsoft 365

A full-featured Custom Engine Agent template for Microsoft 365 Copilot and Teams, built with the [Microsoft 365 Agents SDK](https://aka.ms/m365sdkdocs) (Python). Features **file upload via Task Module** and **AI-powered case analysis**.

## Features

- **AI-Powered Chat** — Connects to Azure OpenAI (GPT-4) for intelligent responses
- **File Upload via Task Module** — Upload documents through a Teams modal popup
- **Case Management** — Create, track, and list cases with uploaded files
- **AI File Analysis** — Uploaded files are automatically analyzed by Azure OpenAI
- **Adaptive Cards** — Rich interactive responses with expandable workspace
- **Task Modules** — Inline popup dialogs within Teams for file upload
- **Dual Auth Mode** — JWT validation for production, anonymous for local testing
- **M365 Copilot Integration** — Appears in the agents list in M365 Copilot

## How It Works

```
User says "create case" → Agent shows Adaptive Card → User clicks "Open Case Workspace"
→ Task Module opens → User uploads files & fills form → AI analyzes files → Summary in chat
```

| Step | What happens |
|------|-------------|
| 1. **Create case** | User says "create case" in chat |
| 2. **Adaptive Card** | Agent responds with "Open Case Workspace" button |
| 3. **Task Module** | Button opens Case Workspace in a Teams modal popup |
| 4. **Upload files** | User drags & drops files (PDF, DOCX, XLSX, TXT, CSV, JSON) |
| 5. **Submit case** | User fills title, description, priority and submits |
| 6. **AI analysis** | Azure OpenAI analyzes all uploaded file contents |
| 7. **Summary** | Agent sends case summary with AI analysis back to chat |

### Other Commands

| Command | Response |
|---------|----------|
| `create case` / `new case` | Opens Case Workspace for file upload |
| `CASE-2026-0042` | Looks up case details and file analysis |
| `list cases` | Lists all active cases |
| Any other text | AI-powered chat response via Azure OpenAI |

## Architecture

See [ARCHITECTURE.md](ARCHITECTURE.md) for detailed architecture documentation including diagrams, auth flows, and the complete file upload sequence.

## Prerequisites

- Python 3.8–3.12
- VS Code with Python extension
- Microsoft 365 Agents Toolkit VS Code extension
- Azure CLI (for Entra ID auth to Azure OpenAI)
- Azure OpenAI resource with a GPT-4 deployment
- Microsoft 365 developer account
- Azure Bot Service registration

## Quick Start

### 1. Clone and Setup

```bash
git clone <this-repo>
cd cea-agent-with-toolkit/ce-agent-py-toolkit
python -m venv cvenv
cvenv\Scripts\activate        # Windows
# source cvenv/bin/activate   # macOS/Linux
pip install -r src/requirements.txt
```

### 2. Configure Environment

Copy `.env.example` to `.env` and fill in your values:

| Variable | Where to get it |
|----------|-----------------|
| `CLIENTID` | Azure Bot Service → Configuration → Microsoft App ID |
| `CLIENTSECRET` | Entra ID → App registrations → Certificates & secrets |
| `TENANTID` | Azure Portal → Entra ID → Overview → Tenant ID |
| `AZURE_OPENAI_ENDPOINT` | Azure AI Foundry → Your resource → Endpoint |
| `AZURE_OPENAI_DEPLOYMENT_NAME` | Azure AI Foundry → Deployments → Model name |
| `BOT_ENDPOINT` | Your dev tunnel URL (e.g., `https://xxx.devtunnels.ms`) |
| `TEAMS_APP_ID` | Teams Toolkit provisioning or manifest ID |

### 3. Run Locally

```bash
# Terminal 1: Start dev tunnel
devtunnel host -p 3978 --protocol http --allow-anonymous

# Terminal 2: Start agent
cd src
python app.py
```

> **Important:** After starting the dev tunnel, open the tunnel URL in your browser and click "Continue" on the anti-phishing interstitial page. This is required for the Task Module iframe to load in Teams.

### 4. Test

**M365 Agents Playground:** Set `PLAYGROUND_MODE=true` in `.env`, then open the Playground.

**Teams / M365 Copilot:**
1. Update `appPackage/build/manifest.json` with your tunnel URL and bot ID
2. Create ZIP of `manifest.json`, `color.png`, `outline.png`
3. Upload to Teams via sideloading or Teams Admin

## Project Structure

```
ce-agent-py-toolkit/
├── .env.example              # Environment template
├── ARCHITECTURE.md           # Detailed architecture docs
├── LOCAL_DEBUG.md             # Local debugging guide
├── appPackage/
│   ├── manifest.json         # Teams app manifest (with ${{}} placeholders)
│   └── build/                # Built/resolved manifest + ZIP (gitignored)
├── env/                      # Teams Toolkit environment files (gitignored)
├── src/
│   ├── app.py                # HTTP server, JWT middleware, upload routes
│   ├── agent.py              # Agent logic, case management, AI analysis
│   ├── config.py             # Configuration management
│   ├── requirements.txt      # Python dependencies
│   └── static/
│       └── tab.html          # Case Workspace UI (drag-drop upload)
└── infra/                    # Azure Bicep templates for deployment
```

## Known Limitations

| Limitation | Details |
|------------|---------|
| **M365 Copilot + Task Module** | `Action.Submit` with `task/fetch` crashes in M365 Copilot. Users access Case Workspace via static tab instead. |
| **Dev tunnel interstitial** | Must click "Continue" in browser before Task Module renders in Teams. |
| **In-memory storage** | Cases are lost on restart. Replace with Azure Blob Storage or Cosmos DB for production. |
| **M365 Copilot file attachments** | M365 Copilot does not forward file attachments to custom engine agents. |

## Resources

- [Microsoft 365 Agents SDK](https://github.com/microsoft/Agents)
- [Teams Toolkit Documentation](https://learn.microsoft.com/microsoftteams/platform/toolkit/)
- [Adaptive Cards Designer](https://adaptivecards.io/designer/)

## License

MIT
