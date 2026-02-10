Path: ~/vscoderepos/m365-a365-examples/cea-agent-with-toolkit/ce-agent-py-toolkit

# Local Debug Guide

Run these three components in separate terminals from the project root.

## Prerequisites

- Python 3.12+ with virtual env activated (`cvenv\Scripts\activate`)
- Node.js installed
- Azure CLI logged in (`az login`)
- [Dev Tunnels CLI](https://aka.ms/devtunnels) installed

## 1. Start the Agent (port 3978)

```powershell
source cvenv/Scripts/activate
cd src
python app.py
```

Starts the bot agent on `http://localhost:3978/api/messages`.

## 2. Start the Playground (port 56150)

```powershell
node ./devTools/teamsapptester/node_modules/@microsoft/teams-app-test-tool/cli.js start
```

Opens the test UI at `http://localhost:56150` — send messages to the agent from here.

## 3. Start Dev Tunnel (optional — for Teams/M365)

Only needed if testing in Teams or M365 Copilot (not needed for local Playground).

```powershell
devtunnel host -p 3978 --protocol http --allow-anonymous
```

Exposes `localhost:3978` via a public URL for Bot Framework to reach your agent.

## Startup Order

1. **Agent** first — must be listening before Playground sends messages
2. **Playground** second — connects to the agent on port 3978
3. **Dev Tunnel** third (if needed) — only for external access via Teams
