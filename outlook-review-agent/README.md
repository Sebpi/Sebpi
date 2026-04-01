# Outlook Mailbox Review Agent

An AI agent that reviews your Outlook inbox and produces a structured daily briefing:
- **Urgent items** requiring immediate action
- **Action required** emails with deadlines
- **Summaries** of important informational emails
- **Low-priority noise** to delete or unsubscribe from

Powered by Claude Opus 4.6 with tool use.

---

## Quick Start (Mock Data)

```bash
cd outlook-review-agent
pip install -r requirements.txt
export ANTHROPIC_API_KEY=your_key_here
python agent.py
```

---

## Connecting to a Real Outlook Mailbox

### 1. Register an Azure App

1. Go to [portal.azure.com](https://portal.azure.com) → **Azure Active Directory** → **App registrations** → **New registration**
2. Name it (e.g. `mailbox-review-agent`), select **Accounts in this organizational directory only**
3. Note the **Application (client) ID** and **Directory (tenant) ID**
4. Under **Certificates & secrets**, create a new client secret and copy its value
5. Under **API permissions**, add:
   - `Mail.Read` (Microsoft Graph, Delegated)
   - Click **Grant admin consent**

### 2. Install the Graph SDK

```bash
pip install msal requests
```

### 3. Replace the Mock Tool Implementations

In `agent.py`, replace the tool bodies with Microsoft Graph API calls:

```python
import msal
import requests

TENANT_ID = os.environ["AZURE_TENANT_ID"]
CLIENT_ID = os.environ["AZURE_CLIENT_ID"]
CLIENT_SECRET = os.environ["AZURE_CLIENT_SECRET"]
GRAPH_BASE = "https://graph.microsoft.com/v1.0"

def _get_token() -> str:
    app = msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    return result["access_token"]

def _graph(path: str, params: dict = None) -> dict:
    token = _get_token()
    resp = requests.get(
        f"{GRAPH_BASE}{path}",
        headers={"Authorization": f"Bearer {token}"},
        params=params,
        timeout=15,
    )
    resp.raise_for_status()
    return resp.json()

@beta_tool
def list_folders() -> str:
    """List all available Outlook mail folders with unread and total email counts."""
    data = _graph("/me/mailFolders", params={"$top": 20})
    folders = [
        {
            "name": f["displayName"],
            "unread_count": f["unreadItemCount"],
            "total_count": f["totalItemCount"],
        }
        for f in data.get("value", [])
    ]
    return json.dumps(folders, indent=2)

@beta_tool
def list_emails(folder: str = "Inbox", limit: int = 20, unread_only: bool = False) -> str:
    """List emails in an Outlook folder."""
    filter_param = "isRead eq false" if unread_only else None
    data = _graph(
        f"/me/mailFolders/{folder}/messages",
        params={
            "$top": limit,
            "$select": "id,subject,from,receivedDateTime,isRead,hasAttachments,importance,bodyPreview",
            "$filter": filter_param,
            "$orderby": "receivedDateTime desc",
        },
    )
    emails = [
        {
            "id": m["id"],
            "subject": m["subject"],
            "from": m["from"]["emailAddress"]["name"],
            "date": m["receivedDateTime"],
            "is_read": m["isRead"],
            "has_attachments": m["hasAttachments"],
            "importance": m["importance"],
            "preview": m["bodyPreview"],
        }
        for m in data.get("value", [])
    ]
    return json.dumps(emails, indent=2)

@beta_tool
def get_email(email_id: str) -> str:
    """Get the full content of a specific email by its ID."""
    data = _graph(
        f"/me/messages/{email_id}",
        params={"$select": "id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,importance,body"},
    )
    email = {
        "id": data["id"],
        "subject": data["subject"],
        "from": data["from"]["emailAddress"]["name"],
        "date": data["receivedDateTime"],
        "is_read": data["isRead"],
        "has_attachments": data["hasAttachments"],
        "importance": data["importance"],
        "body": data["body"]["content"],  # HTML or text
    }
    return json.dumps(email, indent=2)
```

Then set environment variables:
```bash
export AZURE_TENANT_ID=...
export AZURE_CLIENT_ID=...
export AZURE_CLIENT_SECRET=...
```

---

## Project Structure

```
outlook-review-agent/
├── agent.py          # Main agent with tool definitions and agentic loop
├── mock_data.py      # Sample emails for testing without real credentials
├── requirements.txt  # Python dependencies
└── README.md
```
