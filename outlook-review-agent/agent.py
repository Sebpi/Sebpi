"""
Outlook Mailbox Review Agent

Uses Claude with tool use to review an Outlook mailbox and produce
a structured report covering: urgent items, required actions, summaries,
and low-priority noise.

To connect to a real Outlook mailbox, replace the mock tool implementations
with calls to the Microsoft Graph API (see README for setup instructions).

Usage:
    pip install -r requirements.txt
    export ANTHROPIC_API_KEY=your_key_here
    python agent.py
"""

import json
import os
import anthropic
from anthropic import beta_tool

from mock_data import MOCK_EMAILS, MOCK_FOLDERS


client = anthropic.Anthropic()


# ---------------------------------------------------------------------------
# Tools — currently backed by mock data; swap implementations for real Graph API
# ---------------------------------------------------------------------------

@beta_tool
def list_folders() -> str:
    """List all available Outlook mail folders with unread and total email counts."""
    return json.dumps(MOCK_FOLDERS, indent=2)


@beta_tool
def list_emails(folder: str = "Inbox", limit: int = 20, unread_only: bool = False) -> str:
    """List emails in an Outlook folder with subject, sender, date, and a short preview.

    Args:
        folder: Folder name to list emails from (e.g. "Inbox", "Sent Items", "Junk Email").
        limit: Maximum number of emails to return (1-50).
        unread_only: If True, only return unread emails.
    """
    emails = [e for e in MOCK_EMAILS if e["folder"] == folder]
    if unread_only:
        emails = [e for e in emails if not e["is_read"]]
    emails = emails[:max(1, min(limit, 50))]

    summaries = [
        {
            "id": e["id"],
            "subject": e["subject"],
            "from": e["from_name"],
            "date": e["date"],
            "is_read": e["is_read"],
            "has_attachments": e["has_attachments"],
            "importance": e["importance"],
            "preview": e["preview"],
        }
        for e in emails
    ]
    return json.dumps(summaries, indent=2)


@beta_tool
def get_email(email_id: str) -> str:
    """Get the full content of a specific email by its ID.

    Args:
        email_id: The unique ID of the email (e.g. "email_001"). Obtain IDs from list_emails.
    """
    for email in MOCK_EMAILS:
        if email["id"] == email_id:
            return json.dumps(email, indent=2)
    return json.dumps({"error": f"Email '{email_id}' not found."})


# ---------------------------------------------------------------------------
# Agent
# ---------------------------------------------------------------------------

SYSTEM_PROMPT = """You are an intelligent Outlook mailbox review assistant. Your job is to thoroughly analyse the user's inbox and produce a clear, actionable daily briefing.

Follow these steps:
1. Call list_folders to understand the overall mailbox state.
2. Call list_emails on the Inbox (and Junk Email if relevant).
3. Call get_email on EVERY unread email and any read emails that look important based on their subject/preview.
4. After reading all relevant emails, produce your final review.

Structure your review with exactly these sections:

## Mailbox Overview
One-paragraph summary of the inbox state (total emails, unread count, any notable patterns).

## URGENT — Act Now
Emails requiring immediate attention today. For each: subject, sender, what action is needed, any deadline.

## Action Required
Emails that need a response or action within the next few days (non-urgent). Same format as above.

## Summaries
Brief summaries of informational emails worth knowing about (FYI items, meeting invites, invoices, etc.).

## Low Priority / Noise
Emails that can be deleted, archived, or unsubscribed from.

Be specific and practical. Include deadlines, amounts, and exact next steps where relevant."""


def run_agent() -> None:
    print("=" * 60)
    print("  OUTLOOK MAILBOX REVIEW AGENT")
    print("=" * 60)
    print("Analysing your mailbox...\n")

    runner = client.beta.messages.tool_runner(
        model="claude-opus-4-6",
        max_tokens=16000,
        thinking={"type": "adaptive"},
        tools=[list_folders, list_emails, get_email],
        system=SYSTEM_PROMPT,
        messages=[
            {
                "role": "user",
                "content": (
                    "Please review my Outlook mailbox. "
                    "I want to know what's urgent, what actions I need to take, "
                    "and what I can safely ignore."
                ),
            }
        ],
    )

    final_message = None
    for message in runner:
        final_message = message

    if final_message is None:
        print("No response received from the agent.")
        return

    for block in final_message.content:
        if hasattr(block, "text"):
            print(block.text)


if __name__ == "__main__":
    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("Error: ANTHROPIC_API_KEY environment variable is not set.")
        print("Set it with: export ANTHROPIC_API_KEY=your_key_here")
        raise SystemExit(1)
    run_agent()
