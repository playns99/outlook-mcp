#!/usr/bin/env python3
"""Outlook / Hotmail MCP server.

Exposes a personal Microsoft mailbox (hotmail.com / outlook.com) as MCP tools
for Claude Code, mirroring the gmail-mcp server: list and read emails, move
junk to trash, mark spam, archive, mark read.

The server never summarizes or decides anything itself — Claude reads the
tool output and does the summarizing and cleanup proposals. Deletion is
move-to-Deleted-Items only (recoverable) and requires explicit message IDs.

First-time setup (OAuth must run OUTSIDE the MCP stdio session):
    1. Register an app at https://entra.microsoft.com (see README.md)
    2. Save the Application (client) ID into client_id.txt next to this file
    3. python server.py auth
"""

import html
import json
import re
import sys
from pathlib import Path

import msal
import requests
from mcp.server.fastmcp import FastMCP

HERE = Path(__file__).resolve().parent
CLIENT_ID_FILE = HERE / "client_id.txt"   # from Microsoft Entra app registration
TOKEN_CACHE_FILE = HERE / "token_cache.json"  # created by `python server.py auth`

# Mail.ReadWrite allows read, move, and flag changes — NOT sending mail.
SCOPES = ["Mail.ReadWrite"]
AUTHORITY = "https://login.microsoftonline.com/consumers"
GRAPH = "https://graph.microsoft.com/v1.0"

mcp = FastMCP("outlook")


# ------------------------------------------------------------------------------
# Auth / Graph session
# ------------------------------------------------------------------------------
def load_app() -> msal.PublicClientApplication:
    if not CLIENT_ID_FILE.exists():
        raise RuntimeError(
            f"Missing {CLIENT_ID_FILE}. Register an app (see README.md) and save "
            "its Application (client) ID in that file."
        )
    cache = msal.SerializableTokenCache()
    if TOKEN_CACHE_FILE.exists():
        cache.deserialize(TOKEN_CACHE_FILE.read_text(encoding="utf-8"))
    app = msal.PublicClientApplication(
        CLIENT_ID_FILE.read_text(encoding="utf-8").strip(),
        authority=AUTHORITY,
        token_cache=cache,
    )
    return app


def save_cache(app: msal.PublicClientApplication) -> None:
    if app.token_cache.has_state_changed:
        TOKEN_CACHE_FILE.write_text(app.token_cache.serialize(), encoding="utf-8")


def get_session() -> requests.Session:
    app = load_app()
    accounts = app.get_accounts()
    result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
    if not result or "access_token" not in result:
        raise RuntimeError(
            "Not authenticated. Run `python server.py auth` in a terminal first."
        )
    save_cache(app)
    s = requests.Session()
    s.headers["Authorization"] = f"Bearer {result['access_token']}"
    return s


def run_auth() -> None:
    """Interactive device-code flow — run manually, never from inside MCP stdio."""
    app = load_app()
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        sys.exit(f"Failed to start device flow: {json.dumps(flow, indent=2)}")
    print(flow["message"])  # "visit https://microsoft.com/devicelogin, enter CODE"
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        sys.exit(f"Auth failed: {result.get('error_description', result)}")
    save_cache(app)
    print(f"Saved token cache to {TOKEN_CACHE_FILE}. The MCP server is ready to use.")


def graph(session: requests.Session, method: str, path: str, **kwargs) -> dict:
    resp = session.request(method, f"{GRAPH}{path}", timeout=30, **kwargs)
    if resp.status_code >= 400:
        raise RuntimeError(f"Graph {method} {path} -> {resp.status_code}: {resp.text[:500]}")
    return resp.json() if resp.text else {}


# ------------------------------------------------------------------------------
# Message helpers
# ------------------------------------------------------------------------------
SELECT = "id,from,subject,receivedDateTime,bodyPreview,isRead,parentFolderId"


def summary_row(msg: dict) -> dict:
    sender = msg.get("from", {}).get("emailAddress", {})
    return {
        "id": msg["id"],
        "from": f"{sender.get('name', '')} <{sender.get('address', '')}>".strip(),
        "subject": msg.get("subject", ""),
        "date": msg.get("receivedDateTime", ""),
        "snippet": msg.get("bodyPreview", "")[:200],
        "unread": not msg.get("isRead", True),
    }


def strip_html(text: str) -> str:
    text = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", text,
                  flags=re.DOTALL | re.IGNORECASE)
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"[ \t]+", " ", html.unescape(text)).strip()


# ------------------------------------------------------------------------------
# MCP tools
# ------------------------------------------------------------------------------
@mcp.tool()
def list_emails(folder: str = "inbox", search: str = "", max_results: int = 20,
                unread_only: bool = False) -> str:
    """List emails in a folder, newest first. Returns metadata only.

    folder: inbox, junkemail, deleteditems, archive, sentitems, drafts.
    search: optional keyword search, e.g. 'from:someone@x.com' or plain words
    (Microsoft KQL syntax; cannot be combined with unread_only).
    """
    svc = get_session()
    params = {"$top": min(max_results, 50), "$select": SELECT}
    if search:
        params["$search"] = f'"{search}"'
    else:
        params["$orderby"] = "receivedDateTime desc"
        if unread_only:
            params["$filter"] = "isRead eq false"
    data = graph(svc, "GET", f"/me/mailFolders/{folder}/messages", params=params)
    rows = [summary_row(m) for m in data.get("value", [])]
    return json.dumps(
        {"folder": folder, "search": search, "count": len(rows), "emails": rows},
        ensure_ascii=False, indent=2,
    )


@mcp.tool()
def get_email(message_id: str) -> str:
    """Read one email in full: headers plus the text body (HTML stripped)."""
    svc = get_session()
    msg = graph(svc, "GET", f"/me/messages/{message_id}",
                params={"$select": f"{SELECT},body,toRecipients"})
    body = msg.get("body", {})
    text = body.get("content", "")
    if body.get("contentType") == "html":
        text = strip_html(text)
    if len(text) > 20000:
        text = text[:20000] + "\n...[truncated]"
    to = ", ".join(
        r.get("emailAddress", {}).get("address", "")
        for r in msg.get("toRecipients", [])
    )
    return json.dumps(
        {**summary_row(msg), "to": to, "body": text},
        ensure_ascii=False, indent=2,
    )


def move_messages(message_ids: list[str], destination: str, key: str) -> str:
    svc = get_session()
    done, failed = [], []
    for mid in message_ids:
        try:
            graph(svc, "POST", f"/me/messages/{mid}/move",
                  json={"destinationId": destination})
            done.append(mid)
        except Exception as e:
            failed.append({"id": mid, "error": str(e)})
    return json.dumps({key: done, "failed": failed}, indent=2)


@mcp.tool()
def trash_emails(message_ids: list[str]) -> str:
    """Move emails to Deleted Items (recoverable — NOT permanent).

    Takes explicit message IDs from list_emails, so the user can review what
    is being removed. There is no bulk delete-by-query on purpose.
    """
    return move_messages(message_ids, "deleteditems", "trashed")


@mcp.tool()
def mark_as_spam(message_ids: list[str]) -> str:
    """Move emails to the Junk Email folder."""
    return move_messages(message_ids, "junkemail", "marked_spam")


@mcp.tool()
def archive_emails(message_ids: list[str]) -> str:
    """Move emails to the Archive folder (out of the inbox, not deleted)."""
    return move_messages(message_ids, "archive", "archived")


@mcp.tool()
def mark_as_read(message_ids: list[str]) -> str:
    """Mark emails as read."""
    svc = get_session()
    done, failed = [], []
    for mid in message_ids:
        try:
            graph(svc, "PATCH", f"/me/messages/{mid}", json={"isRead": True})
            done.append(mid)
        except Exception as e:
            failed.append({"id": mid, "error": str(e)})
    return json.dumps({"marked_read": done, "failed": failed}, indent=2)


@mcp.tool()
def inbox_stats() -> str:
    """Quick counts: total and unread for inbox, junk, and deleted items."""
    svc = get_session()
    counts = {}
    for folder in ("inbox", "junkemail", "deleteditems"):
        data = graph(svc, "GET", f"/me/mailFolders/{folder}",
                     params={"$select": "totalItemCount,unreadItemCount"})
        counts[folder] = {
            "total": data.get("totalItemCount", 0),
            "unread": data.get("unreadItemCount", 0),
        }
    return json.dumps(counts, indent=2)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "auth":
        run_auth()
    else:
        mcp.run()
