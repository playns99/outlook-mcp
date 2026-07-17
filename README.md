# outlook-mcp

MCP server for a personal Microsoft mailbox (hotmail.com / outlook.com),
mirroring the gmail-mcp tools: list, read, trash, spam, archive, mark read,
inbox stats. Uses the Microsoft Graph API with a read/write-mail-only scope
(`Mail.ReadWrite`) — it cannot send mail.

## One-time setup

### 1. Register an app (free, ~3 minutes)

1. Go to https://entra.microsoft.com and sign in with the SAME Microsoft
   account (or any Microsoft account — the registration just identifies the
   app, not the mailbox).
2. Navigate to **Identity → Applications → App registrations → New registration**.
3. Name: `outlook-mcp`.
4. Supported account types: **Personal Microsoft accounts only**.
5. Leave Redirect URI empty. Click **Register**.
6. On the app page, open **Authentication** → scroll to
   **Advanced settings → Allow public client flows** → set to **Yes** → Save.
7. Copy the **Application (client) ID** from the Overview page.

### 2. Save the client ID

```bash
echo "PASTE-CLIENT-ID-HERE" > client_id.txt
```

(`client_id.txt.example` shows the expected shape — a bare GUID, no quotes.)

### 3. Authenticate (device-code flow)

```bash
.venv/bin/python server.py auth
```

It prints a code and a URL (https://microsoft.com/devicelogin). Open the URL,
enter the code, and sign in with your **hotmail account**. The token cache is
saved to `token_cache.json` and refreshes itself afterwards.

### 4. Register with Claude Code

```bash
claude mcp add outlook -- /absolute/path/to/outlook-mcp/.venv/bin/python /absolute/path/to/outlook-mcp/server.py
```

Use the absolute path to wherever you cloned this repo. Restart Claude Code,
then check with `/mcp`.

## Notes

- `client_id.txt` and `token_cache.json` are secrets — they're gitignored;
  don't share or commit them.
- Deletion is move-to-Deleted-Items only (recoverable); this server never
  calls permanent delete.
