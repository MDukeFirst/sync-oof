Sync-OOO — Sync OOF events into a shared mailbox calendar

Overview
- This repo contains `Sync-OOO.ps1`, a PowerShell script that scans all users' calendars for events marked `oof` (Out of Office) and mirrors them into a shared mailbox calendar.

Prerequisites
- An Entra ID (Azure AD) app registration with application permissions: `Calendars.Read`, `Calendars.ReadWrite` (admin consent granted).
- Tenant ID, Client ID, Client Secret with admin consent.
- A shared mailbox with a calendar (e.g., OOO-Calendar@yourdomain.com).

Configuration
- Provide credentials via environment variables or parameters:
  - `TENANT_ID`, `CLIENT_ID`, `CLIENT_SECRET`, `SHARED_MAILBOX`
- You can copy `.env.template` to `.env` (do not commit secrets) and export before running, or use a secret store like Azure Key Vault.

Run locally
- Using PowerShell Core on macOS/Linux or Windows PowerShell on Windows:

```bash
# macOS / Linux (PowerShell Core)
pwsh ./Sync-OOO.ps1

# Windows (PowerShell)
powershell.exe -File .\Sync-OOO.ps1
```

- Or pass parameters explicitly:

```powershell
pwsh ./Sync-OOO.ps1 -TenantId <tid> -ClientId <cid> -ClientSecret <secret> -SharedMailbox OOO-Calendar@yourdomain.com
```

Scheduling
- Windows Task Scheduler: run daily using `powershell.exe -File "C:\path\Sync-OOO.ps1"`.
- Linux/macOS: use `cron` to run `pwsh -File /path/Sync-OOO.ps1`.
- Azure Automation / Runbook: import script and schedule; consider using managed identities or Key Vault for secrets.

Notes & Design
- The script matches by storing the source event ID in the copied event body as `SourceId=<id>`; this allows updates/deletes to be detected.
- The script fetches users and events using Graph REST endpoints and handles simple paging.
- For production, consider: retry/backoff on rate limits, exponential backoff, and storing last-run timestamp to limit range.

Security
- Do not commit secrets. Use environment variables or a secret store.

Support
- If you'd like, I can also:
  - Add Git repo + initial commit
  - Add Azure Automation Runbook wrapper
  - Convert to MS Graph PowerShell SDK usage
