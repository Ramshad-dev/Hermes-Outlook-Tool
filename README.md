# Hermes Outlook Tool

A standalone [Hermes Agent](https://github.com/NousResearch/hermes-agent) plugin for reading, searching, drafting, and organizing Outlook mail through Microsoft Graph.

The plugin **never sends or deletes mail**. It defaults to delegated browser sign-in (authorization code + PKCE) and can optionally use certificate-based app-only access for a small allowlist of shared mailboxes.

## Capabilities

| Tool | Purpose |
| --- | --- |
| `outlook_list_emails` | List messages in a folder with optional unread/date filters |
| `outlook_search_emails` | Search with Microsoft Graph KQL (`from:`, dates, free text) |
| `outlook_get_email` | Read one message, including safe text body and attachment metadata |
| `outlook_get_conversation` | Read a conversation thread |
| `outlook_list_folders` | List mail folders as a tree |
| `outlook_list_attachments` | List attachment metadata without downloading content |
| `outlook_create_draft` | Create a draft (no attachments) |
| `outlook_update_draft` | Update fields on an existing draft |
| `outlook_move_email` | Move a message to a folder |
| `outlook_copy_email` | Copy a message to a folder |
| `outlook_archive_email` | Move a message to the Archive folder |
| `outlook_update_email` | Mark read/unread or set flag status |
| `outlook_create_folder` | Create a mail folder |
| `outlook_search_new_emails` | Find new mail since a SQLite watermark for cron-based triage |
| `outlook_list_users` | List tenant users (opt-in app-only directory access) |
| `outlook_get_user` | Read one tenant user's basic profile |
| `outlook_list_user_emails` | List messages in a specific allowlisted user's mailbox |
| `outlook_list_user_drafts` | List drafts in a specific allowlisted user's mailbox |
| `outlook_list_user_folders` | List mail folders for a specific allowlisted user |

Deliberately unsupported: sending, deleting, attachment downloads, and draft attachments.

## Authentication modes

| Mode | Use case | Credential |
| --- | --- | --- |
| `delegated` (default) | One signed-in user; `/me` only | Browser PKCE + encrypted MSAL cache |
| `app` | Shared/automation mailbox; `/users/{mailbox}` | Entra certificate (no client secret) |
| `auto` | Mix of both | Delegated by default; app for allowlisted shared mailboxes |

App mode is opt-in and fails closed unless all of these are true:

- `OUTLOOK_ENABLE_APP_MODE=true`
- `GRAPH_AUTH_MODE=app` (or `auto` with an explicit shared mailbox)
- `GRAPH_TENANT_ID` is a specific workforce tenant, not `common`, `organizations`, or `consumers`
- At least one certificate is configured in `GRAPH_CERT_PATHS`
- The requested mailbox is in `OUTLOOK_MAILBOX_ALLOWLIST` (or `OUTLOOK_ALLOW_ALL_MAILBOXES=true` is explicitly set)

## Requirements

- Windows for the delegated DPAPI token cache (app mode has no user token cache)
- Hermes Agent 0.21 or newer
- Python 3.10+
- A Microsoft Entra app registration with delegated and/or application Microsoft Graph permission `Mail.ReadWrite`
- For the optional user directory: application permission `User.ReadBasic.All` (or `User.Read.All` for richer profiles) with admin consent

## Delegated setup

1. In Microsoft Entra admin center, create an **App registration**.
2. Add a **Mobile and desktop applications** platform with redirect URI `http://localhost:8400`.
3. Under **API permissions**, add delegated Microsoft Graph permissions:
   - `Mail.ReadWrite`
   - `offline_access`
4. Grant admin consent if your tenant requires it.
5. Copy the **Application (client) ID** and **Directory (tenant) ID**.

The plugin refuses `Mail.Send`, `Mail.ReadWrite.All`, `Mail.Read.All`, non-localhost redirect URIs, and non-Graph base URLs.

## App-only setup (opt-in)

App mode is for shared mailboxes and scheduled automation. Use it only when delegated access is not sufficient.

### 1. Register the application

1. Create a **single-tenant** App registration in Entra.
2. Under **Certificates & secrets**, upload the public certificate (`.cer`). Do not create a client secret.
3. Under **API permissions**, add the application permission Microsoft Graph `Mail.ReadWrite`.
4. Optionally add application `User.ReadBasic.All` (recommended) or `User.Read.All`, then grant admin consent. This is only needed for the user directory tools.
5. Do **not** grant tenant-wide admin consent for `Mail.ReadWrite` if you will scope access with Exchange Online RBAC. A tenant-wide grant can bypass or broaden the intended scope.

### 2. Scope access with Exchange Online RBAC for Applications

Run these commands in Exchange Online PowerShell. Replace the example IDs and mailboxes.

```powershell
Connect-ExchangeOnline

# Create a service principal object for the Entra application.
$sp = New-ServicePrincipal `
  -AppId "<entra-app-client-id>" `
  -ObjectId "<entra-service-principal-object-id>" `
  -DisplayName "Hermes Outlook"

# Restrict the application to the exact mailboxes it needs.
New-ManagementScope `
  -Name "Hermes Outlook Mailboxes" `
  -RecipientRestrictionFilter "PrimarySmtpAddress -eq 'shared@contoso.com' -or PrimarySmtpAddress -eq 'ops@contoso.com'"

# Grant the scoped Exchange application role.
New-ManagementRoleAssignment `
  -Name "Hermes Outlook Mail.ReadWrite" `
  -Role "Application Mail.ReadWrite" `
  -CustomResourceScope "Hermes Outlook Mailboxes" `
  -App $sp.ObjectId

# Verify access per mailbox.
Test-ServicePrincipalAuthorization `
  -Identity $sp.ObjectId `
  -Resource "shared@contoso.com"
```

If the application already has an unscoped Entra ID `Mail.ReadWrite` grant, remove it after the scoped Exchange role assignment is in place. Entra grants and Exchange RBAC grants are additive, so an unscoped grant defeats the mailbox restriction. Permission changes can take up to two hours to propagate; `Test-ServicePrincipalAuthorization` bypasses that cache.

### 3. Generate and protect a certificate

The private key must stay on the company server and must not be committed to the repository. A helper script is provided:

```powershell
.\scripts\rotate-app-certificate.ps1 -OutDir C:\certs\hermes-outlook
```

It creates a self-signed certificate, exports a password-protected PFX and a `.cer` file, and prints the thumbprint. Upload the `.cer` to Entra, store the PFX on the server, and put the passphrase in a separate file readable only by the Hermes service account.

### 4. Configure environment variables

```dotenv
GRAPH_AUTH_MODE=app
GRAPH_TENANT_ID=contoso.onmicrosoft.com
OUTLOOK_ENABLE_APP_MODE=true
GRAPH_APP_CLIENT_ID=00000000-0000-0000-0000-000000000000
GRAPH_CERT_PATHS=C:\certs\hermes-outlook\graph-prod.pfx
GRAPH_CERT_PASSPHRASE_FILE=C:\certs\hermes-outlook\passphrase.txt
OUTLOOK_MAILBOX_ALLOWLIST=shared@contoso.com,ops@contoso.com
OUTLOOK_DEFAULT_MAILBOX=shared@contoso.com
# OUTLOOK_STATE_DB=C:\Users\you\.hermes\outlook\state.db
```

To rotate certificates without downtime:

1. Generate and upload the new certificate.
2. Put both files in `GRAPH_CERT_PATHS` (comma-separated). The plugin tries them in order and skips unusable or expired entries.
3. Run `hermes outlook cert status` to confirm both certificates are usable.
4. Remove the old certificate path and revoke the old certificate in Entra after cutover.

## User directory (opt-in)

Directory tools are read-only and app-only. Enabling them does **not** grant mailbox
access: user mail requests still require the mailbox to be in
`OUTLOOK_MAILBOX_ALLOWLIST` and covered by Exchange Online RBAC.

1. Add application permission Microsoft Graph `User.ReadBasic.All` (or
   `User.Read.All` for richer profiles) and grant admin consent.
2. Enable the feature together with app mode and a certificate:

```dotenv
OUTLOOK_ENABLE_USER_DIRECTORY=true
```

3. Verify:

```powershell
hermes outlook users --query contoso --limit 20
hermes outlook user shared@contoso.com
```

`outlook_list_users` returns only `id`, `displayName`, `mail`, and `userPrincipalName`.
The directory feature requires `GRAPH_AUTH_MODE=app` or `auto`, a specific workforce
tenant, and `OUTLOOK_ENABLE_APP_MODE=true`.

## Configuration

### Where to change credentials

Credentials are read from the **Hermes environment file**, not from `plugin.yaml`
and not from this repository. Ask Hermes for the exact path:

```powershell
hermes config env-path
```

That normally prints `C:\Users\<you>\AppData\Local\hermes\.env` (or
`$HERMES_HOME\.env`). **Edit that file whenever credentials change.** The
repo's `.env.example` is only a template, and the repo-local `.env` is an
ignored development copy that Hermes reads only if `env-path` points to it.

After editing the file, restart Hermes so the new values are loaded, then
confirm them with `hermes outlook config` (it hides secrets).

Set these environment variables in the Hermes environment:

```dotenv
GRAPH_CLIENT_ID=00000000-0000-0000-0000-000000000000
GRAPH_TENANT_ID=organizations
GRAPH_REDIRECT_URI=http://localhost:8400
# OUTLOOK_TOKEN_CACHE=C:\Users\you\.hermes\outlook\token_cache.bin
```

- `GRAPH_CLIENT_ID` is required for delegated mode. App mode can use `GRAPH_APP_CLIENT_ID` as a fallback.
- `GRAPH_TENANT_ID` defaults to `organizations`. App mode requires a specific tenant ID or domain.
- `GRAPH_REDIRECT_URI` defaults to `http://localhost:8400` and must target localhost over HTTP or HTTPS.
- `OUTLOOK_TOKEN_CACHE` overrides the delegated cache location under `$HERMES_HOME/outlook/`.
- `OUTLOOK_STATE_DB` overrides the new-email watermark database location.

Optional limits: `GRAPH_SCOPES`, `GRAPH_BASE_URL`, `OUTLOOK_MAILBOX_USER`, `OUTLOOK_DEFAULT_PAGE_SIZE`, `OUTLOOK_MAX_PAGE_SIZE`, and retry/body-size settings. See `hermes_outlook/config.py`.

### When credentials change

Always edit the file returned by `hermes config env-path`, then restart Hermes.

| Change | Update | Then run |
| --- | --- | --- |
| New Entra app or tenant | `GRAPH_CLIENT_ID`, `GRAPH_TENANT_ID`, `GRAPH_REDIRECT_URI` | `hermes outlook logout`, `hermes outlook login`, `hermes outlook test` |
| Certificate rotation | `GRAPH_CERT_PATHS`, `GRAPH_CERT_THUMBPRINTS`, `GRAPH_CERT_PASSPHRASE_FILE` | `hermes outlook cert status`, `hermes outlook test --mailbox <address>` |
| Mailbox access | `OUTLOOK_MAILBOX_ALLOWLIST`, `OUTLOOK_DEFAULT_MAILBOX` | `hermes outlook test --mailbox <address>` |
| User directory | `OUTLOOK_ENABLE_USER_DIRECTORY`, app permission `User.ReadBasic.All` | `hermes outlook users --limit 5` |

Never commit the real `.env`, a certificate, or a passphrase file. Delegated
sign-in also caches a token outside `.env`; run `hermes outlook logout` after
changing `GRAPH_CLIENT_ID` or `GRAPH_TENANT_ID` so the old account is removed.

## New-email cron workflow

`outlook_search_new_emails` scans one or more mailboxes and folders for messages at or after a stored watermark. It stores only message ids and timestamps in SQLite; message bodies are not persisted.

Typical cron call:

```json
{
  "mailboxes": ["shared@contoso.com", "ops@contoso.com"],
  "folders": ["inbox"],
  "lookback_minutes": 120,
  "limit_per_mailbox": 50,
  "max_total": 200,
  "include_body": false,
  "advance_watermark": true,
  "state_key": "email-triage"
}
```

- The first run uses `lookback_minutes` when no watermark exists.
- Later runs use the stored watermark and deduplicate by message id.
- `max_total` caps the total returned. Mailboxes that would exceed the cap are deferred to the next run and their watermarks are not advanced.
- `advance_watermark=false` performs a read-only search and ignores stored state.
- Use a distinct `state_key` for each independent cron job.

## Installation

### Automated install and uninstall (Windows)

`scripts\hermes-outlook.bat` links this checkout into Hermes, validates the
plugin, installs dependencies, and enables it. Run it with no arguments for a
menu, or use an action directly:

```powershell
scripts\hermes-outlook.bat install
scripts\hermes-outlook.bat status
scripts\hermes-outlook.bat uninstall
scripts\hermes-outlook.bat uninstall --purge   # also delete token cache and state DB
```

The script refuses to delete a real plugin directory; it only removes the
junction it creates. Uninstall leaves the repository and the Hermes `.env`
untouched. `--purge` additionally removes `$HERMES_HOME\outlook` (cached token
and new-email watermark database).

The manual steps below are equivalent.

### Manual installation

1. **Prerequisites** — Hermes Agent 0.21 or newer on your `PATH`.
2. **Get the source**:

   ```powershell
   git clone <repo-url> hermes-outlook-tool
   cd hermes-outlook-tool
   ```

3. **Register the plugin with Hermes** — Hermes loads directory plugins from `$HERMES_HOME/plugins/<name>` (or one category level below it). Link this checkout into that directory:

   ```powershell
   $hermesHome = Split-Path (hermes config path)
   $plugins = Join-Path $hermesHome "plugins"
   New-Item -ItemType Directory -Force $plugins | Out-Null
   New-Item -ItemType Junction -Path (Join-Path $plugins "outlook") -Target (Get-Location)
   hermes plugins list
   hermes plugins enable outlook --no-allow-tool-override
   ```

4. **Install dependencies**:

   ```powershell
   hermes plugins doctor . --ci
   hermes plugins validate . --install-deps
   ```

   Or install manually into the active environment:

   ```powershell
   pip install -e ".[dev]"
   ```

5. **Configure** the delegated and/or app-only environment variables above.
6. **Verify** with [Sign in and test](#sign-in-and-test).

To update later, `git pull` in this checkout — the junction keeps the plugin current automatically.

## Sign in and test

```powershell
hermes outlook config
hermes outlook status
hermes outlook login
hermes outlook test
```

`login` opens a browser for delegated PKCE sign-in. In app mode it verifies certificate authentication instead. Use `--mailbox` for a shared mailbox:

```powershell
hermes outlook test --mailbox shared@contoso.com
hermes outlook cert status
```

To sign out and remove the cached delegated account:

```powershell
hermes outlook logout
```

## Security model

- Delegated OAuth remains the default; app-only access requires an explicit enable flag and certificate.
- No client secrets; app credentials are certificate-based, with optional multi-certificate rotation.
- The certificate passphrase can be read from `GRAPH_CERT_PASSPHRASE_FILE` and is excluded from config output.
- App mode enforces `OUTLOOK_MAILBOX_ALLOWLIST` before every request.
- Exchange Online RBAC for Applications is required for real tenant-wide deployments; avoid unscoped Entra grants.
- Delegated MSAL cache is encrypted with Windows DPAPI and fails closed if secure storage is unavailable.
- Graph requests are restricted to the configured Graph host.
- `@odata.nextLink` values must stay on the configured Graph host and under the selected mailbox prefix (`/me` or `/users/{id}`).
- Graph redirects are rejected; 401 triggers one token refresh; 429/5xx are retried with backoff.
- HTML bodies are reduced to text, with `<script>` and `<style>` removed.
- Message content is labeled `content_trust: "untrusted_external"` and includes a security notice for the model.
- No send, delete, or destructive move tools are registered.

## Development

```powershell
uv venv .venv
uv pip install --python .venv\Scripts\python.exe -e ".[dev]"
.venv\Scripts\python.exe -m pytest
```

The test suite uses `httpx.MockTransport`; it does not call Microsoft Graph.

### Tool tester

`scripts/try_tools.py` is an interactive menu that calls each registered tool
one at a time and prints the same JSON envelope Hermes receives. Use it to
inspect real output after configuring credentials:

```powershell
.venv\Scripts\python.exe scripts\try_tools.py
```

The tester loads credentials before calling a tool, in this order:

1. variables already set in the process environment (highest precedence)
2. `--env-file PATH` when supplied
3. the repo-root `.env`
4. the Hermes env file from `hermes config env-path` (fills any missing
   keys, such as app certificate settings)

`HERMES_HOME` is set from the Hermes env file location when it is not already
defined, so the token cache and new-email database resolve to the same paths
Hermes uses. No secret values are printed.

Verify settings without calling Microsoft Graph:

```powershell
.venv\Scripts\python.exe scripts\try_tools.py --check-config
.venv\Scripts\python.exe scripts\try_tools.py --env-file C:\path\to\.env --check-config
```

It also supports non-interactive checks (on Windows PowerShell, escape the
inner JSON quotes):

```powershell
.venv\Scripts\python.exe scripts\try_tools.py --list
.venv\Scripts\python.exe scripts\try_tools.py outlook_get_email --args '{\"message_id\":\"<id>\"}'
```

The menu prompts for required fields, applies schema defaults, validates
integers and enums, and accepts comma-separated or JSON-array values for list
fields. `r` resets cached Graph clients and `q` exits. If a tool reports
`AUTH_REQUIRED`, run `hermes outlook login` once and retry.

## Limitations

- Delegated mode can only access the signed-in user's mailbox. Shared mailboxes require app mode.
- App mode rejects multi-tenant authorities such as `consumers`.
- Search uses `$search` KQL, so date filters are date-level.
- Draft attachments are not supported.
- Attachment content is not downloaded; only metadata is listed.
- Folder names that are duplicated require an explicit folder ID.
- The watermark database is local to one host. Do not share a state database between hosts without external coordination.
