# Installation Log — Hermes Outlook Tool

Steps performed to install and enable this plugin on the local machine.

## Environment

- OS: Windows (DPAPI is used for the delegated token cache)
- Hermes Agent: v0.22.5 (satisfies `requires_hermes: ">=0.21"`)
- Hermes config: `C:\Users\user\AppData\Local\hermes\config.yaml`
- Hermes home: `C:\Users\user\AppData\Local\hermes`
- Plugin checkout: `C:\vajra\Hermes-Outlook-Tool`

## Automated installer

`scripts\hermes-outlook.bat` performs steps 1–3 (link, validate/install deps, enable)
and detects the Hermes home by locating `config.yaml` on disk, so it does not pipe
`hermes config path`.

```powershell
scripts\hermes-outlook.bat install
scripts\hermes-outlook.bat status
scripts\hermes-outlook.bat uninstall
scripts\hermes-outlook.bat uninstall --purge   # also delete token cache and state DB
```

Run it with no arguments for a menu. The manual steps below are equivalent.

## 1. Link the plugin into the Hermes plugins directory

Hermes loads directory plugins from `$HERMES_HOME/plugins/<name>`, so the checkout
is exposed there with a directory junction:

```powershell
$hermesHome = Split-Path (hermes config path)   # C:\Users\user\AppData\Local\hermes
$plugins = Join-Path $hermesHome "plugins"
New-Item -ItemType Directory -Force $plugins | Out-Null

$target = Join-Path $plugins "outlook" # if already installed
Remove-Item $target -Recurse -Force

New-Item -ItemType Junction -Path (Join-Path $plugins "outlook") -Target (Get-Location)
```

Result: `C:\Users\user\AppData\Local\hermes\plugins\outlook` →
`C:\vajra\Hermes-Outlook-Tool`.

## 2. Enable the plugin

```powershell
hermes plugins list
hermes plugins enable outlook --no-allow-tool-override
```

`--no-allow-tool-override` keeps the Outlook tools from shadowing Hermes built-ins.
Current manifest: 19 tools, 0 hooks.

## 3. Validate and install dependencies

```powershell
hermes plugins doctor . --ci
hermes plugins validate . --install-deps
```

Expected checks:

- manifest parses (`outlook 0.3.0`, standalone)
- import and `register()` succeed in isolation
- 19 declared tools match registrations, no built-in collisions, security scan safe
- Python dependencies installed (`cryptography`, `httpx`, `msal`, `msal-extensions`, `pydantic`)

## 4. Configure delegated Microsoft Graph credentials

The plugin reads config from the Hermes environment file
(`hermes config env-path` → `C:\Users\user\AppData\Local\hermes\.env`).
Delegated setup uses:

```dotenv
# Hermes Outlook Tool (Microsoft Graph)
GRAPH_CLIENT_ID=7fb28125-4a7b-4332-a083-b664303cd2c1
GRAPH_TENANT_ID=consumers
GRAPH_REDIRECT_URI=http://localhost:8400
```

These values match the repo's local `.env`. The Entra app registration must have a
**Mobile and desktop applications** redirect URI `http://localhost:8400` and delegated
Graph permissions `Mail.ReadWrite` + `offline_access`.

> Note: appending to this file requires a direct write
> (`[System.IO.File]::AppendAllText`); `Add-Content` fails with
> "Stream was not readable" in this shell.

## 5. Optional: configure app-only access for shared mailboxes

App mode is disabled by default. It requires a real workforce tenant and a certificate.
`GRAPH_TENANT_ID=consumers` is valid for delegated sign-in but **invalid** for app mode.

```dotenv
GRAPH_AUTH_MODE=app
GRAPH_TENANT_ID=contoso.onmicrosoft.com
OUTLOOK_ENABLE_APP_MODE=true
GRAPH_APP_CLIENT_ID=<app-client-id>
GRAPH_CERT_PATHS=C:\certs\hermes-outlook\graph-prod.pfx
GRAPH_CERT_PASSPHRASE_FILE=C:\certs\hermes-outlook\passphrase.txt
OUTLOOK_MAILBOX_ALLOWLIST=shared@contoso.com,ops@contoso.com
OUTLOOK_DEFAULT_MAILBOX=shared@contoso.com
# OUTLOOK_STATE_DB=C:\Users\user\AppData\Local\hermes\outlook\state.db
```

Generate a certificate with the included script (creates a self-signed RSA 2048-bit
certificate, exports a password-protected `.pfx` plus a `.cer` for Entra, and removes
the private key from the local certificate store):

```powershell
.\scripts\rotate-app-certificate.ps1 `
  -OutDir C:\certs\hermes-outlook `
  -BaseName graph-prod `
  -Subject "CN=Hermes Outlook Graph" `
  -YearsValid 2
```

The script prompts for a PFX passphrase. It prints the thumbprint and file paths.
Upload the generated `.cer` to the Entra app registration (Certificates & secrets ->
Certificates -> Upload certificate), store the `.pfx` on the server with restricted
file permissions, write the passphrase to a protected file, and set
`GRAPH_CERT_PASSPHRASE_FILE` to that file. Scope the app with Exchange Online RBAC
for Applications. See `README.md` for the full RBAC commands and rotation steps.

Manual alternative (OpenSSL):

```powershell
openssl req -x509 -newkey rsa:2048 -keyout graph-prod.key -out graph-prod.cer `
  -days 730 -nodes -subj "/CN=Hermes Outlook Graph"
openssl pkcs12 -export -out graph-prod.pfx -inkey graph-prod.key -in graph-prod.cer
```

Upload `graph-prod.cer` to Entra and point `GRAPH_CERT_PATHS` at `graph-prod.pfx`.

## 6. Verify

```powershell
hermes outlook config
hermes outlook status
hermes outlook cert status
```

Delegated output before sign-in:

```json
{
  "authenticated": false,
  "auth_mode": "delegated",
  "account": null,
  "cache": "C:\\Users\\user\\AppData\\Local\\hermes\\outlook\\token_cache.bin"
}
```

## 7. Remaining manual steps

Delegated sign-in:

```powershell
hermes outlook login     # browser PKCE sign-in
hermes outlook test      # verifies Inbox access via Graph
hermes outlook logout    # optional: clear cached account
```

App-only verification:

```powershell
hermes outlook login --mailbox shared@contoso.com
hermes outlook test --mailbox shared@contoso.com
```

## Uninstall

```powershell
scripts\hermes-outlook.bat uninstall
```

The script verifies the path is a junction before removing it, so a real plugin
directory is never deleted. The repository and the Hermes `.env` are left untouched.
Add `--purge` to also delete `$HERMES_HOME\outlook` (cached token and new-email
watermark database).

Manual equivalent:

```powershell
hermes plugins disable outlook
Remove-Item (Join-Path $env:LOCALAPPDATA "hermes\plugins\outlook")   # removes the junction only
```
