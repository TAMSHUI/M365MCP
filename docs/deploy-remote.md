# Deploy M365 HTTP MCP (Cloudflare Access + Tunnel)

This repository ships a standalone Streamable HTTP MCP front end in `remote/`. It fronts the same STDIO M365 server built from this repo (`npm run build` produces `dist/tools.js` at the repo root or your deployed app copy). It does not depend on PersonalHub-MCP aggregation.

## Preferred client URL

`https://m365-mcp.matrixfly.org/mcp`

Use a dedicated Cloudflare Access application and Tunnel hostname for this host (two-host layout: separate from any multi-service `mcp.matrixfly.org` gateway). The Tunnel should forward to `http://127.0.0.1:3000` on the Mac that runs the M365 app.

Unauthenticated requests must receive **401** with `Cache-Control: no-store`. The origin validates the `Cf-Access-Jwt-Assertion` header (audience, issuer, signature, and configured email).

## Run layout (example)

| Path | Purpose |
|------|---------|
| `/Users/SHUAI/Services/mcp/m365-personal/app` | Built Node M365 app (`dist/tools.js`) |
| `/Users/SHUAI/Services/mcp/m365-personal/cache` | Shared MSAL state |
| `/Users/SHUAI/Services/mcp/m365-personal/http` | Python package install, config, logs |
| `/Users/SHUAI/Services/mcp/m365-personal/http/.venv` | Virtualenv for `m365-mcp-http` |
| `/Users/SHUAI/Services/mcp/m365-personal/http/config/m365-mcp.json` | Private JSON config (`0600`, parent `0700`) |

Copy `deploy/m365-mcp.example.json` to the private config path and adjust issuer, audience, email, hostnames, and directories.

## Install Python package

```bash
cd /Users/SHUAI/Services/mcp/m365-personal/http
/opt/homebrew/bin/python3.12 -m venv .venv
.venv/bin/python -m pip install -r app/requirements.lock.txt
.venv/bin/python -m pip install --no-deps --no-build-isolation -e app
.venv/bin/python -m pip check
```

After cloning or copying from this repo, `app/` is the `remote/` subtree (package root with `pyproject.toml` and `m365_mcp_http/`).

Shared Node remains `/opt/homebrew/bin/node`. The HTTP server spawns the M365 STDIO backend via `m365_backend.mjs` with `M365_APP_DIR` set to your built app directory.

## Foreground start

```bash
cd /Users/SHUAI/Services/mcp/m365-personal/http
.venv/bin/python -m m365_mcp_http \
  --config /Users/SHUAI/Services/mcp/m365-personal/http/config/m365-mcp.json \
  --log-dir /Users/SHUAI/Services/mcp/m365-personal/http/logs
```

## launchd

Template: `deploy/local.personal.m365-mcp.plist` (label `local.personal.m365-mcp`).

Do not load the template over a running service without draining MCP sessions and confirming Tunnel routing.

## Cloudflare checklist

1. Access application for `m365-mcp.matrixfly.org` with the expected audience tag.
2. Policy allowing only the configured email (and any IdP rules you already use).
3. Managed OAuth / connector callbacks for each client (Claude, Copilot, Grok, etc.) on this Access app if required.
4. Tunnel ingress: hostname `m365-mcp.matrixfly.org` → `http://127.0.0.1:3000`.
5. Smoke: `curl -sS -o /dev/null -w "%{http_code}" https://m365-mcp.matrixfly.org/mcp` should print `401`.

## Optional config fields

Same semantics as the PersonalHub gateway for M365-only settings: `m365_download_staging_dir`, `m365_allow_nonpublic_downloads`, `m365_calendar_timezone`, `session_idle` (default 28800), `session_lifetime`, `max_sessions` (default 12), `jwt_leeway` (default 60, max 300).