# Deploy M365 HTTP MCP (Cloudflare Access + Tunnel)

This repository ships a standalone Streamable HTTP MCP front end in `remote/`. It fronts the same STDIO M365 server built from this repo (`npm run build` produces `dist/tools.js`). It does not depend on PersonalHub-MCP aggregation.

## Client URL

`https://mcp.matrixfly.org/M365MCP`

One public hostname shared with Mi Home; path-prefix routing separates the services. The origin mounts Streamable HTTP at **`/M365MCP`** (not `/mcp`). Clients should use that exact URL — no trailing `/mcp`.

Unauthenticated requests must receive **401** with `Cache-Control: no-store`. The origin validates the `Cf-Access-Jwt-Assertion` header (audience, issuer, signature, and configured email).

## Cloudflare Tunnel (single hostname, path prefixes)

Keep Access on `mcp.matrixfly.org`. Add/adjust Tunnel ingress so paths go to the correct loopback ports (order matters — more specific paths before catch-alls):

| Public path | Origin |
|---|---|
| `mcp.matrixfly.org/M365MCP*` | `http://127.0.0.1:3000` |
| `mcp.matrixfly.org/MijiaMCP*` | `http://127.0.0.1:3001` |

Do **not** use separate hostnames `m365-mcp.matrixfly.org` / `mijia-mcp.matrixfly.org`.

`public_host` in config remains `mcp.matrixfly.org` (DNS rebinding allowlist). One Access application can cover both paths, or use path-scoped policies if you prefer separate audiences later.

## Run layout (example)

| Path | Purpose |
|------|---------|
| `/Users/SHUAI/Services/mcp/m365-personal/app` | Built Node M365 app (`dist/tools.js`) |
| `/Users/SHUAI/Services/mcp/m365-personal/cache` | Shared MSAL state |
| `/Users/SHUAI/Services/mcp/m365-personal/http` | Python package install, config, logs |
| `/Users/SHUAI/Services/mcp/m365-personal/http/.venv` | Virtualenv for `m365-mcp-http` |
| `/Users/SHUAI/Services/mcp/m365-personal/http/config/m365-mcp.json` | Private JSON config (`0600`, parent `0700`) |

Copy `deploy/m365-mcp.example.json` to the private config path and adjust issuer, audience, email, and directories. Set `"public_host": "mcp.matrixfly.org"`.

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

Listens on `127.0.0.1:3000/M365MCP`.

## launchd

Template: `deploy/local.personal.m365-mcp.plist` (label `local.personal.m365-mcp`).

Do not load the template over a running service without draining MCP sessions and confirming Tunnel routing.

## Cloudflare checklist

1. Access application covering `mcp.matrixfly.org` (reuse or path-scope as needed).
2. Policy allowing only the configured email.
3. Managed OAuth / connector callbacks for each client on this Access app if required.
4. Tunnel path ingress: `/M365MCP*` → `http://127.0.0.1:3000`.
5. Smoke: `curl -sS -o /dev/null -w "%{http_code}" https://mcp.matrixfly.org/M365MCP` should print `401`.

## Optional config fields

Same semantics as the PersonalHub gateway for M365-only settings: `m365_download_staging_dir`, `m365_allow_nonpublic_downloads`, `m365_calendar_timezone`, `session_idle` (default 28800), `session_lifetime`, `max_sessions` (default 12), `jwt_leeway` (default 60, max 300).
