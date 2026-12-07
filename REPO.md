# M365MCP

Canonical repository for the personal Microsoft 365 STDIO MCP server formerly
kept under `PersonalHub-MCP/m365-personal/`.

This repository is the STDIO server + Graph client source of truth. A **standalone**
remote HTTP path (`remote/`, package `m365-mcp-http`) provides Streamable HTTP with
Cloudflare Access JWT; see [REMOTE.md](REMOTE.md) and [docs/deploy-remote.md](docs/deploy-remote.md).

[`PersonalHub-MCP`](https://github.com/TAMSHUI/PersonalHub-MCP) may still host a
combined M365 + Mi Home gateway at `https://mcp.matrixfly.org/mcp`; that is separate
from the dedicated M365 host above.

GitHub: https://github.com/TAMSHUI/M365MCP

See `README.md` for build, auth (MSAL / Keychain), and tool boundaries.

Sibling Mi Home MCP source: [`MijiaMCP`](https://github.com/TAMSHUI/MijiaMCP).
