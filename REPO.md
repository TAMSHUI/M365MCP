# M365MCP

Canonical repository for the personal Microsoft 365 STDIO MCP server formerly
kept under `PersonalHub-MCP/m365-personal/`.

Remote Access-protected HTTP for agents is still provided by
[`PersonalHub-MCP`](https://github.com/TAMSHUI/PersonalHub-MCP) at the independent
mount `/m365/mcp` (or a dedicated M365-only gateway process). This repository is
the STDIO server + Graph client source of truth.

GitHub: https://github.com/TAMSHUI/M365MCP

See `README.md` for build, auth (MSAL / Keychain), and tool boundaries.

Sibling Mi Home MCP source: [`MijiaMCP`](https://github.com/TAMSHUI/MijiaMCP).
