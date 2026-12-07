import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { Auth } from "./auth.js";
import { loadConfig } from "./config.js";
import { publicError } from "./errors.js";
import { Graph } from "./graph.js";
import { createMcpServer } from "./tools.js";

async function main(): Promise<void> {
  const command = process.argv[2] ?? "serve";
  if (process.argv.length > 3 || !["serve", "login", "logout", "status"].includes(command)) {
    process.stderr.write("Usage: node dist/cli.js [serve|login|logout|status]\n");
    process.exitCode = 1;
    return;
  }
  const config = loadConfig();
  const auth = new Auth(config);
  if (command === "login") {
    await auth.login();
  } else if (command === "logout") {
    await auth.logout();
    process.stderr.write("Local app token cache removed. Browser sessions/remote consent are not revoked. Restart all MCP processes.\n");
  } else if (command === "status") {
    process.stderr.write(`${JSON.stringify(await auth.status(), null, 2)}\n`);
  } else {
    const server = createMcpServer(config, new Graph(auth));
    await server.connect(new StdioServerTransport());
    const shutdown = () => { void server.close().catch(() => { process.exitCode = 1; }); };
    process.once("SIGINT", shutdown);
    process.once("SIGTERM", shutdown);
  }
}

main().catch((error: unknown) => {
  process.stderr.write(`${JSON.stringify(publicError(error))}\n`);
  process.exitCode = 1;
});
