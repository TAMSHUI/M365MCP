import { realpathSync } from "node:fs";
import { createRequire } from "node:module";
import { isAbsolute, join } from "node:path";
import { pathToFileURL } from "node:url";
import { CorrelatingTransport } from "./correlating_transport.mjs";

const configuredApp = process.env.M365_APP_DIR;
if (!configuredApp || !isAbsolute(configuredApp)) {
  throw new Error("M365_APP_DIR must be the absolute path to the M365 app");
}
const app = realpathSync(configuredApp);
const requireFromApp = createRequire(join(app, "package.json"));
const load = (path) => import(pathToFileURL(path).href);
const [{ StdioServerTransport }, { Auth }, { loadConfig }, { Graph }, { createMcpServer }] =
  await Promise.all([
    load(requireFromApp.resolve("@modelcontextprotocol/sdk/server/stdio.js")),
    load(join(app, "dist/auth.js")),
    load(join(app, "dist/config.js")),
    load(join(app, "dist/graph.js")),
    load(join(app, "dist/tools.js")),
  ]);
const config = loadConfig();
const server = createMcpServer(config, new Graph(new Auth(config)));
await server.connect(new CorrelatingTransport(new StdioServerTransport()));
const shutdown = () => { void server.close().catch(() => { process.exitCode = 1; }); };
process.once("SIGINT", shutdown);
process.once("SIGTERM", shutdown);
