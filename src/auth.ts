import { createHash, randomBytes, timingSafeEqual } from "node:crypto";
import { createServer } from "node:http";
import { mkdir } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";
import {
  AuthError,
  InteractionRequiredAuthError,
  LogLevel,
  PublicClientApplication,
} from "@azure/msal-node";
import {
  DataProtectionScope,
  PersistenceCachePlugin,
  PersistenceCreator,
} from "@azure/msal-node-extensions";
import open from "open";
import { type Config, scopesFor } from "./config.js";
import { AppError } from "./errors.js";

export interface TokenProvider {
  getToken(): Promise<string>;
}

export class Auth implements TokenProvider {
  private initialization?: ReturnType<Auth["initialize"]>;
  private queue: Promise<unknown> = Promise.resolve();

  constructor(private readonly config: Config) {}

  private async initialize() {
    if (!this.config.clientId) {
      throw new AppError("AUTH_REQUIRED", "Set CLIENT_ID to your own app ID, build, and run the explicit login command before using Graph tools.");
    }
    const directory = join(this.config.stateDir ?? join(homedir(), ".m365-personal-mcp"), this.config.clientId);
    await mkdir(directory, { recursive: true, mode: 0o700 });
    let persistence;
    try {
      persistence = await PersistenceCreator.createPersistence({
        cachePath: join(directory, "cache"),
        dataProtectionScope: DataProtectionScope.CurrentUser,
        serviceName: `m365-personal-mcp.${this.config.clientId}`,
        accountName: "msal-cache",
        usePlaintextFileOnLinux: false,
        loggerOptions: { loggerCallback: () => {}, piiLoggingEnabled: false },
      });
    } catch {
      throw new AppError("SECURE_STORAGE_UNAVAILABLE", "Cannot initialize OS secure storage. Unlock/allow macOS Keychain (or configure Windows DPAPI / Linux Secret Service); plaintext fallback is disabled.");
    }
    const pca = new PublicClientApplication({
      auth: {
        clientId: this.config.clientId,
        authority: "https://login.microsoftonline.com/consumers",
      },
      cache: { cachePlugin: new PersistenceCachePlugin(persistence) },
      system: {
        loggerOptions: { logLevel: LogLevel.Error, piiLoggingEnabled: false, loggerCallback: () => {} },
      },
    });
    return { pca, persistence };
  }

  private ready() {
    this.initialization ??= this.initialize();
    return this.initialization;
  }

  private exclusive<T>(operation: () => Promise<T>): Promise<T> {
    const result = this.queue.then(operation);
    this.queue = result.then(() => undefined, () => undefined);
    return result;
  }

  getToken(): Promise<string> {
    return this.exclusive(async () => {
      const { pca } = await this.ready();
      const accounts = await pca.getTokenCache().getAllAccounts();
      if (accounts.length !== 1 || !accounts[0]) {
        throw new AppError("AUTH_REQUIRED", "No unique signed-in account. Run logout and login explicitly with the same CLIENT_ID and write/send flags.");
      }
      try {
        const result = await pca.acquireTokenSilent({ account: accounts[0], scopes: scopesFor(this.config) });
        if (!result?.accessToken) throw new AppError("AUTH_REQUIRED", "Run login explicitly to grant the required delegated scopes.");
        return result.accessToken;
      } catch (error) {
        if (error instanceof AppError) throw error;
        if (error instanceof InteractionRequiredAuthError) {
          throw new AppError("AUTH_REQUIRED", "Interactive consent/sign-in is required. Run login explicitly with matching flags; the MCP never opens a browser.");
        }
        throw new AppError("AUTH_FAILED", "Silent token acquisition failed. Check network and secure storage; rerun login if necessary.");
      }
    });
  }

  async status(): Promise<Record<string, unknown>> {
    const { pca } = await this.ready();
    const accounts = await pca.getTokenCache().getAllAccounts();
    return { cachedAccounts: accounts.length, scopesRequested: scopesFor(this.config), tokenValidityChecked: false };
  }

  async logout(): Promise<void> {
    const { pca, persistence } = await this.ready();
    for (const account of await pca.getTokenCache().getAllAccounts()) {
      await pca.getTokenCache().removeAccount(account);
    }
    await persistence.delete();
  }

  async login(): Promise<void> {
    const { pca } = await this.ready();
    if ((await pca.getTokenCache().getAllAccounts()).length > 0) {
      throw new AppError("ALREADY_SIGNED_IN", "Stop MCP servers and run logout before signing in again or changing accounts/scopes.");
    }
    const verifier = randomBytes(32).toString("base64url");
    const challenge = createHash("sha256").update(verifier).digest("base64url");
    const state = randomBytes(32).toString("base64url");
    const scopes = scopesFor(this.config);
    const server = createServer();
    server.requestTimeout = 10_000;
    server.headersTimeout = 10_000;
    let timer: NodeJS.Timeout | undefined;
    let rejectCode: (error: Error) => void = () => {};
    let redirectUri = "";
    const codePromise = new Promise<string>((resolve, reject) => {
      rejectCode = reject;
      server.on("request", (req, res) => {
        res.setHeader("Content-Type", "text/plain; charset=utf-8");
        res.setHeader("Cache-Control", "no-store");
        res.setHeader("Referrer-Policy", "no-referrer");
        let url: URL;
        try {
          url = new URL(req.url ?? "/", "http://localhost");
        } catch {
          res.writeHead(400).end("Invalid callback URL");
          return;
        }
        if (req.method !== "GET" || url.pathname !== "/" || req.headers.host !== new URL(redirectUri).host) {
          res.writeHead(404).end("Not found");
          return;
        }
        const returnedState = url.searchParams.get("state") ?? "";
        const stateBuffer = Buffer.from(returnedState);
        const expected = Buffer.from(state);
        if (stateBuffer.length !== expected.length || !timingSafeEqual(stateBuffer, expected)) {
          res.writeHead(400).end("Invalid OAuth state");
          return;
        }
        const code = url.searchParams.get("code");
        if (!code || url.searchParams.has("error")) {
          res.writeHead(400).end("Authorization failed. Return to the terminal.");
          reject(new AppError("LOGIN_DECLINED", "Microsoft sign-in/consent was declined or failed."));
          return;
        }
        res.end("Authorization received. Return to the terminal to check completion.");
        resolve(code);
      });
      server.on("error", () => reject(new AppError("LOGIN_LISTENER_FAILED", "Cannot start the local OAuth callback listener.")));
    });
    // Attach a handler immediately, including while discovery/browser startup runs.
    void codePromise.catch(() => {});
    try {
      await new Promise<void>((resolve, reject) => {
        server.once("error", reject);
        server.listen(0, "127.0.0.1", resolve);
      });
      const address = server.address();
      if (!address || typeof address === "string") throw new AppError("LOGIN_LISTENER_FAILED", "No loopback port available.");
      redirectUri = `http://localhost:${address.port}`;
      timer = setTimeout(() => rejectCode(new AppError("LOGIN_TIMEOUT", "Sign-in timed out after five minutes. Run login again.")), 300_000);
      const authUrl = await pca.getAuthCodeUrl({
        scopes, redirectUri, state, codeChallenge: challenge, codeChallengeMethod: "S256", prompt: "select_account",
      });
      process.stderr.write("Opening Microsoft sign-in in your browser. Finish sign-in within five minutes.\n");
      await open(authUrl, { wait: false });
      const code = await codePromise;
      const result = await pca.acquireTokenByCode({ code, scopes, redirectUri, codeVerifier: verifier });
      if (!result?.account) throw new AppError("AUTH_FAILED", "Microsoft did not return an account.");
      process.stderr.write("Signed in; token cache saved to OS secure storage. No live Graph write was performed.\n");
    } catch (error) {
      if (error instanceof AppError) throw error;
      if (error instanceof AuthError) {
        throw new AppError("LOGIN_FAILED", "Microsoft authorization failed. Check personal-account app registration, localhost redirect and consent.");
      }
      throw new AppError("LOGIN_FAILED", "Could not complete browser login or secure cache persistence. Check browser, network and OS secure storage.");
    } finally {
      if (timer) clearTimeout(timer);
      server.closeAllConnections();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    }
  }
}
