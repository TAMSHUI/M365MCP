import { z } from "zod";
import { isAbsolute, resolve } from "node:path";
import { AppError } from "./errors.js";
import { DEFAULT_CALENDAR_TIMEZONE, validateCalendarTimeZone } from "./calendar-time.js";

export interface Config {
  clientId?: string;
  allowWrite: boolean;
  allowExternalSend: boolean;
  allowNonPublicDownloads?: boolean;
  downloadDir?: string;
  downloadStagingDir?: string;
  stateDir?: string;
  calendarTimeZone?: string;
}

function flag(env: NodeJS.ProcessEnv, name: string, defaultValue = false): boolean {
  const value = env[name] ?? String(defaultValue);
  if (value !== "true" && value !== "false") {
    throw new AppError("CONFIG_ERROR", `${name} must be true or false.`);
  }
  return value === "true";
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const clientId = env.CLIENT_ID;
  if (clientId && !z.string().uuid().safeParse(clientId).success) {
    throw new AppError("CONFIG_ERROR", "CLIENT_ID must be your own app registration's Application (client) ID (UUID).");
  }
  const downloadDir = env.M365_DOWNLOAD_DIR;
  if (downloadDir && !isAbsolute(downloadDir)) {
    throw new AppError("CONFIG_ERROR", "M365_DOWNLOAD_DIR must be an absolute directory path.");
  }
  const downloadStagingDir = env.M365_DOWNLOAD_STAGING_DIR;
  if (downloadStagingDir !== undefined && (!isAbsolute(downloadStagingDir) || resolve(downloadStagingDir) === resolve(downloadStagingDir, ".."))) {
    throw new AppError("CONFIG_ERROR", "M365_DOWNLOAD_STAGING_DIR must be an absolute non-root directory path.");
  }
  const stateDir = env.M365_STATE_DIR;
  if (stateDir !== undefined && (!isAbsolute(stateDir) || resolve(stateDir) === resolve(stateDir, ".."))) {
    throw new AppError("CONFIG_ERROR", "M365_STATE_DIR must be an absolute non-root directory path.");
  }
  return {
    ...(clientId ? { clientId } : {}),
    allowWrite: flag(env, "M365_ALLOW_WRITE"),
    allowExternalSend: flag(env, "M365_ALLOW_EXTERNAL_SEND"),
    allowNonPublicDownloads: flag(env, "M365_ALLOW_NONPUBLIC_DOWNLOADS", true),
    calendarTimeZone: validateCalendarTimeZone(env.M365_CALENDAR_TIMEZONE ?? DEFAULT_CALENDAR_TIMEZONE),
    ...(downloadDir ? { downloadDir } : {}),
    ...(downloadStagingDir ? { downloadStagingDir } : {}),
    ...(stateDir ? { stateDir } : {}),
  };
}

export function scopesFor(config: Config): string[] {
  const scopes = config.allowWrite
    ? ["Mail.ReadWrite", "Calendars.ReadWrite", "Files.ReadWrite", "Contacts.ReadWrite"]
    : ["Mail.Read", "Calendars.Read", "Files.Read", "Contacts.Read"];
  if (config.allowWrite && config.allowExternalSend) scopes.push("Mail.Send");
  return scopes;
}

export function requireWrite(config: Config, external = false): void {
  if (!config.allowWrite) {
    throw new AppError("WRITE_DISABLED", "Set M365_ALLOW_WRITE=true in the host, then explicitly login with matching flags.");
  }
  if (external && !config.allowExternalSend) {
    throw new AppError("EXTERNAL_SEND_DISABLED", "This can send mail/invitations/updates/cancellations. M365_ALLOW_EXTERNAL_SEND=true is also required.");
  }
}
