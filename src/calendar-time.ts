import { AppError } from "./errors.js";

export const DEFAULT_CALENDAR_TIMEZONE = "Asia/Shanghai";

export function validateCalendarTimeZone(value: string): string {
  if (!/^[A-Za-z0-9._+-]+(?:\/[A-Za-z0-9._+-]+)*$/.test(value) || value.length > 128) {
    throw new AppError("CONFIG_ERROR", "M365_CALENDAR_TIMEZONE must be a valid IANA timezone.");
  }
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: value }).format(0);
  } catch {
    throw new AppError("CONFIG_ERROR", "M365_CALENDAR_TIMEZONE must be a valid IANA timezone.");
  }
  return value;
}

function wallTime(value: Date, zone: string): string {
  const parts = new Intl.DateTimeFormat("en-US", {
    timeZone: zone, calendar: "iso8601", numberingSystem: "latn", hourCycle: "h23",
    year: "numeric", month: "2-digit", day: "2-digit",
    hour: "2-digit", minute: "2-digit", second: "2-digit",
  }).formatToParts(value);
  const part = (name: Intl.DateTimeFormatPartTypes) => {
    const found = parts.find((item) => item.type === name)?.value;
    if (!found) throw new AppError("INVALID_GRAPH_RESPONSE", "Unable to resolve a calendar timezone.");
    return found.padStart(name === "year" ? 4 : 2, "0");
  };
  return `${part("year")}-${part("month")}-${part("day")}T${part("hour")}:${part("minute")}:${part("second")}.${String(value.getUTCMilliseconds()).padStart(3, "0")}`;
}

function normalizedWallTime(value: string): string {
  const match = /^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.(\d{1,7}))?$/.exec(value);
  if (!match) throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an invalid calendar date-time.");
  const normalized = `${match[1]}.${(match[2] ?? "").padEnd(3, "0").slice(0, 3)}`;
  const instant = new Date(`${normalized}Z`);
  if (!Number.isFinite(instant.getTime()) || instant.toISOString().slice(0, -1) !== normalized) {
    throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an invalid calendar date-time.");
  }
  return normalized;
}

function possibleInstants(local: string, zone: string): number[] {
  const desired = Date.parse(`${local}Z`);
  const offsets = new Set<number>();
  for (const hours of [-48, -24, -12, 0, 12, 24, 48]) {
    const sample = desired + hours * 3_600_000;
    offsets.add(Date.parse(`${wallTime(new Date(sample), zone)}Z`) - sample);
  }
  return [...offsets]
    .map((offset) => desired - offset)
    .filter((candidate) => wallTime(new Date(candidate), zone) === local);
}

export function graphEventTime(input: string, zone: string): { dateTime: string; timeZone: string } {
  const instant = new Date(input);
  const local = wallTime(instant, zone);
  const candidates = possibleInstants(local, zone);
  if (candidates.length !== 1 || candidates[0] !== instant.getTime()) {
    throw new AppError(
      "AMBIGUOUS_LOCAL_TIME",
      "This local calendar time is ambiguous in the configured timezone. Choose an unambiguous time before writing the event.",
    );
  }
  return { dateTime: local, timeZone: zone };
}

function graphDateTime(value: unknown): { local: string; sourceZone: string } {
  if (!value || typeof value !== "object" || !("dateTime" in value) || typeof value.dateTime !== "string"
    || !("timeZone" in value) || typeof value.timeZone !== "string") {
    throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an all-day event without a valid timezone and date.");
  }
  const sourceZone = value.timeZone === "China Standard Time" ? "Asia/Shanghai" : value.timeZone;
  const local = normalizedWallTime(value.dateTime);
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: sourceZone }).format(0);
  } catch {
    throw new AppError("GRAPH_TIMEZONE_UNSUPPORTED", "Graph returned an unrecognized all-day event timezone; its date cannot be converted safely.");
  }
  return { local, sourceZone };
}

function graphInstant(local: string, sourceZone: string): number {
  const candidates = possibleInstants(local, sourceZone);
  if (candidates.length !== 1 || candidates[0] === undefined) {
    throw new AppError("GRAPH_TIMEZONE_AMBIGUOUS", "Graph returned an ambiguous all-day event time; its date cannot be converted safely.");
  }
  return candidates[0];
}

function allDayDate(value: unknown, targetZone: string): string {
  const { local, sourceZone } = graphDateTime(value);
  if (sourceZone === targetZone) return local.slice(0, 10);
  return wallTime(new Date(graphInstant(local, sourceZone)), targetZone).slice(0, 10);
}

function allDayInterval(value: object): { startsAt: number; endsAt: number } {
  if (!("start" in value) || !("end" in value)) {
    throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an all-day event without start and end dates.");
  }
  const from = graphDateTime(value.start);
  const to = graphDateTime(value.end);
  const startsAt = graphInstant(from.local, from.sourceZone);
  const endsAt = graphInstant(to.local, to.sourceZone);
  if (endsAt <= startsAt) {
    throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an all-day event with an invalid date range.");
  }
  return { startsAt, endsAt };
}

export function calendarInRange(value: unknown, start: string, end: string): boolean {
  if (!value || typeof value !== "object" || !("isAllDay" in value) || value.isAllDay !== true) return true;
  const { startsAt, endsAt } = allDayInterval(value);
  return startsAt < Date.parse(end) && endsAt > Date.parse(start);
}

export function calendarEvent(value: unknown, zone: string): unknown {
  if (!value || typeof value !== "object" || !("isAllDay" in value) || value.isAllDay !== true) return value;
  if (!("start" in value) || !("end" in value)) {
    throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an all-day event without start and end dates.");
  }
  allDayInterval(value);
  const start = allDayDate(value.start, zone);
  const end = allDayDate(value.end, zone);
  if (end <= start) {
    throw new AppError("GRAPH_ALLDAY_DATE_UNREPRESENTABLE", "The all-day event cannot be represented as exclusive dates in the configured timezone.");
  }
  return {
    ...value,
    start,
    end,
    allDayTimeZone: zone,
    allDayEndIsExclusive: true,
  };
}

export function calendarPage(value: unknown, zone: string, start?: string, end?: string): unknown {
  if (!value || typeof value !== "object" || !("items" in value) || !Array.isArray(value.items)) {
    throw new AppError("INVALID_GRAPH_RESPONSE", "Expected a paginated calendar collection.");
  }
  const items = start !== undefined && end !== undefined
    ? value.items.filter((item) => calendarInRange(item, start, end)) : value.items;
  return { ...value, items: items.map((item) => calendarEvent(item, zone)) };
}
