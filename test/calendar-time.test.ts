import assert from "node:assert/strict";
import { test } from "node:test";
import { calendarEvent, calendarInRange, graphEventTime } from "../src/calendar-time.js";
import { AppError } from "../src/errors.js";

test("all-day boundary checks use actual instants, not just projected dates", () => {
  const event = {
    isAllDay: true,
    start: { dateTime: "2026-11-05T05:00:00", timeZone: "UTC" },
    end: { dateTime: "2026-11-06T05:00:00", timeZone: "UTC" },
  };
  assert.equal(calendarInRange(event, "2026-11-06T08:00:00+08:00", "2026-11-06T09:00:00+08:00"), true);
  assert.equal(calendarInRange(event, "2026-11-06T13:00:00+08:00", "2026-11-07T00:00:00+08:00"), false);
  assert.deepEqual(calendarEvent(event, "Asia/Shanghai"), {
    isAllDay: true, start: "2026-11-05", end: "2026-11-06",
    allDayTimeZone: "Asia/Shanghai", allDayEndIsExclusive: true,
  });
});

test("Graph's China Standard Time alias and ordinary DST conversions preserve dates and instants", () => {
  const event = {
    isAllDay: true,
    start: { dateTime: "2026-11-05T00:00:00.0000000", timeZone: "China Standard Time" },
    end: { dateTime: "2026-11-06T00:00:00.0000000", timeZone: "China Standard Time" },
  };
  assert.deepEqual(calendarEvent(event, "Asia/Shanghai"), {
    isAllDay: true, start: "2026-11-05", end: "2026-11-06",
    allDayTimeZone: "Asia/Shanghai", allDayEndIsExclusive: true,
  });
  assert.deepEqual(graphEventTime("2026-03-08T06:30:00Z", "America/New_York"), {
    dateTime: "2026-03-08T01:30:00.000", timeZone: "America/New_York",
  });
  assert.deepEqual(graphEventTime("2026-03-08T07:30:00Z", "America/New_York"), {
    dateTime: "2026-03-08T03:30:00.000", timeZone: "America/New_York",
  });
});

test("malformed and unsupported Graph all-day times are never presented as safe dates", () => {
  for (const start of [
    { dateTime: "2026-02-30T00:00:00", timeZone: "UTC" },
    { dateTime: "not-a-date", timeZone: "UTC" },
    { dateTime: "2026-11-05T00:00:00", timeZone: "Unknown Windows Time" },
    { dateTime: "2026-11-05T00:00:00" },
  ]) {
    assert.throws(() => calendarEvent({
      isAllDay: true, start, end: { dateTime: "2026-11-06T00:00:00", timeZone: "UTC" },
    }, "Asia/Shanghai"), (error) => error instanceof AppError
      && ["INVALID_GRAPH_RESPONSE", "GRAPH_TIMEZONE_UNSUPPORTED"].includes(error.code));
  }
  assert.throws(() => calendarInRange({
    isAllDay: true,
    start: { dateTime: "2026-11-06T00:00:00", timeZone: "UTC" },
    end: { dateTime: "2026-11-05T00:00:00", timeZone: "UTC" },
  }, "2026-11-05T00:00:00Z", "2026-11-07T00:00:00Z"), (error) =>
    error instanceof AppError && error.code === "INVALID_GRAPH_RESPONSE");
});
