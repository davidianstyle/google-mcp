import { McpServer } from "@modelcontextprotocol/server";
import { google } from "googleapis";
import { z } from "zod";
import { ServiceContext } from "../../types.js";
import { textResult } from "../../utils/formatting.js";
import { mapGoogleError } from "../../utils/errors.js";
import { proposeTimes, parseHhMm, tzOffsetMs, type Interval } from "../../utils/propose-times.js";

import { calendar_v3 } from "googleapis";
import { isPreconditionFailedError } from "../../utils/errors.js";

// Mirrors Google Calendar v3 Event attendee resource. Shared by create and
// update so an attendee list read via calendar_get_event can be written back.
const attendeeSchema = z.object({
  email: z.string().describe("Attendee email address (required when adding an attendee)"),
  displayName: z.string().optional().describe("Attendee display name"),
  optional: z.boolean().optional().describe("Whether this is an optional attendee"),
  responseStatus: z
    .string()
    .nullish()
    .describe(
      "Accepted for round-tripping, never taken from input; owned by the attendee. On update, an existing attendee's live value is preserved"
    ),
  comment: z
    .string()
    .nullish()
    .describe(
      "Accepted for round-tripping, never taken from input; owned by the attendee. On update, an existing attendee's live value is preserved"
    ),
  additionalGuests: z
    .number()
    .int()
    .nullish()
    .describe(
      "Accepted for round-tripping, never taken from input; owned by the attendee. On update, an existing attendee's live value is preserved"
    ),
  resource: z
    .boolean()
    .optional()
    .describe(
      "Whether the attendee is a resource (e.g. a room). Can only be set when the attendee is first added"
    ),
  id: z
    .string()
    .nullish()
    .describe("Accepted for round-tripping, not sent; owned by the attendee or by Google"),
  self: z
    .boolean()
    .nullish()
    .describe("Accepted for round-tripping, not sent; owned by the attendee or by Google"),
  organizer: z
    .boolean()
    .nullish()
    .describe("Accepted for round-tripping, not sent; owned by the attendee or by Google"),
});

// Forward only organizer-controlled fields from the caller. Attendee-owned
// (responseStatus, comment, additionalGuests) and server-managed (id, self,
// organizer) fields are accepted by the schema for round-tripping but never
// taken from input, so a stale read cannot overwrite live state.
//
// Omitting responseStatus does NOT protect existing RSVPs: events.patch with
// an attendees list that lacks responseStatus resets every existing attendee to
// needsAction. On update, pass `live` (the event's current attendees) so each
// matching attendee (by case-insensitive email) carries over the live
// responseStatus, comment and additionalGuests.
export function toWritableAttendees(
  attendees: z.infer<typeof attendeeSchema>[] | undefined,
  live?: calendar_v3.Schema$EventAttendee[] | null
): calendar_v3.Schema$EventAttendee[] | undefined {
  const liveByEmail = new Map<string, calendar_v3.Schema$EventAttendee>();
  for (const a of live ?? []) if (a.email) liveByEmail.set(a.email.toLowerCase(), a);
  return attendees?.map(({ email, displayName, optional, resource }) => {
    const out: calendar_v3.Schema$EventAttendee = { email };
    if (displayName !== undefined) out.displayName = displayName;
    if (optional !== undefined) out.optional = optional;
    if (resource !== undefined) out.resource = resource;
    const existing = liveByEmail.get(email.toLowerCase());
    if (existing) {
      if (existing.responseStatus != null) out.responseStatus = existing.responseStatus;
      if (existing.comment != null) out.comment = existing.comment;
      if (existing.additionalGuests != null) out.additionalGuests = existing.additionalGuests;
    }
    return out;
  });
}

// Event types Google restricts to the calendar owner alone; never add attendees.
const SELF_ONLY_EVENT_TYPES = new Set(["outOfOffice", "workingLocation", "focusTime"]);

// Google does not list the creating account as a guest (whether it or a shared
// calendar is the organizer), so it gets no RSVP and other guests don't see it. Ensure the account
// is an accepted attendee (matched case-insensitively, never duplicated).
// An empty or absent list is returned unchanged.
export function withSelfAttendee(
  attendees: calendar_v3.Schema$EventAttendee[] | undefined,
  selfEmail: string
): calendar_v3.Schema$EventAttendee[] | undefined {
  if (!attendees?.length) return attendees;
  const self = selfEmail.toLowerCase();
  const i = attendees.findIndex((a) => a.email?.toLowerCase() === self);
  if (i >= 0) {
    return attendees.map((a, j) => (j === i ? { ...a, responseStatus: "accepted" } : a));
  }
  return [{ email: selfEmail, responseStatus: "accepted" }, ...attendees];
}

const includeSelfSchema = z
  .boolean()
  .optional()
  .default(true)
  .describe(
    "Add the authenticated account as an accepted attendee whenever the event has attendees (default true). Set false only when creating a meeting on someone else's behalf."
  );

const remindersSchema = z.object({
  useDefault: z.boolean(),
  overrides: z
    .array(z.object({ method: z.enum(["email", "popup"]).default("popup"), minutes: z.number() }))
    .optional(),
});

const outOfOfficePropertiesSchema = z.object({
  autoDeclineMode: z
    .enum([
      "declineNone",
      "declineAllConflictingInvitations",
      "declineOnlyNewConflictingInvitations",
    ])
    .optional(),
  declineMessage: z.string().optional(),
});

const workingLocationPropertiesSchema = z.object({
  type: z.enum(["homeOffice", "officeLocation", "customLocation"]),
  homeOffice: z
    .record(z.string(), z.unknown())
    .optional()
    .describe("Presence marker for working from home; pass {}"),
  officeLocation: z
    .object({
      buildingId: z.string().optional(),
      floorId: z.string().optional(),
      floorSectionId: z.string().optional(),
      deskId: z.string().optional(),
      label: z.string().optional(),
    })
    .optional(),
  customLocation: z.object({ label: z.string().optional() }).optional(),
});

const focusTimePropertiesSchema = z.object({
  autoDeclineMode: z
    .enum([
      "declineNone",
      "declineAllConflictingInvitations",
      "declineOnlyNewConflictingInvitations",
    ])
    .optional(),
  declineMessage: z.string().optional(),
  chatStatus: z.enum(["available", "doNotDisturb"]).optional(),
});

export function formatEvent(e: calendar_v3.Schema$Event): Record<string, unknown> {
  return {
    id: e.id,
    summary: e.summary,
    description: e.description,
    start: e.start,
    end: e.end,
    location: e.location,
    status: e.status,
    htmlLink: e.htmlLink,
    attendees: e.attendees,
    conferenceData: e.conferenceData,
    recurrence: e.recurrence,
    creator: e.creator,
    organizer: e.organizer,
  };
}

function summarizeAttendee(a: calendar_v3.Schema$EventAttendee): {
  email: string | undefined;
  responseStatus: string | undefined;
} {
  return { email: a.email ?? undefined, responseStatus: a.responseStatus ?? undefined };
}

/**
 * List-context event formatter: always trims attendees down to
 * email+responseStatus (full attendee objects carry displayName, organizer/
 * optional/resource flags, comment, etc. that a list view rarely needs), and
 * omits conferenceData unless includeDetails is true (it's a sizeable nested
 * object — entry points, phone numbers, notes — that's mostly only useful
 * when looking at one specific event).
 */
export function formatEventForList(
  e: calendar_v3.Schema$Event,
  includeDetails: boolean
): Record<string, unknown> {
  return {
    ...formatEvent(e),
    attendees: e.attendees?.map(summarizeAttendee),
    conferenceData: includeDetails ? e.conferenceData : undefined,
  };
}

// Matches a trailing "Z" or "+HH:MM"/"-HH:MM" UTC offset on an ISO 8601
// dateTime string, meaning the timestamp is already unambiguous and doesn't
// need a timeZone field to be interpreted correctly.
const HAS_OFFSET_PATTERN = /(?:[Zz]|[+-]\d{2}:\d{2})$/;
function hasExplicitOffset(dateTime: string): boolean {
  return HAS_OFFSET_PATTERN.test(dateTime);
}

const LOCAL_DATETIME = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?$/;

// Epoch seconds for a wall-clock time in an IANA zone, or undefined when it
// doesn't name exactly one instant: a malformed string, an unknown zone, a
// time skipped by a spring-forward gap, or a fall-back hour that occurs twice.
// Each candidate offset (the zone's offset a day either side, which spans any
// UTC offset up to ±14h) is kept only if it is the offset actually in force at
// the instant it produces.
function zonedLocalToEpoch(local: string, timeZone: string): number | undefined {
  const m = LOCAL_DATETIME.exec(local);
  if (!m) return undefined;
  const wall = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] ?? 0));
  const offset = (t: number) => tzOffsetMs(timeZone, new Date(t));
  const instants = new Set<number>();
  try {
    for (const probe of [wall - 24 * 3600e3, wall + 24 * 3600e3]) {
      const t = wall - offset(probe);
      if (offset(t) === wall - t) instants.add(t);
    }
  } catch {
    return undefined;
  }
  return instants.size === 1 ? Math.floor([...instants][0] / 1000) : undefined;
}

// A timed boundary as epoch seconds. An offset-qualified value is read as-is;
// a local one needs a zone. Any other form is undecidable.
function toEpoch(dateTime: string, timeZone: string | null | undefined): number | undefined {
  if (hasExplicitOffset(dateTime)) {
    const ms = Date.parse(dateTime);
    return Number.isNaN(ms) ? undefined : Math.floor(ms / 1000);
  }
  return timeZone ? zonedLocalToEpoch(dateTime, timeZone) : undefined;
}

// Whether a returned start/end matches what was sent. Timed values compare as
// instants, because the API renders dateTime in the calendar's offset rather
// than echoing the input. A local time is read only in the zone that was sent
// (given, or taken from the existing event): with neither, Google used the
// calendar's default, which isn't known here. undefined means undecidable.
function sameBoundary(
  sent: calendar_v3.Schema$EventDateTime,
  got: calendar_v3.Schema$EventDateTime | undefined
): boolean | undefined {
  if (sent.date) return got?.date === sent.date;
  if (!sent.dateTime) return undefined;
  if (!got?.dateTime) return false;
  const want = toEpoch(sent.dateTime, sent.timeZone);
  const have = toEpoch(got.dateTime, got.timeZone);
  return want === undefined || have === undefined ? undefined : want === have;
}

// Values an event holds when a field is unset. The API omits a field at its
// default, so sending the default and getting the field back absent is a match.
const SCALAR_DEFAULTS = {
  summary: "",
  location: "",
  colorId: "",
  visibility: "default",
  transparency: "opaque",
  guestsCanModify: false,
  guestsCanInviteOthers: true,
  guestsCanSeeOtherGuests: true,
} as const;
// Free text the API may trim or store with LF line endings.
const TEXT_FIELDS = new Set(["summary", "location"]);
const normalizeText = (v: unknown) =>
  typeof v === "string" ? v.replace(/\r\n/g, "\n").trim() : v;
// Fields the API reorders, normalizes or sanitizes, so a difference in the
// response isn't evidence the write was dropped.
const UNCHECKED_FIELDS = ["attendees", "reminders", "recurrence", "description"] as const;

// Fields every attendee sees from the organizer's copy of an event.
const SHARED_FIELDS = ["start", "end", "summary", "location", "description", "recurrence"];
const CHECKED_FIELDS = ["start", "end", ...Object.keys(SCALAR_DEFAULTS)];

export interface PatchCheck {
  applied: string[];
  unapplied: string[];
  unchecked: string[];
}

/**
 * Sorts the fields of a patch body by what the returned event shows.
 * events.patch can succeed without applying some fields (e.g. the time on a
 * guest's copy of an event someone else organizes), so the response is the
 * only evidence of what took effect. A field lands in `unapplied` only when
 * the comparison is certain; anything undecidable goes to `unchecked`.
 */
export function checkPatchApplied(
  sent: calendar_v3.Schema$Event,
  got: calendar_v3.Schema$Event
): PatchCheck {
  const result: PatchCheck = { applied: [], unapplied: [], unchecked: [] };
  for (const key of ["start", "end"] as const) {
    const s = sent[key];
    if (!s) continue;
    const same = sameBoundary(s, got[key]);
    (same === undefined ? result.unchecked : same ? result.applied : result.unapplied).push(key);
  }
  for (const [key, dflt] of Object.entries(SCALAR_DEFAULTS) as [
    keyof typeof SCALAR_DEFAULTS,
    unknown,
  ][]) {
    if (sent[key] === undefined) continue;
    const norm = TEXT_FIELDS.has(key) ? normalizeText : (v: unknown) => v;
    (norm(sent[key] ?? dflt) === norm(got[key] ?? dflt) ? result.applied : result.unapplied).push(
      key
    );
  }
  for (const key of UNCHECKED_FIELDS) if (sent[key] !== undefined) result.unchecked.push(key);
  return result;
}

// Caches each calendar's default timeZone for the lifetime of the process,
// so defaulting a timed event to "the calendar's own timezone" costs at
// most one calendars.get per calendarId rather than one per create call.
const calendarTimeZoneCache = new Map<string, string>();
async function getCalendarTimeZone(
  cal: calendar_v3.Calendar,
  calendarId: string
): Promise<string | undefined> {
  const cached = calendarTimeZoneCache.get(calendarId);
  if (cached) return cached;
  const res = await cal.calendars.get({ calendarId, fields: "timeZone" });
  const timeZone = res.data.timeZone || undefined;
  if (timeZone) calendarTimeZoneCache.set(calendarId, timeZone);
  return timeZone;
}

// Caches the authenticated user's own primary-calendar email for the
// lifetime of the process. calendar_respond_to_event only needs this as a
// fallback (an event where the user isn't flagged `self` on any attendee),
// and the answer can't change mid-process, so one calendarList.get call
// covers every subsequent respond call. Caches a failed/ungranted lookup too
// (as undefined) rather than re-attempting a doomed call every time.
let cachedPrimaryEmail: string | undefined;
let primaryEmailFetched = false;
async function getPrimaryEmail(cal: calendar_v3.Calendar): Promise<string | undefined> {
  if (primaryEmailFetched) return cachedPrimaryEmail;
  try {
    const primary = await cal.calendarList.get({ calendarId: "primary" });
    cachedPrimaryEmail = primary.data.id?.toLowerCase() || undefined;
  } catch {
    // calendarList scope not granted; cache the miss so we don't retry every call.
    cachedPrimaryEmail = undefined;
  }
  primaryEmailFetched = true;
  return cachedPrimaryEmail;
}

// A patch that sets attendees replaces the whole list, so a tool that writes
// attendees sends every entry as of its last read; an RSVP made after that
// read would be overwritten with its stale value. patchIfUnchanged makes such
// a write conditional on that read's etag (If-Match). If the event changed in
// between, Google refuses it with 412: refresh() re-reads the event, rebuilds
// the request body in place and returns the new etag, and the patch is sent
// again, up to PATCH_MAX_ATTEMPTS writes in total. Without a guard it is a
// plain patch.
const PATCH_MAX_ATTEMPTS = 3;

interface PatchGuard {
  /** What the caller was doing, for error messages: "respond", "update attendees". */
  action: string;
  etag: string | null | undefined;
  refresh: () => Promise<string | null | undefined>;
}

async function patchIfUnchanged(
  cal: calendar_v3.Calendar,
  guard: PatchGuard | undefined,
  params: calendar_v3.Params$Resource$Events$Patch
): Promise<{ data: calendar_v3.Schema$Event }> {
  if (!guard) return cal.events.patch(params);
  let etag = guard.etag;
  for (let attempt = 1; ; attempt++) {
    if (!etag) {
      throw new Error(
        `Cannot ${guard.action}: event ${params.eventId} came back without an etag, so the attendee list cannot be written without risking other attendees' responses`
      );
    }
    try {
      return await cal.events.patch(params, { headers: { "If-Match": etag } });
    } catch (err) {
      if (!isPreconditionFailedError(err)) throw err;
      if (attempt >= PATCH_MAX_ATTEMPTS) {
        throw new Error(
          `Cannot ${guard.action}: event ${params.eventId} changed during each of ${PATCH_MAX_ATTEMPTS} attempts; nothing was written. Try again.`,
          { cause: err }
        );
      }
      etag = await guard.refresh();
    }
  }
}

const ALL_DAY_END_NOTE =
  "For all-day events, use a 'YYYY-MM-DD' date (no time). The end date is exclusive — a single-day event on 2026-06-22 has start '2026-06-22' and end '2026-06-23'.";

export function registerCalendarTools(server: McpServer, ctx: ServiceContext): void {
  const api = google.calendar({ version: "v3", auth: ctx.auth });

  // The authenticated account's address, read from its primary calendar entry
  // (whose id is the account email). Cached per server instance; a failed
  // lookup is not cached, and it fails the create rather than silently
  // creating the event without the account.
  let ownEmail: Promise<string> | undefined;
  const requireOwnEmail = (): Promise<string> => {
    ownEmail ??= api.calendarList
      .get({ calendarId: "primary", fields: "id" })
      .then((res) => {
        const id = res.data.id;
        if (!id || !id.includes("@")) throw new Error(`primary calendar id is ${JSON.stringify(id)}`);
        return id;
      })
      .catch((err: unknown) => {
        ownEmail = undefined;
        throw new Error(
          `Cannot add you as an attendee: failed to look up the authenticated account's email (${mapGoogleError(err)}). No event was created. Pass includeSelf: false to create it without you.`
        );
      });
    return ownEmail;
  };

  server.registerTool(
    "calendar_list_events",
    {
      description: "List events from a calendar within a time range",
      inputSchema: z.object({
        calendarId: z.string().describe("Calendar ID (use 'primary' for main calendar)"),
        timeMin: z.string().optional().describe("Start of time range (ISO 8601)"),
        timeMax: z.string().optional().describe("End of time range (ISO 8601)"),
        timeZone: z.string().optional().describe("IANA timezone (e.g., 'America/New_York')"),
        maxResults: z.number().optional().describe("Maximum events to return"),
        pageToken: z
          .string()
          .optional()
          .describe("Token from a previous call's nextPageToken to fetch the next page"),
        includeDetails: z
          .boolean()
          .optional()
          .default(false)
          .describe(
            "Include full conferenceData per event. Default false always trims attendees to email+responseStatus and omits conferenceData to keep list responses small."
          ),
        eventTypes: z
          .array(
            z.enum([
              "default",
              "outOfOffice",
              "workingLocation",
              "focusTime",
              "birthday",
              "fromGmail",
            ])
          )
          .optional()
          .describe(
            "Filter to only these event types (e.g. ['outOfOffice'] to list out-of-office blocks)."
          ),
      }),
    },
    async ({
      calendarId,
      timeMin,
      timeMax,
      timeZone,
      maxResults,
      pageToken,
      includeDetails,
      eventTypes,
    }) => {
      const res = await api.events.list({
        calendarId,
        timeMin,
        timeMax,
        timeZone,
        maxResults: maxResults || 50,
        pageToken,
        eventTypes,
        singleEvents: true,
        orderBy: "startTime",
      });
      return textResult({
        events: res.data.items?.map((e) => formatEventForList(e, includeDetails)) || [],
        nextPageToken: res.data.nextPageToken,
      });
    }
  );

  server.registerTool(
    "calendar_create_event",
    {
      description: "Create a new calendar event",
      inputSchema: z.object({
        calendarId: z.string().describe("Calendar ID (use 'primary' for main calendar)"),
        summary: z.string().describe("Event title"),
        start: z
          .string()
          .describe(`Start time (ISO 8601 datetime or date for all-day). ${ALL_DAY_END_NOTE}`),
        end: z
          .string()
          .describe(`End time (ISO 8601 datetime or date for all-day). ${ALL_DAY_END_NOTE}`),
        description: z.string().optional(),
        location: z.string().optional(),
        attendees: z.array(attendeeSchema).optional(),
        timeZone: z
          .string()
          .optional()
          .describe(
            "IANA timezone for a timed event. If omitted and start/end don't carry a UTC offset, defaults to the calendar's own timezone."
          ),
        recurrence: z.array(z.string()).optional().describe("RFC5545 recurrence rules"),
        conferenceData: z
          .object({
            createRequest: z.object({
              requestId: z.string(),
              conferenceSolutionKey: z.object({
                type: z.enum(["hangoutsMeet", "eventHangout", "eventNamedHangout", "addOn"]),
              }),
            }),
          })
          .optional(),
        reminders: remindersSchema.optional(),
        sendUpdates: z.enum(["all", "externalOnly", "none"]).optional(),
        visibility: z.enum(["default", "public", "private", "confidential"]).optional(),
        transparency: z.enum(["opaque", "transparent"]).optional(),
        colorId: z.string().optional(),
        guestsCanModify: z.boolean().optional(),
        guestsCanInviteOthers: z.boolean().optional(),
        guestsCanSeeOtherGuests: z.boolean().optional(),
        eventType: z
          .enum(["default", "outOfOffice", "workingLocation", "focusTime"])
          .optional()
          .describe(
            "Special event type. outOfOffice/workingLocation/focusTime require the matching *Properties object and are single-attendee (self) events."
          ),
        outOfOfficeProperties: outOfOfficePropertiesSchema
          .optional()
          .describe(
            "Only with eventType=outOfOffice. autoDeclineMode controls whether conflicting invites are auto-declined."
          ),
        workingLocationProperties: workingLocationPropertiesSchema
          .optional()
          .describe("Only with eventType=workingLocation. Set type plus the matching sub-object."),
        focusTimeProperties: focusTimePropertiesSchema
          .optional()
          .describe("Only with eventType=focusTime."),
        includeSelf: includeSelfSchema,
      }),
    },
    async (opts) => {
      const cal = api;
      let attendees = toWritableAttendees(opts.attendees);
      if (
        opts.includeSelf &&
        attendees?.length &&
        !SELF_ONLY_EVENT_TYPES.has(opts.eventType ?? "default")
      ) {
        attendees = withSelfAttendee(attendees, await requireOwnEmail());
      }
      const isAllDay = !opts.start.includes("T");
      let timeZone = opts.timeZone;
      if (
        !isAllDay &&
        !timeZone &&
        !hasExplicitOffset(opts.start) &&
        !hasExplicitOffset(opts.end)
      ) {
        timeZone = await getCalendarTimeZone(cal, opts.calendarId);
      }
      const startField = isAllDay ? { date: opts.start } : { dateTime: opts.start, timeZone };
      const endField = isAllDay ? { date: opts.end } : { dateTime: opts.end, timeZone };

      const res = await cal.events.insert({
        calendarId: opts.calendarId,
        conferenceDataVersion: opts.conferenceData ? 1 : undefined,
        sendUpdates: opts.sendUpdates,
        requestBody: {
          summary: opts.summary,
          description: opts.description,
          location: opts.location,
          start: startField,
          end: endField,
          attendees,
          recurrence: opts.recurrence,
          conferenceData: opts.conferenceData as unknown as undefined,
          reminders: opts.reminders,
          visibility: opts.visibility,
          transparency: opts.transparency,
          colorId: opts.colorId,
          guestsCanModify: opts.guestsCanModify,
          guestsCanInviteOthers: opts.guestsCanInviteOthers,
          guestsCanSeeOtherGuests: opts.guestsCanSeeOtherGuests,
          eventType: opts.eventType,
          outOfOfficeProperties: opts.outOfOfficeProperties,
          workingLocationProperties: opts.workingLocationProperties as
            calendar_v3.Schema$EventWorkingLocationProperties | undefined,
          focusTimeProperties: opts.focusTimeProperties,
        },
      });
      return textResult(formatEvent(res.data));
    }
  );

  server.registerTool(
    "calendar_create_events",
    {
      description: "Create multiple calendar events at once",
      inputSchema: z.object({
        calendarId: z.string(),
        events: z.array(
          z.object({
            summary: z.string(),
            start: z.string(),
            end: z.string(),
            description: z.string().optional(),
            location: z.string().optional(),
            attendees: z.array(z.object({ email: z.string() })).optional(),
            timeZone: z.string().optional(),
          })
        ),
        includeSelf: includeSelfSchema,
      }),
    },
    async ({ calendarId, events, includeSelf }) => {
      const cal = api;
      // Resolved before any insert so a failed lookup creates nothing.
      const selfEmail =
        includeSelf && events.some((e) => e.attendees?.length) ? await requireOwnEmail() : undefined;
      const settled = await Promise.allSettled(
        events.map(async (evt) => {
          const isAllDay = !evt.start.includes("T");
          const res = await cal.events.insert({
            calendarId,
            requestBody: {
              summary: evt.summary,
              description: evt.description,
              location: evt.location,
              start: isAllDay
                ? { date: evt.start }
                : { dateTime: evt.start, timeZone: evt.timeZone },
              end: isAllDay ? { date: evt.end } : { dateTime: evt.end, timeZone: evt.timeZone },
              attendees: selfEmail ? withSelfAttendee(evt.attendees, selfEmail) : evt.attendees,
            },
          });
          return { id: res.data.id, summary: res.data.summary, htmlLink: res.data.htmlLink };
        })
      );

      const created: Array<{
        id?: string | null;
        summary?: string | null;
        htmlLink?: string | null;
      }> = [];
      const failed: Array<{ summary: string; error: string }> = [];
      settled.forEach((result, i) => {
        if (result.status === "fulfilled") {
          created.push(result.value);
        } else {
          failed.push({ summary: events[i].summary, error: mapGoogleError(result.reason) });
        }
      });

      return textResult(failed.length ? { created, failed } : created);
    }
  );

  server.registerTool(
    "calendar_get_event",
    {
      description: "Get details of a specific event",
      inputSchema: z.object({
        calendarId: z.string(),
        eventId: z.string(),
      }),
    },
    async ({ calendarId, eventId }) => {
      const res = await api.events.get({ calendarId, eventId });
      return textResult(formatEvent(res.data));
    }
  );

  server.registerTool(
    "calendar_update_event",
    {
      description: `Update an existing calendar event. When attendees is provided, existing attendees' RSVPs (responseStatus, comment, additionalGuests) are preserved from the live event; only new attendees start with no response. The returned event is checked against the request: if a checked field (${CHECKED_FIELDS.join(", ")}) did not take effect, as happens with the time on a guest's copy of an event someone else organizes, the call returns an error listing which fields did not apply, which were checked and applied (those did apply and are saved), and which were not checked (${UNCHECKED_FIELDS.join(", ")}). Do not blindly retry the whole call after that error: the applied fields are already saved, and resending can re-notify attendees. When this calendar's copy is not the organizer's copy and a shared field (${SHARED_FIELDS.join(", ")}) was sent, the success response carries a note: any change to those fields applies to this calendar's copy only, and the organizer and other guests keep their own values.`,
      inputSchema: z.object({
        calendarId: z.string(),
        eventId: z.string(),
        summary: z.string().optional(),
        start: z
          .string()
          .optional()
          .describe(`New start time (ISO 8601 datetime or date for all-day). ${ALL_DAY_END_NOTE}`),
        end: z
          .string()
          .optional()
          .describe(`New end time (ISO 8601 datetime or date for all-day). ${ALL_DAY_END_NOTE}`),
        description: z.string().optional(),
        location: z.string().optional(),
        attendees: z
          .array(attendeeSchema)
          .optional()
          .describe(
            "Replaces the attendee list. To add or remove attendees, pass the list from calendar_get_event with your additions/removals. Existing attendees' RSVPs are preserved from the live event; responseStatus/comment/additionalGuests in input are ignored."
          ),
        timeZone: z
          .string()
          .optional()
          .describe(
            "IANA timezone to apply to a new start/end. If omitted, the event's existing timezone is preserved."
          ),
        sendUpdates: z.enum(["all", "externalOnly", "none"]).optional(),
        colorId: z.string().optional(),
        recurrence: z
          .array(z.string())
          .optional()
          .describe(
            "RFC5545 recurrence rules (RRULE/RDATE/EXDATE). Replaces the event's existing recurrence."
          ),
        reminders: remindersSchema.optional(),
        visibility: z.enum(["default", "public", "private", "confidential"]).optional(),
        transparency: z
          .enum(["opaque", "transparent"])
          .optional()
          .describe("opaque = busy, transparent = free"),
        guestsCanModify: z.boolean().optional(),
        guestsCanInviteOthers: z.boolean().optional(),
        guestsCanSeeOtherGuests: z.boolean().optional(),
      }),
    },
    async (opts) => {
      const cal = api;
      const requestBody: calendar_v3.Schema$Event = {};

      if (opts.summary !== undefined) requestBody.summary = opts.summary;
      if (opts.description !== undefined) requestBody.description = opts.description;
      if (opts.location !== undefined) requestBody.location = opts.location;
      if (opts.colorId !== undefined) requestBody.colorId = opts.colorId;
      if (opts.recurrence !== undefined) requestBody.recurrence = opts.recurrence;
      if (opts.reminders !== undefined) requestBody.reminders = opts.reminders;
      if (opts.visibility !== undefined) requestBody.visibility = opts.visibility;
      if (opts.transparency !== undefined) requestBody.transparency = opts.transparency;
      if (opts.guestsCanModify !== undefined) requestBody.guestsCanModify = opts.guestsCanModify;
      if (opts.guestsCanInviteOthers !== undefined)
        requestBody.guestsCanInviteOthers = opts.guestsCanInviteOthers;
      if (opts.guestsCanSeeOtherGuests !== undefined)
        requestBody.guestsCanSeeOtherGuests = opts.guestsCanSeeOtherGuests;

      // At most one events.get per update, shared by the attendee RSVP carry-over
      // and the existing-timezone lookup. Timezone is only needed when a timed
      // start/end is being changed, no explicit timeZone was given, and the
      // datetime string itself doesn't already carry a UTC offset.
      const needsExistingTimeZone =
        !opts.timeZone &&
        ((opts.start !== undefined && opts.start.includes("T") && !hasExplicitOffset(opts.start)) ||
          (opts.end !== undefined && opts.end.includes("T") && !hasExplicitOffset(opts.end)));
      const needsLiveAttendees = opts.attendees !== undefined;
      let existing: calendar_v3.Schema$Event | undefined;
      // Runs again before each retry of an attendee write (see
      // patchIfUnchanged), so the carried-over RSVPs come from a fresh read.
      const readLive = async () => {
        if (!needsExistingTimeZone && !needsLiveAttendees) return undefined;
        const fields = [
          needsLiveAttendees ? "etag,attendees(email,responseStatus,comment,additionalGuests)" : null,
          needsExistingTimeZone ? "start(timeZone),end(timeZone)" : null,
        ]
          .filter(Boolean)
          .join(",");
        existing = (
          await cal.events.get({ calendarId: opts.calendarId, eventId: opts.eventId, fields })
        ).data;
        if (opts.attendees !== undefined)
          requestBody.attendees = toWritableAttendees(opts.attendees, existing.attendees);
        return existing.etag;
      };
      const firstEtag = await readLive();
      const attendeeGuard: PatchGuard | undefined = needsLiveAttendees
        ? { action: "update attendees", etag: firstEtag, refresh: readLive }
        : undefined;
      const existingTimeZone = needsExistingTimeZone
        ? existing?.start?.timeZone || existing?.end?.timeZone || undefined
        : undefined;

      if (opts.start !== undefined || opts.end !== undefined) {
        if (opts.start !== undefined) {
          const isAllDay = !opts.start.includes("T");
          requestBody.start = isAllDay
            ? { date: opts.start }
            : { dateTime: opts.start, timeZone: opts.timeZone || existingTimeZone };
        }
        if (opts.end !== undefined) {
          const isAllDay = !opts.end.includes("T");
          requestBody.end = isAllDay
            ? { date: opts.end }
            : { dateTime: opts.end, timeZone: opts.timeZone || existingTimeZone };
        }
      }

      const res = await patchIfUnchanged(cal, attendeeGuard, {
        calendarId: opts.calendarId,
        eventId: opts.eventId,
        sendUpdates: opts.sendUpdates,
        requestBody,
      });
      const check = checkPatchApplied(requestBody, res.data);
      if (check.unapplied.length) {
        const list = (fields: string[]) => (fields.length ? fields.join(", ") : "none");
        const hint =
          res.data.organizer && !res.data.organizer.self
            ? " This calendar's copy of the event is not the organizer's copy; Google can accept an update to a guest's copy of an event without applying changes to shared fields such as its time."
            : "";
        return {
          content: [
            {
              type: "text" as const,
              text: `Update incomplete: the API accepted the request, but did not apply: ${list(check.unapplied)}. checked and applied: ${list(check.applied)}. not checked: ${list(check.unchecked)}.${hint} Do not retry the whole call; the applied fields are already saved. Event as stored now: ${JSON.stringify(formatEvent(res.data))}`,
            },
          ],
          isError: true,
        };
      }
      // A guest's update to shared fields lands on the guest's own copy of the
      // event, so the response matches the request while the organizer's copy,
      // which everyone else sees, is unchanged.
      const sharedChanged = [...check.applied, ...check.unchecked].filter((f) =>
        SHARED_FIELDS.includes(f)
      );
      if (res.data.organizer && !res.data.organizer.self && sharedChanged.length) {
        return textResult({
          ...formatEvent(res.data),
          note: `This calendar's copy of the event is not the organizer's copy: any change to ${sharedChanged.join(", ")} applies to this calendar's copy only; the organizer and other guests keep their own values.`,
        });
      }
      return textResult(formatEvent(res.data));
    }
  );

  server.registerTool(
    "calendar_delete_event",
    {
      description: "Delete a calendar event",
      inputSchema: z.object({
        calendarId: z.string(),
        eventId: z.string(),
        sendUpdates: z.enum(["all", "externalOnly", "none"]).optional(),
      }),
    },
    async ({ calendarId, eventId, sendUpdates }) => {
      await api.events.delete({ calendarId, eventId, sendUpdates });
      return textResult({ success: true, eventId });
    }
  );

  server.registerTool(
    "calendar_search_events",
    {
      description: "Search for events by text query",
      inputSchema: z.object({
        calendarId: z.string(),
        query: z.string().describe("Free text search terms"),
        timeMin: z.string().optional(),
        timeMax: z.string().optional(),
        pageToken: z
          .string()
          .optional()
          .describe("Token from a previous call's nextPageToken to fetch the next page"),
      }),
    },
    async ({ calendarId, query, timeMin, timeMax, pageToken }) => {
      const res = await api.events.list({
        calendarId,
        q: query,
        timeMin,
        timeMax,
        singleEvents: true,
        orderBy: "startTime",
        maxResults: 25,
        pageToken,
      });
      return textResult({
        events: res.data.items?.map(formatEvent) || [],
        nextPageToken: res.data.nextPageToken,
      });
    }
  );

  server.registerTool(
    "calendar_respond_to_event",
    {
      description: "Respond to a calendar event invitation",
      inputSchema: z.object({
        calendarId: z.string(),
        eventId: z.string(),
        responseStatus: z.enum(["accepted", "declined", "tentative"]),
        sendUpdates: z.enum(["all", "externalOnly", "none"]).optional(),
      }),
    },
    async ({ calendarId, eventId, responseStatus, sendUpdates }) => {
      const cal = api;
      // The write carries the whole attendee list (see patchIfUnchanged).
      // attendeesOmitted with only the caller's entry is not used because Google
      // rejects it when the organizer is a calendar the caller owns, which is
      // the case the primary-email fallback below exists for.
      const requestBody: calendar_v3.Schema$Event = {};
      const readAndApply = async () => {
        const existing = await cal.events.get({ calendarId, eventId });
        const attendees = existing.data.attendees || [];
        let me = attendees.find((a) => a.self);
        if (!me) {
          const myEmail = await getPrimaryEmail(cal);
          if (myEmail) {
            me = attendees.find((a) => a.email?.toLowerCase() === myEmail);
          }
        }
        if (!me) {
          throw new Error(
            `Cannot respond: authenticated user is not an attendee of event ${eventId}`
          );
        }
        me.responseStatus = responseStatus;
        requestBody.attendees = attendees;
        return existing.data.etag;
      };

      const res = await patchIfUnchanged(
        cal,
        { action: "respond", etag: await readAndApply(), refresh: readAndApply },
        { calendarId, eventId, sendUpdates, requestBody }
      );
      return textResult({ eventId: res.data.id, responseStatus });
    }
  );

  server.registerTool(
    "calendar_get_freebusy",
    {
      description: "Check free/busy status for calendars",
      inputSchema: z.object({
        timeMin: z.string().describe("Start of range (ISO 8601)"),
        timeMax: z.string().describe("End of range (ISO 8601)"),
        calendarIds: z.array(z.string()).describe("Calendar IDs to check"),
        timeZone: z.string().optional(),
      }),
    },
    async ({ timeMin, timeMax, calendarIds, timeZone }) => {
      const res = await api.freebusy.query({
        requestBody: {
          timeMin,
          timeMax,
          timeZone,
          items: calendarIds.map((id) => ({ id })),
        },
      });
      return textResult(res.data.calendars);
    }
  );

  server.registerTool(
    "calendar_list_calendars",
    { description: "List all calendars", inputSchema: z.object({}) },
    async () => {
      const res = await api.calendarList.list();
      return textResult(
        res.data.items?.map((c) => ({
          id: c.id,
          summary: c.summary,
          primary: c.primary,
          accessRole: c.accessRole,
          timeZone: c.timeZone,
        })) || []
      );
    }
  );

  server.registerTool(
    "calendar_list_colors",
    { description: "List available event and calendar colors", inputSchema: z.object({}) },
    async () => {
      const res = await api.colors.get();
      return textResult({ event: res.data.event, calendar: res.data.calendar });
    }
  );

  server.registerTool(
    "calendar_get_current_time",
    {
      description: "Get the current time in a specified timezone",
      inputSchema: z.object({
        timeZone: z.string().optional().describe("IANA timezone (defaults to UTC)"),
      }),
    },
    async ({ timeZone }) => {
      const now = new Date();
      const formatted = now.toLocaleString("en-US", {
        timeZone: timeZone || "UTC",
        dateStyle: "full",
        timeStyle: "long",
      });
      return textResult({ iso: now.toISOString(), formatted, timeZone: timeZone || "UTC" });
    }
  );

  server.registerTool(
    "calendar_add_meet_link",
    {
      description:
        "Add a Google Meet video link to an existing event. Use this to attach conferencing to an event that was created without it (rather than recreating the event).",
      inputSchema: z.object({
        calendarId: z.string().describe("Calendar ID (use 'primary' for main calendar)"),
        eventId: z.string(),
        sendUpdates: z.enum(["all", "externalOnly", "none"]).optional(),
      }),
    },
    async ({ calendarId, eventId, sendUpdates }) => {
      const res = await api.events.patch({
        calendarId,
        eventId,
        conferenceDataVersion: 1,
        sendUpdates,
        requestBody: {
          conferenceData: {
            createRequest: {
              requestId: `meet-${Date.now()}`,
              conferenceSolutionKey: { type: "hangoutsMeet" },
            },
          },
        },
      });
      const meetLink = res.data.conferenceData?.entryPoints?.find(
        (ep) => ep.entryPointType === "video"
      )?.uri;
      return textResult({
        eventId: res.data.id,
        meetLink,
        conferenceData: res.data.conferenceData,
        htmlLink: res.data.htmlLink,
      });
    }
  );

  server.registerTool(
    "calendar_list_event_instances",
    {
      description:
        "List the individual occurrences (instances) of a recurring event. Each instance has its own eventId — to edit just one occurrence, call calendar_update_event with that instance's id; to edit the whole series, use the parent (recurring) event's id; to edit this-and-following, split the series by editing the recurrence rules.",
      inputSchema: z.object({
        calendarId: z.string(),
        eventId: z.string().describe("Id of the recurring (parent) event"),
        timeMin: z.string().optional().describe("Only instances ending after this time (ISO 8601)"),
        timeMax: z
          .string()
          .optional()
          .describe("Only instances starting before this time (ISO 8601)"),
        timeZone: z.string().optional(),
        maxResults: z.number().optional(),
        pageToken: z
          .string()
          .optional()
          .describe("Token from a previous call's nextPageToken to fetch the next page"),
      }),
    },
    async ({ calendarId, eventId, timeMin, timeMax, timeZone, maxResults, pageToken }) => {
      const res = await api.events.instances({
        calendarId,
        eventId,
        timeMin,
        timeMax,
        timeZone,
        maxResults: maxResults || 50,
        pageToken,
      });
      return textResult({
        instances:
          res.data.items?.map((e) => ({
            id: e.id,
            start: e.start,
            end: e.end,
            status: e.status,
            summary: e.summary,
            originalStartTime: e.originalStartTime,
          })) || [],
        nextPageToken: res.data.nextPageToken,
      });
    }
  );

  server.registerTool(
    "calendar_propose_times",
    {
      description:
        "Propose meeting times that work for a set of attendees: reads everyone's free/busy across a window and returns the top-ranked open slots (prefers mid-morning/mid-afternoon, avoids the lunch hour, favors earlier days). Use this to find a slot before creating an event.",
      inputSchema: z.object({
        attendeeEmails: z
          .array(z.string())
          .describe("Email addresses (calendar ids) whose free/busy to intersect"),
        durationMinutes: z.number().describe("Desired meeting length in minutes"),
        windowStart: z.string().describe("Earliest time to consider (ISO 8601)"),
        windowEnd: z.string().describe("Latest time to consider (ISO 8601)"),
        workingHours: z
          .object({
            start: z.string().describe("Local start time HH:MM (default 09:00)"),
            end: z.string().describe("Local end time HH:MM (default 17:30)"),
          })
          .optional()
          .describe("Working-hours window, interpreted in timeZone. Defaults to 09:00-17:30."),
        timeZone: z
          .string()
          .optional()
          .describe(
            "IANA timezone the working hours are in. Defaults to the primary calendar's timezone."
          ),
        maxResults: z.number().optional().default(5).describe("How many ranked slots to return"),
      }),
    },
    async (opts) => {
      const windowStartMs = Date.parse(opts.windowStart);
      const windowEndMs = Date.parse(opts.windowEnd);
      if (Number.isNaN(windowStartMs) || Number.isNaN(windowEndMs)) {
        throw new Error("windowStart and windowEnd must be valid ISO 8601 timestamps.");
      }
      const timeZone = opts.timeZone || (await getCalendarTimeZone(api, "primary")) || "UTC";

      const fb = await api.freebusy.query({
        requestBody: {
          timeMin: opts.windowStart,
          timeMax: opts.windowEnd,
          timeZone,
          items: opts.attendeeEmails.map((id) => ({ id })),
        },
      });

      const calendars = fb.data.calendars || {};
      const busy: Interval[] = [];
      const errors: Array<{ calendar: string; errors: unknown }> = [];
      for (const [id, cal] of Object.entries(calendars)) {
        if (cal.errors?.length) errors.push({ calendar: id, errors: cal.errors });
        for (const b of cal.busy || []) {
          const start = b.start ? Date.parse(b.start) : NaN;
          const end = b.end ? Date.parse(b.end) : NaN;
          if (!Number.isNaN(start) && !Number.isNaN(end)) busy.push({ start, end });
        }
      }

      const workingStartMinutes = opts.workingHours
        ? parseHhMm(opts.workingHours.start)
        : undefined;
      const workingEndMinutes = opts.workingHours ? parseHhMm(opts.workingHours.end) : undefined;

      const slots = proposeTimes({
        windowStart: windowStartMs,
        windowEnd: windowEndMs,
        durationMinutes: opts.durationMinutes,
        busy,
        timeZone,
        workingStartMinutes,
        workingEndMinutes,
        maxResults: opts.maxResults,
      });

      return textResult({
        timeZone,
        proposals: slots.map((s) => ({ start: s.start, end: s.end })),
        ...(errors.length ? { freeBusyErrors: errors } : {}),
      });
    }
  );
}
