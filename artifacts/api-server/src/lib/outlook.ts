import { ReplitConnectors } from "@replit/connectors-sdk";
import { logger } from "./logger";
import { decodeSubject, encodeSubject, type SlotStatus } from "./slotStatus";

const connectors = new ReplitConnectors();

// Graph has no native field for "the HubSpot meeting engagement this
// booking is linked to", so we round-trip it as a singleValueExtendedProperty
// on the event itself — same spirit as the [KM:xx] subject tag for status.
// This keeps the mapping colocated with the source-of-truth event instead of
// needing a separate database table, and it survives calendar reads/writes.
const HUBSPOT_MEETING_PROPERTY_ID =
  "String {c4b40c58-0f0f-4c8e-9b1c-8f9d9e9f9a1c} Name HubspotMeetingId";
const EXTENDED_PROPERTY_EXPAND = `singleValueExtendedProperties($filter=id eq '${HUBSPOT_MEETING_PROPERTY_ID}')`;

export class GraphError extends Error {
  constructor(
    message: string,
    public readonly status: number,
    public readonly body: unknown,
  ) {
    super(message);
  }
}

async function graphRequest(path: string, init?: { method?: string; body?: unknown }) {
  const response = await connectors.proxy("outlook", path, {
    method: init?.method ?? "GET",
    ...(init?.body !== undefined
      ? {
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(init.body),
        }
      : {}),
  });

  if (!response.ok) {
    const text = await response.text().catch(() => "");
    throw new GraphError(
      `Microsoft Graph ${init?.method ?? "GET"} ${path} failed with ${response.status}`,
      response.status,
      text,
    );
  }

  if (response.status === 204) return null;
  return response.json();
}

export interface CalendarEvent {
  id: string;
  subject: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  location?: { displayName?: string };
  bodyPreview?: string;
  isCancelled?: boolean;
  attendees?: { emailAddress: { address: string; name?: string } }[];
  singleValueExtendedProperties?: { id: string; value: string }[] | null;
}

export function extractHubspotMeetingId(event: CalendarEvent): string | null {
  const prop = event.singleValueExtendedProperties?.find((p) => p.id === HUBSPOT_MEETING_PROPERTY_ID);
  return prop?.value ?? null;
}

/**
 * Fetch each rep's calendar events for the given range in a single Graph
 * $batch HTTP request (one round trip covering all reps, same spirit as
 * getSchedule). We use calendarView instead of raw getSchedule because
 * getSchedule only exposes generic free/busy/tentative/oof status — it
 * cannot carry KitchenMart's 9-state taxonomy (initial appointment, day
 * off, showroom, at vendor, etc). calendarView gives us the full event
 * (id, subject, attendees) so statuses can be decoded and bookings can be
 * edited/cancelled later.
 */
export async function getCalendarViewBatch(
  repEmails: string[],
  startIso: string,
  endIso: string,
): Promise<Record<string, CalendarEvent[]>> {
  if (repEmails.length === 0) return {};
  if (repEmails.length > 20) {
    throw new Error("Graph $batch supports at most 20 sub-requests per call");
  }

  const select = "id,subject,start,end,location,bodyPreview,isCancelled,attendees";
  const requests = repEmails.map((email, i) => ({
    id: String(i),
    method: "GET",
    url: `/users/${encodeURIComponent(email)}/calendarView?startDateTime=${encodeURIComponent(
      startIso,
    )}&endDateTime=${encodeURIComponent(endIso)}&$select=${select}&$expand=${encodeURIComponent(
      EXTENDED_PROPERTY_EXPAND,
    )}&$top=200`,
  }));

  const result = (await graphRequest("/v1.0/$batch", {
    method: "POST",
    body: { requests },
  })) as { responses: { id: string; status: number; body: { value?: CalendarEvent[]; error?: unknown } }[] };

  const byEmail: Record<string, CalendarEvent[]> = {};
  for (const res of result.responses) {
    const email = repEmails[Number(res.id)];
    if (res.status >= 200 && res.status < 300) {
      byEmail[email] = (res.body.value ?? []).filter((e) => !e.isCancelled);
    } else {
      logger.warn(
        { email, status: res.status, body: res.body },
        "Graph calendarView sub-request failed — likely missing delegate/full-access permission on this mailbox",
      );
      byEmail[email] = [];
    }
  }
  return byEmail;
}

export interface CreateOrUpdateEventInput {
  repEmail: string;
  title: string;
  status: Exclude<SlotStatus, "open">;
  startIso: string;
  endIso: string;
  timeZone: string;
  location?: string;
  notes?: string;
  attendeeEmails?: string[];
  notify: boolean;
}

function toGraphEventBody(input: CreateOrUpdateEventInput) {
  return {
    subject: encodeSubject(input.status, input.title),
    body: { contentType: "text", content: input.notes ?? "" },
    start: { dateTime: input.startIso, timeZone: input.timeZone },
    end: { dateTime: input.endIso, timeZone: input.timeZone },
    location: input.location ? { displayName: input.location } : undefined,
    // Only attach attendees when the dispatcher chose "Send" — otherwise
    // this is a placeholder hold and Graph should not email anyone.
    attendees: input.notify
      ? (input.attendeeEmails ?? []).map((address) => ({
          emailAddress: { address },
          type: "required",
        }))
      : [],
  };
}

export async function createCalendarEvent(input: CreateOrUpdateEventInput): Promise<CalendarEvent> {
  return (await graphRequest(`/v1.0/users/${encodeURIComponent(input.repEmail)}/events`, {
    method: "POST",
    body: toGraphEventBody(input),
  })) as CalendarEvent;
}

export async function updateCalendarEvent(
  repEmail: string,
  graphEventId: string,
  input: CreateOrUpdateEventInput,
): Promise<CalendarEvent> {
  return (await graphRequest(
    `/v1.0/users/${encodeURIComponent(repEmail)}/events/${encodeURIComponent(graphEventId)}`,
    { method: "PATCH", body: toGraphEventBody(input) },
  )) as CalendarEvent;
}

export async function deleteCalendarEvent(repEmail: string, graphEventId: string): Promise<void> {
  await graphRequest(
    `/v1.0/users/${encodeURIComponent(repEmail)}/events/${encodeURIComponent(graphEventId)}`,
    { method: "DELETE" },
  );
}

// Stamps (or clears, when hubspotMeetingId is null) the linked HubSpot
// meeting id onto the Graph event so a later edit of the same booking can
// find and update the same HubSpot engagement instead of creating a
// duplicate. Sent as its own PATCH (rather than folded into the full event
// body) so callers can attach this after the HubSpot meeting is created,
// once its real id is known.
export async function setEventHubspotMeetingId(
  repEmail: string,
  graphEventId: string,
  hubspotMeetingId: string,
): Promise<void> {
  await graphRequest(`/v1.0/users/${encodeURIComponent(repEmail)}/events/${encodeURIComponent(graphEventId)}`, {
    method: "PATCH",
    body: {
      singleValueExtendedProperties: [{ id: HUBSPOT_MEETING_PROPERTY_ID, value: hubspotMeetingId }],
    },
  });
}

export async function getEventHubspotMeetingId(repEmail: string, graphEventId: string): Promise<string | null> {
  const ev = (await graphRequest(
    `/v1.0/users/${encodeURIComponent(repEmail)}/events/${encodeURIComponent(
      graphEventId,
    )}?$select=id&$expand=${encodeURIComponent(EXTENDED_PROPERTY_EXPAND)}`,
  )) as CalendarEvent;
  return extractHubspotMeetingId(ev);
}

export { decodeSubject };
