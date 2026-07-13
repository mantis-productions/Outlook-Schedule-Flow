import { ReplitConnectors } from "@replit/connectors-sdk";
import { logger } from "./logger";
import { decodeSubject, encodeSubject, type SlotStatus } from "./slotStatus";
import {
  getGraphAccessToken,
  getMicrosoftAuthMode,
  graphErrorMessage,
  MicrosoftAuthError,
} from "./microsoft-auth";

const connectors = new ReplitConnectors();

// Graph has no native field for "the HubSpot meeting engagement this
// booking is linked to", so we round-trip it as a singleValueExtendedProperty
// on the event itself — same spirit as the [KM:xx] subject tag for status.
const HUBSPOT_MEETING_PROPERTY_ID =
  "String {c4b40c58-0f0f-4c8e-9b1c-8f9d9e9f9a1c} Name HubspotMeetingId";
const EXTENDED_PROPERTY_EXPAND = `singleValueExtendedProperties($filter=id eq '${HUBSPOT_MEETING_PROPERTY_ID}')`;

export class GraphError extends Error {
  constructor(
    message: string,
    public readonly status: number,
    public readonly body: unknown,
    public readonly code?: "auth" | "permission" | "not_found" | "rate_limit" | "unknown",
  ) {
    super(message);
  }
}

function graphErrorCode(status: number, body: unknown): GraphError["code"] {
  const text = typeof body === "string" ? body : JSON.stringify(body);
  if (status === 401) return "auth";
  if (status === 403 || text.includes("ErrorAccessDenied")) return "permission";
  if (status === 404) return "not_found";
  if (status === 429) return "rate_limit";
  return "unknown";
}

async function graphRequest(path: string, init?: { method?: string; body?: unknown }) {
  const mode = getMicrosoftAuthMode();
  const token = mode === "replit-connector" || mode === "unconfigured" ? null : await getGraphAccessToken();

  let response: Response;
  if (token) {
    const url = `https://graph.microsoft.com${path.startsWith("/") ? path : `/${path}`}`;
    response = await fetch(url, {
      method: init?.method ?? "GET",
      headers: {
        Authorization: `Bearer ${token}`,
        ...(init?.body !== undefined ? { "Content-Type": "application/json" } : {}),
      },
      ...(init?.body !== undefined ? { body: JSON.stringify(init.body) } : {}),
    });
  } else if (mode === "replit-connector") {
    response = await connectors.proxy("outlook", path, {
      method: init?.method ?? "GET",
      ...(init?.body !== undefined
        ? {
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(init.body),
          }
        : {}),
    });
  } else {
    throw new MicrosoftAuthError(
      "Outlook is not connected. Configure Microsoft Entra credentials or enable the Replit Outlook connector.",
      "not_configured",
      503,
    );
  }

  if (!response.ok) {
    const text = await response.text().catch(() => "");
    let body: unknown = text;
    try {
      body = JSON.parse(text);
    } catch {
      // keep raw text
    }
    throw new GraphError(
      graphErrorMessage(response.status, body),
      response.status,
      body,
      graphErrorCode(response.status, body),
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

export interface ScheduleInformation {
  scheduleId: string;
  availabilityView?: string;
  scheduleItems?: {
    status: string;
    start: { dateTime: string; timeZone: string };
    end: { dateTime: string; timeZone: string };
  }[];
  error?: { message: string; responseCode: string };
}

export function extractHubspotMeetingId(event: CalendarEvent): string | null {
  const prop = event.singleValueExtendedProperties?.find((p) => p.id === HUBSPOT_MEETING_PROPERTY_ID);
  return prop?.value ?? null;
}

/**
 * Microsoft Graph getSchedule — returns merged free/busy for one or more
 * mailboxes in a single call. Useful for a quick availability refresh or
 * conflict check; the /schedule route still uses calendarView because it
 * needs full event subjects (KitchenMart status tags) and attendee lists.
 */
export async function getScheduleBatch(
  repEmails: string[],
  startIso: string,
  endIso: string,
  timeZone: string,
): Promise<Record<string, ScheduleInformation>> {
  if (repEmails.length === 0) return {};

  const body = {
    schedules: repEmails,
    startTime: { dateTime: startIso, timeZone },
    endTime: { dateTime: endIso, timeZone },
    availabilityViewInterval: 30,
  };

  const result = (await graphRequest("/v1.0/me/calendar/getSchedule", {
    method: "POST",
    body,
  })) as { value?: ScheduleInformation[] };

  const byEmail: Record<string, ScheduleInformation> = {};
  for (const item of result.value ?? []) {
    byEmail[item.scheduleId] = item;
    if (item.error) {
      logger.warn(
        { email: item.scheduleId, error: item.error },
        "Graph getSchedule returned a per-mailbox error — likely missing delegate/full-access permission",
      );
    }
  }
  return byEmail;
}

/**
 * Fetch each rep's calendar events for the given range in a single Graph
 * $batch HTTP request. calendarView gives us the full event (id, subject,
 * attendees) so statuses can be decoded and bookings can be edited/cancelled.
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
