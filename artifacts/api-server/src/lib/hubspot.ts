import { ReplitConnectors } from "@replit/connectors-sdk";

const connectors = new ReplitConnectors();

export class HubspotError extends Error {
  constructor(
    message: string,
    public readonly status: number,
    public readonly body: unknown,
  ) {
    super(message);
  }
}

async function hubspotRequest(path: string, init?: { method?: string; body?: unknown }) {
  const response = await connectors.proxy("hubspot", path, {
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
    throw new HubspotError(
      `HubSpot ${init?.method ?? "GET"} ${path} failed with ${response.status}`,
      response.status,
      text,
    );
  }

  return response.json();
}

export interface HubspotContact {
  id: string;
  name: string;
  email: string | null;
  phone: string | null;
  zip: string | null;
}

interface ContactSearchResult {
  results: {
    id: string;
    properties: {
      firstname?: string;
      lastname?: string;
      email?: string;
      phone?: string;
      zip?: string;
    };
  }[];
}

export async function searchContacts(query: string): Promise<HubspotContact[]> {
  const result = (await hubspotRequest("/crm/v3/objects/contacts/search", {
    method: "POST",
    body: {
      query,
      properties: ["firstname", "lastname", "email", "phone", "zip"],
      limit: 10,
    },
  })) as ContactSearchResult;

  return result.results.map((r) => ({
    id: r.id,
    name: [r.properties.firstname, r.properties.lastname].filter(Boolean).join(" ") || "(no name)",
    email: r.properties.email ?? null,
    phone: r.properties.phone ?? null,
    zip: r.properties.zip ?? null,
  }));
}

export interface HubspotDeal {
  id: string;
  name: string;
  stage: string | null;
  amount: string | null;
}

interface AssociationsResult {
  results: { id: string }[];
}

interface DealBatchReadResult {
  results: {
    id: string;
    properties: { dealname?: string; dealstage?: string; amount?: string };
  }[];
}

// HubSpot's "appointments" object (0-421) is gated behind a scope that
// isn't grantable to public API apps — writes return 403 MISSING_SCOPES.
// "meetings" is the standard, fully-writable HubSpot engagement object for
// this: it shows on the contact/deal timeline with start/end time, title,
// and outcome, exactly like the appointments object would.
export type MeetingOutcome = "SCHEDULED" | "COMPLETED" | "RESCHEDULED" | "NO_SHOW" | "CANCELED";

export interface MeetingFields {
  title: string;
  startIso: string;
  endIso: string;
  location?: string;
  notes?: string;
  outcome: MeetingOutcome;
  contactId?: string;
  dealId?: string;
}

interface MeetingObjectResult {
  id: string;
}

function meetingProperties(fields: MeetingFields) {
  return {
    hs_meeting_title: fields.title,
    hs_timestamp: fields.startIso,
    hs_meeting_start_time: fields.startIso,
    hs_meeting_end_time: fields.endIso,
    hs_meeting_location: fields.location ?? "",
    hs_meeting_body: fields.notes ?? "",
    hs_meeting_outcome: fields.outcome,
  };
}

async function associateMeetingDefault(meetingId: string, toObjectType: "contacts" | "deals", toObjectId: string) {
  await hubspotRequest(
    `/crm/v4/objects/meetings/${encodeURIComponent(meetingId)}/associations/default/${toObjectType}/${encodeURIComponent(
      toObjectId,
    )}`,
    { method: "PUT" },
  );
}

/** Creates a HubSpot meeting engagement and associates it with the given contact/deal. */
export async function createMeeting(fields: MeetingFields): Promise<string> {
  const created = (await hubspotRequest("/crm/v3/objects/meetings", {
    method: "POST",
    body: { properties: meetingProperties(fields) },
  })) as MeetingObjectResult;

  if (fields.contactId) await associateMeetingDefault(created.id, "contacts", fields.contactId);
  if (fields.dealId) await associateMeetingDefault(created.id, "deals", fields.dealId);

  return created.id;
}

/**
 * Updates an existing HubSpot meeting's fields and (re-)associates it with
 * the given contact/deal. Associating is idempotent — PUTting the same
 * default association twice is a no-op — so this is safe to call even when
 * the contact/deal on the booking didn't change.
 */
export async function updateMeeting(meetingId: string, fields: MeetingFields): Promise<void> {
  await hubspotRequest(`/crm/v3/objects/meetings/${encodeURIComponent(meetingId)}`, {
    method: "PATCH",
    body: { properties: meetingProperties(fields) },
  });

  if (fields.contactId) await associateMeetingDefault(meetingId, "contacts", fields.contactId);
  if (fields.dealId) await associateMeetingDefault(meetingId, "deals", fields.dealId);
}

export async function setMeetingOutcome(meetingId: string, outcome: MeetingOutcome): Promise<void> {
  await hubspotRequest(`/crm/v3/objects/meetings/${encodeURIComponent(meetingId)}`, {
    method: "PATCH",
    body: { properties: { hs_meeting_outcome: outcome } },
  });
}

export async function listContactDeals(contactId: string): Promise<HubspotDeal[]> {
  const associations = (await hubspotRequest(
    `/crm/v4/objects/contacts/${encodeURIComponent(contactId)}/associations/deals`,
  )) as AssociationsResult;

  const dealIds = associations.results.map((r) => r.id);
  if (dealIds.length === 0) return [];

  const batch = (await hubspotRequest("/crm/v3/objects/deals/batch/read", {
    method: "POST",
    body: {
      properties: ["dealname", "dealstage", "amount"],
      inputs: dealIds.map((id) => ({ id })),
    },
  })) as DealBatchReadResult;

  return batch.results.map((d) => ({
    id: d.id,
    name: d.properties.dealname ?? "(untitled deal)",
    stage: d.properties.dealstage ?? null,
    amount: d.properties.amount ?? null,
  }));
}
