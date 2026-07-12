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
