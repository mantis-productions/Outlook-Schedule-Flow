// Thin fetch client for the KitchenMart dispatcher calendar's real data.
// Talks directly to the api-server artifact, which is proxied at the
// shared "/api" path prefix regardless of which artifact's iframe issued
// the request.

export interface ApiRep {
  id: number;
  name: string;
  email: string;
  territory: string;
  zipPrefix: string;
}

export type ApiSlotStatus =
  | "open"
  | "initialAppt"
  | "booked"
  | "dayOff"
  | "closed"
  | "holiday"
  | "canceled"
  | "showroom"
  | "atVendor";

export interface ApiScheduleItem {
  eventId: string | null;
  repId: number;
  status: ApiSlotStatus;
  start: string; // ISO instant
  end: string; // ISO instant
  title: string | null;
  location: string | null;
  notes: string | null;
  attendees: string[];
  hubspotContactId: string | null;
  hubspotDealId: string | null;
}

export interface ApiHubspotContact {
  id: string;
  name: string;
  email: string | null;
  phone: string | null;
  zip: string | null;
}

export interface ApiHubspotDeal {
  id: string;
  name: string;
  stage: string | null;
  amount: string | null;
}

export interface EventPayload {
  repId: number;
  title: string;
  start: string;
  end: string;
  status: Exclude<ApiSlotStatus, "open">;
  location?: string;
  notes?: string;
  attendeeEmails?: string[];
  notify?: boolean;
  hubspotContactId?: string;
  hubspotDealId?: string;
}

export class ApiError extends Error {
  constructor(
    message: string,
    public readonly status: number,
    public readonly code?: string,
  ) {
    super(message);
  }
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`/api${path}`, {
    ...init,
    headers: { "Content-Type": "application/json", ...(init?.headers ?? {}) },
  });
  if (!res.ok) {
    let message = `Request failed with ${res.status}`;
    let code: string | undefined;
    try {
      const body = await res.json();
      if (body?.error) message = body.error;
      if (body?.code) code = body.code;
    } catch {
      // ignore
    }
    throw new ApiError(message, res.status, code);
  }
  if (res.status === 204) return undefined as T;
  return res.json() as Promise<T>;
}

export function fetchReps(): Promise<ApiRep[]> {
  return request<ApiRep[]>("/reps");
}

export interface RepUpdatePayload {
  name: string;
  email: string;
  territory: string;
  zipPrefix: string;
}

export function updateRep(repId: number, payload: RepUpdatePayload): Promise<ApiRep> {
  return request<ApiRep>(`/reps/${encodeURIComponent(repId)}`, {
    method: "PATCH",
    body: JSON.stringify(payload),
  });
}

export function fetchSchedule(repIds: number[], start: Date, end: Date): Promise<{ items: ApiScheduleItem[] }> {
  const params = new URLSearchParams({
    repIds: repIds.join(","),
    start: start.toISOString(),
    end: end.toISOString(),
  });
  return request(`/schedule?${params.toString()}`);
}

export function createEvent(payload: EventPayload): Promise<ApiScheduleItem> {
  return request("/events", { method: "POST", body: JSON.stringify(payload) });
}

export function updateEvent(eventId: string, payload: EventPayload): Promise<ApiScheduleItem> {
  return request(`/events/${encodeURIComponent(eventId)}`, {
    method: "PATCH",
    body: JSON.stringify(payload),
  });
}

export function deleteEvent(eventId: string): Promise<void> {
  return request(`/events/${encodeURIComponent(eventId)}`, { method: "DELETE" });
}

export function searchHubspotContacts(q: string): Promise<ApiHubspotContact[]> {
  return request(`/hubspot/contacts?${new URLSearchParams({ q }).toString()}`);
}

export function fetchHubspotDeals(contactId: string): Promise<ApiHubspotDeal[]> {
  return request(`/hubspot/contacts/${encodeURIComponent(contactId)}/deals`);
}

export type MicrosoftAuthMode = 'entra-app' | 'entra-delegated' | 'replit-connector' | 'unconfigured';

export interface MicrosoftAuthStatus {
  mode: MicrosoftAuthMode;
  connected: boolean;
  user?: {
    displayName?: string;
    email?: string;
  };
  scopes?: string[];
  expiresAt?: string;
  error?: string;
}

export function fetchMicrosoftAuthStatus(): Promise<MicrosoftAuthStatus> {
  return request<MicrosoftAuthStatus>('/auth/microsoft/status');
}

export function startMicrosoftLogin(): void {
  window.location.href = '/api/auth/microsoft/login';
}

export function logoutMicrosoft(): Promise<void> {
  return request('/auth/microsoft/logout', { method: 'POST' });
}
