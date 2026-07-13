// KitchenMart's dispatcher calendar has 9 meaningful appointment statuses.
// Outlook/Graph only understands generic free/busy + optional categories, so
// we encode our status as a short tag prefixed onto the event subject
// (e.g. "[KM:IA] Smith Kitchen Consult"). This survives calendar sync, is
// readable by anyone glancing at the raw Outlook calendar, and lets us
// recover the exact KitchenMart status on read without guessing from
// free/busy state alone.

export type SlotStatus =
  | "open"
  | "initialAppt"
  | "booked"
  | "dayOff"
  | "closed"
  | "holiday"
  | "canceled"
  | "showroom"
  | "atVendor";

const TAG_BY_STATUS: Record<Exclude<SlotStatus, "open">, string> = {
  initialAppt: "IA",
  booked: "BK",
  dayOff: "DO",
  closed: "CL",
  holiday: "HOL",
  canceled: "CX",
  showroom: "SR",
  atVendor: "AV",
};

const STATUS_BY_TAG: Record<string, Exclude<SlotStatus, "open">> = Object.fromEntries(
  Object.entries(TAG_BY_STATUS).map(([status, tag]) => [tag, status as Exclude<SlotStatus, "open">]),
);

const SUBJECT_TAG_RE = /^\[KM:([A-Z]+)\]\s*/;

export function encodeSubject(status: Exclude<SlotStatus, "open">, title: string): string {
  const tag = TAG_BY_STATUS[status];
  return `[KM:${tag}] ${title}`;
}

export function decodeSubject(subject: string | null | undefined): {
  status: Exclude<SlotStatus, "open">;
  title: string;
} {
  const raw = subject ?? "";
  const match = SUBJECT_TAG_RE.exec(raw);
  if (match) {
    const status = STATUS_BY_TAG[match[1]] ?? "booked";
    return { status, title: raw.slice(match[0].length) };
  }
  // Event exists but wasn't created by this app (e.g. booked directly in
  // Outlook) — treat as a generic booking rather than guessing.
  return { status: "booked", title: raw };
}

// Opaque path-safe token that carries both the owning rep id and the
// underlying Graph event id, so PATCH/DELETE /events/:eventId can be a
// single path param (mixing path + query params on the same operation
// trips up the OpenAPI codegen — see lib/api-spec/openapi.yaml).
export function encodeEventToken(repId: number, graphEventId: string, hubspotMeetingId: string | null = null): string {
  const json = JSON.stringify({ r: repId, g: graphEventId, h: hubspotMeetingId });
  return Buffer.from(json, "utf8").toString("base64url");
}

export function decodeEventToken(token: string): {
  repId: number;
  graphEventId: string;
  hubspotMeetingId: string | null;
} {
  const json = Buffer.from(token, "base64url").toString("utf8");
  const parsed = JSON.parse(json) as { r: number; g: string; h?: string | null };
  return { repId: parsed.r, graphEventId: parsed.g, hubspotMeetingId: parsed.h ?? null };
}
