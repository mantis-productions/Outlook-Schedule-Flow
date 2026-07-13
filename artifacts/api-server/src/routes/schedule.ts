import { Router, type IRouter } from "express";
import { inArray } from "drizzle-orm";
import { db, repsTable, type Rep } from "@workspace/db";
import { GetScheduleQueryParams, GetScheduleResponse } from "@workspace/api-zod";
import { getCalendarViewBatch, getScheduleBatch, GraphError, decodeSubject, extractHubspotMeetingId } from "../lib/outlook";
import { encodeEventToken } from "../lib/slotStatus";
import { MicrosoftAuthError } from "../lib/microsoft-auth";

const router: IRouter = Router();

const SLOT_MINUTES = 30;
const DEFAULT_TIME_ZONE = "America/New_York";

router.get("/schedule", async (req, res): Promise<void> => {
  const parsed = GetScheduleQueryParams.safeParse(req.query);
  if (!parsed.success) {
    res.status(400).json({ error: parsed.error.message });
    return;
  }
  const { repIds, start, end, timeZone } = parsed.data;
  const businessTimeZone = timeZone ?? DEFAULT_TIME_ZONE;

  const ids = repIds
    .split(",")
    .map((s: string) => parseInt(s.trim(), 10))
    .filter((n: number) => !Number.isNaN(n));

  if (ids.length === 0) {
    res.status(400).json({ error: "repIds must contain at least one valid rep id" });
    return;
  }

  const startDate = start;
  const endDate = end;
  if (startDate >= endDate) {
    res.status(400).json({ error: "start must be before end" });
    return;
  }

  const reps: Rep[] = await db.select().from(repsTable).where(inArray(repsTable.id, ids));
  if (reps.length === 0) {
    res.json(GetScheduleResponse.parse({ items: [] }));
    return;
  }

  let eventsByEmail: Record<string, Awaited<ReturnType<typeof getCalendarViewBatch>>[string]>;
  try {
    // Warm getSchedule first — surfaces mailbox permission problems early and
    // keeps the merged free/busy view fresh even though calendarView is what
    // supplies the KitchenMart status tags we decode from event subjects.
    await getScheduleBatch(
      reps.map((r) => r.email),
      startDate.toISOString(),
      endDate.toISOString(),
      businessTimeZone,
    );

    eventsByEmail = await getCalendarViewBatch(
      reps.map((r) => r.email),
      startDate.toISOString(),
      endDate.toISOString(),
    );
  } catch (err) {
    if (err instanceof MicrosoftAuthError) {
      req.log.error({ err }, "Microsoft auth is not ready for Outlook availability");
      res.status(err.status).json({ error: err.message, code: err.code });
      return;
    }
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to read Outlook availability from Microsoft Graph");
      const status = err.code === "auth" ? 401 : err.code === "permission" ? 403 : 502;
      res.status(status).json({
        error: err.message,
        code: err.code ?? "unknown",
      });
      return;
    }
    throw err;
  }

  const items: {
    eventId: string | null;
    repId: number;
    status: string;
    start: string;
    end: string;
    title: string | null;
    location: string | null;
    notes: string | null;
    attendees: string[];
    hubspotContactId: string | null;
    hubspotDealId: string | null;
  }[] = [];

  for (const rep of reps) {
    const events = eventsByEmail[rep.email] ?? [];

    // Build the 30-minute grid for this rep, defaulting every slot to
    // "open" (available to book) and overlaying any real Outlook events.
    const slotStarts: Date[] = [];
    for (let t = new Date(startDate); t < endDate; t = new Date(t.getTime() + SLOT_MINUTES * 60_000)) {
      slotStarts.push(new Date(t));
    }

    const covered = new Set<number>();

    for (const ev of events) {
      // Graph returns calendarView times in UTC by default (no Prefer
      // header was set) but without a trailing "Z" — append it so Date
      // parses these as UTC instants rather than local time.
      const toUtcIso = (dt: string) => (dt.endsWith("Z") ? dt : `${dt}Z`);
      const evStart = new Date(toUtcIso(ev.start.dateTime));
      const evEnd = new Date(toUtcIso(ev.end.dateTime));
      const { status, title } = decodeSubject(ev.subject);
      const token = encodeEventToken(rep.id, ev.id, extractHubspotMeetingId(ev));

      slotStarts.forEach((slotStart, i) => {
        const slotEnd = new Date(slotStart.getTime() + SLOT_MINUTES * 60_000);
        if (evStart < slotEnd && evEnd > slotStart) {
          covered.add(i);
          items.push({
            eventId: token,
            repId: rep.id,
            status,
            start: slotStart.toISOString(),
            end: slotEnd.toISOString(),
            title,
            location: ev.location?.displayName ?? null,
            notes: ev.bodyPreview ?? null,
            attendees: (ev.attendees ?? []).map((a) => a.emailAddress.address),
            hubspotContactId: null,
            hubspotDealId: null,
          });
        }
      });
    }

    slotStarts.forEach((slotStart, i) => {
      if (covered.has(i)) return;
      const slotEnd = new Date(slotStart.getTime() + SLOT_MINUTES * 60_000);
      items.push({
        eventId: null,
        repId: rep.id,
        status: "open",
        start: slotStart.toISOString(),
        end: slotEnd.toISOString(),
        title: null,
        location: null,
        notes: null,
        attendees: [],
        hubspotContactId: null,
        hubspotDealId: null,
      });
    });
  }

  res.json(GetScheduleResponse.parse({ items }));
});

export default router;
