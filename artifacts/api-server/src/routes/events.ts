import { Router, type IRouter } from "express";
import { eq } from "drizzle-orm";
import { db, repsTable } from "@workspace/db";
import { CreateEventBody, CreateEventResponse, UpdateEventBody, UpdateEventResponse } from "@workspace/api-zod";
import {
  createCalendarEvent,
  updateCalendarEvent,
  deleteCalendarEvent,
  setEventHubspotMeetingId,
  GraphError,
} from "../lib/outlook";
import { encodeEventToken, decodeEventToken, type SlotStatus } from "../lib/slotStatus";
import { createMeeting, updateMeeting, setMeetingOutcome, HubspotError, type MeetingOutcome } from "../lib/hubspot";
import { MicrosoftAuthError } from "../lib/microsoft-auth";

const router: IRouter = Router();

// The dispatcher board has 9 statuses, but HubSpot's meeting engagement
// only understands 5 outcomes — collapse the rest onto the closest
// equivalent instead of rejecting the sync.
function toMeetingOutcome(status: Exclude<SlotStatus, "open">): MeetingOutcome {
  if (status === "canceled") return "CANCELED";
  return "SCHEDULED";
}

// Creates or updates the linked HubSpot meeting for a booking, then stamps
// the (possibly new) meeting id back onto the Graph event so the next edit
// finds the same engagement instead of creating a duplicate. Only runs when
// the dispatcher attached a HubSpot contact and/or deal to this booking —
// internal-only slots (day off, holiday, etc.) never carry these ids.
async function syncHubspotMeeting(params: {
  repEmail: string;
  graphEventId: string;
  existingMeetingId: string | null;
  hubspotContactId?: string;
  hubspotDealId?: string;
  title: string;
  startIso: string;
  endIso: string;
  location?: string;
  notes?: string;
  status: Exclude<SlotStatus, "open">;
}): Promise<void> {
  if (!params.hubspotContactId && !params.hubspotDealId) return;

  const fields = {
    title: params.title,
    startIso: params.startIso,
    endIso: params.endIso,
    location: params.location,
    notes: params.notes,
    outcome: toMeetingOutcome(params.status),
    contactId: params.hubspotContactId,
    dealId: params.hubspotDealId,
  };

  const meetingId = params.existingMeetingId
    ? await updateMeeting(params.existingMeetingId, fields).then(() => params.existingMeetingId!)
    : await createMeeting(fields);

  await setEventHubspotMeetingId(params.repEmail, params.graphEventId, meetingId);
}

// body.start/body.end are always full UTC instants (zod parses them into
// Date objects, and .toISOString() below always yields a "Z"-suffixed
// UTC string). Microsoft Graph's event dateTime/timeZone pair interprets
// the dateTime digits *as wall-clock time in the given timeZone* — it
// does not treat a trailing "Z" as UTC. Telling Graph "UTC" here (rather
// than KitchenMart's business timezone) is what makes the UTC digits we
// send actually mean UTC; using the business timezone name instead would
// silently re-interpret the same digits as local business time and shift
// every booking by the zone's UTC offset.
const GRAPH_TIME_ZONE = "UTC";

async function findRep(id: number) {
  const [rep] = await db.select().from(repsTable).where(eq(repsTable.id, id));
  return rep;
}

router.post("/events", async (req, res): Promise<void> => {
  const parsed = CreateEventBody.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({ error: parsed.error.message });
    return;
  }
  const body = parsed.data;

  if (body.status === "open") {
    res.status(400).json({
      error: '"open" means no event exists — there is nothing to create. Delete the existing event instead to free the slot.',
    });
    return;
  }

  const rep = await findRep(body.repId);
  if (!rep) {
    res.status(404).json({ error: "Rep not found" });
    return;
  }

  const startIso = body.start.toISOString();
  const endIso = body.end.toISOString();

  try {
    const ev = await createCalendarEvent({
      repEmail: rep.email,
      title: body.title,
      status: body.status,
      startIso,
      endIso,
      timeZone: GRAPH_TIME_ZONE,
      location: body.location,
      notes: body.notes,
      attendeeEmails: body.attendeeEmails,
      notify: body.notify ?? false,
    });

    let hubspotMeetingId: string | null = null;
    try {
      if (body.hubspotContactId || body.hubspotDealId) {
        hubspotMeetingId = await createMeeting({
          title: body.title,
          startIso,
          endIso,
          location: body.location,
          notes: body.notes,
          outcome: toMeetingOutcome(body.status),
          contactId: body.hubspotContactId,
          dealId: body.hubspotDealId,
        });
        await setEventHubspotMeetingId(rep.email, ev.id, hubspotMeetingId);
      }
    } catch (err) {
      if (err instanceof HubspotError) {
        // The Outlook event is already booked — don't fail the whole
        // request over a HubSpot sync error. Log it and let the
        // dispatcher retry the HubSpot link later; the calendar hold is
        // more time-sensitive than the CRM sync.
        req.log.error({ err }, "Outlook event created, but HubSpot meeting sync failed");
      } else {
        throw err;
      }
    }

    res.status(201).json(
      CreateEventResponse.parse({
        eventId: encodeEventToken(rep.id, ev.id, hubspotMeetingId),
        repId: rep.id,
        status: body.status,
        start: startIso,
        end: endIso,
        title: body.title,
        location: body.location ?? null,
        notes: body.notes ?? null,
        attendees: body.attendeeEmails ?? [],
        hubspotContactId: body.hubspotContactId ?? null,
        hubspotDealId: body.hubspotDealId ?? null,
      }),
    );
  } catch (err) {
    if (err instanceof MicrosoftAuthError) {
      req.log.error({ err }, "Microsoft auth is not ready for Outlook event creation");
      res.status(err.status).json({ error: err.message, code: err.code });
      return;
    }
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to create Outlook event");
      const status = err.code === "auth" ? 401 : err.code === "permission" ? 403 : 502;
      res.status(status).json({ error: err.message, code: err.code ?? "unknown" });
      return;
    }
    throw err;
  }
});

router.patch("/events/:eventId", async (req, res): Promise<void> => {
  const rawToken = Array.isArray(req.params.eventId) ? req.params.eventId[0] : req.params.eventId;
  const parsed = UpdateEventBody.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({ error: parsed.error.message });
    return;
  }
  const body = parsed.data;

  if (body.status === "open") {
    res.status(400).json({
      error: '"open" means no event exists. Delete this event instead to free the slot.',
    });
    return;
  }

  let currentRepId: number;
  let graphEventId: string;
  let existingHubspotMeetingId: string | null;
  try {
    ({ repId: currentRepId, graphEventId, hubspotMeetingId: existingHubspotMeetingId } = decodeEventToken(rawToken));
  } catch {
    res.status(400).json({ error: "Invalid event id" });
    return;
  }

  const currentRep = await findRep(currentRepId);
  const targetRep = await findRep(body.repId);
  if (!currentRep || !targetRep) {
    res.status(404).json({ error: "Rep not found" });
    return;
  }

  const startIso = body.start.toISOString();
  const endIso = body.end.toISOString();

  const eventFields = {
    title: body.title,
    status: body.status,
    startIso,
    endIso,
    timeZone: GRAPH_TIME_ZONE,
    location: body.location,
    notes: body.notes,
    attendeeEmails: body.attendeeEmails,
    notify: body.notify ?? false,
  } as const;

  try {
    let newEventId: string;
    if (targetRep.id !== currentRep.id) {
      // Graph events belong to a single mailbox — reassigning to a
      // different rep means deleting the old event and creating a new
      // one on the target rep's calendar.
      await deleteCalendarEvent(currentRep.email, graphEventId);
      const created = await createCalendarEvent({ repEmail: targetRep.email, ...eventFields });
      newEventId = created.id;
    } else {
      const updated = await updateCalendarEvent(currentRep.email, graphEventId, {
        repEmail: currentRep.email,
        ...eventFields,
      });
      newEventId = updated.id;
    }

    let hubspotMeetingId = existingHubspotMeetingId;
    try {
      if (body.hubspotContactId || body.hubspotDealId) {
        hubspotMeetingId = existingHubspotMeetingId
          ? await updateMeeting(existingHubspotMeetingId, {
              title: body.title,
              startIso,
              endIso,
              location: body.location,
              notes: body.notes,
              outcome: toMeetingOutcome(body.status),
              contactId: body.hubspotContactId,
              dealId: body.hubspotDealId,
            }).then(() => existingHubspotMeetingId)
          : await createMeeting({
              title: body.title,
              startIso,
              endIso,
              location: body.location,
              notes: body.notes,
              outcome: toMeetingOutcome(body.status),
              contactId: body.hubspotContactId,
              dealId: body.hubspotDealId,
            });
        await setEventHubspotMeetingId(targetRep.email, newEventId, hubspotMeetingId!);
      } else if (existingHubspotMeetingId && body.status === "canceled") {
        // No contact/deal on this edit, but a linked meeting already
        // exists and the dispatcher cancelled the slot — reflect that on
        // the HubSpot timeline instead of leaving it stuck as SCHEDULED.
        await setMeetingOutcome(existingHubspotMeetingId, "CANCELED");
      }
    } catch (err) {
      if (err instanceof HubspotError) {
        req.log.error({ err }, "Outlook event updated, but HubSpot meeting sync failed");
      } else {
        throw err;
      }
    }

    res.json(
      UpdateEventResponse.parse({
        eventId: encodeEventToken(targetRep.id, newEventId, hubspotMeetingId),
        repId: targetRep.id,
        status: body.status,
        start: startIso,
        end: endIso,
        title: body.title,
        location: body.location ?? null,
        notes: body.notes ?? null,
        attendees: body.attendeeEmails ?? [],
        hubspotContactId: body.hubspotContactId ?? null,
        hubspotDealId: body.hubspotDealId ?? null,
      }),
    );
  } catch (err) {
    if (err instanceof MicrosoftAuthError) {
      req.log.error({ err }, "Microsoft auth is not ready for Outlook event update");
      res.status(err.status).json({ error: err.message, code: err.code });
      return;
    }
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to update Outlook event");
      const status = err.code === "auth" ? 401 : err.code === "permission" ? 403 : 502;
      res.status(status).json({ error: err.message, code: err.code ?? "unknown" });
      return;
    }
    throw err;
  }
});

router.delete("/events/:eventId", async (req, res): Promise<void> => {
  const rawToken = Array.isArray(req.params.eventId) ? req.params.eventId[0] : req.params.eventId;

  let repId: number;
  let graphEventId: string;
  let hubspotMeetingId: string | null;
  try {
    ({ repId, graphEventId, hubspotMeetingId } = decodeEventToken(rawToken));
  } catch {
    res.status(400).json({ error: "Invalid event id" });
    return;
  }

  const rep = await findRep(repId);
  if (!rep) {
    res.status(404).json({ error: "Rep not found" });
    return;
  }

  try {
    await deleteCalendarEvent(rep.email, graphEventId);
    if (hubspotMeetingId) {
      try {
        await setMeetingOutcome(hubspotMeetingId, "CANCELED");
      } catch (err) {
        if (err instanceof HubspotError) {
          req.log.error({ err }, "Outlook event deleted, but HubSpot meeting outcome sync failed");
        } else {
          throw err;
        }
      }
    }
    res.sendStatus(204);
  } catch (err) {
    if (err instanceof MicrosoftAuthError) {
      req.log.error({ err }, "Microsoft auth is not ready for Outlook event deletion");
      res.status(err.status).json({ error: err.message, code: err.code });
      return;
    }
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to delete Outlook event");
      const status = err.code === "auth" ? 401 : err.code === "permission" ? 403 : 502;
      res.status(status).json({ error: err.message, code: err.code ?? "unknown" });
      return;
    }
    throw err;
  }
});

export default router;
