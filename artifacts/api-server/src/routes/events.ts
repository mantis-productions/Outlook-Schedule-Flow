import { Router, type IRouter } from "express";
import { eq } from "drizzle-orm";
import { db, repsTable } from "@workspace/db";
import { CreateEventBody, CreateEventResponse, UpdateEventBody, UpdateEventResponse } from "@workspace/api-zod";
import {
  createCalendarEvent,
  updateCalendarEvent,
  deleteCalendarEvent,
  GraphError,
} from "../lib/outlook";
import { encodeEventToken, decodeEventToken } from "../lib/slotStatus";

const router: IRouter = Router();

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

    res.status(201).json(
      CreateEventResponse.parse({
        eventId: encodeEventToken(rep.id, ev.id),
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
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to create Outlook event");
      res.status(502).json({
        error:
          "Could not create the Outlook event. Confirm the connected Microsoft account has delegate/full-access permission on this rep's mailbox.",
      });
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
  try {
    ({ repId: currentRepId, graphEventId } = decodeEventToken(rawToken));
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

    res.json(
      UpdateEventResponse.parse({
        eventId: encodeEventToken(targetRep.id, newEventId),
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
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to update Outlook event");
      res.status(502).json({ error: "Could not update the Outlook event." });
      return;
    }
    throw err;
  }
});

router.delete("/events/:eventId", async (req, res): Promise<void> => {
  const rawToken = Array.isArray(req.params.eventId) ? req.params.eventId[0] : req.params.eventId;

  let repId: number;
  let graphEventId: string;
  try {
    ({ repId, graphEventId } = decodeEventToken(rawToken));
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
    res.sendStatus(204);
  } catch (err) {
    if (err instanceof GraphError) {
      req.log.error({ err }, "Failed to delete Outlook event");
      res.status(502).json({ error: "Could not cancel the Outlook event." });
      return;
    }
    throw err;
  }
});

export default router;
