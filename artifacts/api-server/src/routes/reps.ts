import { Router, type IRouter } from "express";
import { and, eq, ne } from "drizzle-orm";
import { db, repsTable } from "@workspace/db";
import { UpdateRepBody, UpdateRepResponse } from "@workspace/api-zod";

const router: IRouter = Router();

// Minimal shape check — good enough to catch typos without rejecting
// legitimate UPNs (which aren't always a strict RFC 5322 address).
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function toRepJson(r: typeof repsTable.$inferSelect) {
  return {
    id: r.id,
    name: r.name,
    email: r.email,
    territory: r.territory,
    zipPrefix: r.zipPrefix,
  };
}

router.get("/reps", async (_req, res): Promise<void> => {
  const reps = await db.select().from(repsTable).orderBy(repsTable.id);
  res.json(reps.map(toRepJson));
});

router.patch("/reps/:repId", async (req, res): Promise<void> => {
  const repId = Number(req.params.repId);
  if (!Number.isInteger(repId)) {
    res.status(400).json({ error: "Invalid rep id" });
    return;
  }

  const parsed = UpdateRepBody.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({ error: parsed.error.message });
    return;
  }
  const body = parsed.data;

  const email = body.email.trim();
  if (!EMAIL_RE.test(email)) {
    res.status(400).json({ error: "Email must look like a valid address (e.g. name@kitchenmart.com)" });
    return;
  }

  const [existing] = await db.select().from(repsTable).where(eq(repsTable.id, repId));
  if (!existing) {
    res.status(404).json({ error: "Rep not found" });
    return;
  }

  const [emailOwner] = await db
    .select({ id: repsTable.id })
    .from(repsTable)
    .where(and(eq(repsTable.email, email), ne(repsTable.id, repId)));
  if (emailOwner) {
    res.status(400).json({ error: "Another rep already uses this email" });
    return;
  }

  const [updated] = await db
    .update(repsTable)
    .set({
      name: body.name.trim(),
      email,
      territory: body.territory.trim(),
      zipPrefix: body.zipPrefix.trim(),
    })
    .where(eq(repsTable.id, repId))
    .returning();

  res.json(UpdateRepResponse.parse(toRepJson(updated)));
});

export default router;
