import { Router, type IRouter } from "express";
import { db, repsTable } from "@workspace/db";

const router: IRouter = Router();

router.get("/reps", async (_req, res): Promise<void> => {
  const reps = await db.select().from(repsTable).orderBy(repsTable.id);
  res.json(
    reps.map((r) => ({
      id: r.id,
      name: r.name,
      email: r.email,
      territory: r.territory,
      zipPrefix: r.zipPrefix,
    })),
  );
});

export default router;
