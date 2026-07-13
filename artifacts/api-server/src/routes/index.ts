import { Router, type IRouter } from "express";
import healthRouter from "./health";
import authRouter from "./auth";
import repsRouter from "./reps";
import scheduleRouter from "./schedule";
import eventsRouter from "./events";
import hubspotRouter from "./hubspot";

const router: IRouter = Router();

router.use(healthRouter);
router.use(authRouter);
router.use(repsRouter);
router.use(scheduleRouter);
router.use(eventsRouter);
router.use(hubspotRouter);

export default router;
