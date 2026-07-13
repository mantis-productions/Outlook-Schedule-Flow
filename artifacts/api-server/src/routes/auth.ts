import { Router, type IRouter } from "express";
import {
  clearMicrosoftLogin,
  completeMicrosoftLogin,
  consumeLoginState,
  createLoginState,
  getMicrosoftAuthStatus,
  getMicrosoftLoginUrl,
  MicrosoftAuthError,
} from "../lib/microsoft-auth";

const router: IRouter = Router();

router.get("/auth/microsoft/status", async (_req, res): Promise<void> => {
  const status = await getMicrosoftAuthStatus();
  res.json(status);
});

router.get("/auth/microsoft/login", async (req, res): Promise<void> => {
  try {
    const state = createLoginState();
    const url = await getMicrosoftLoginUrl(state);
    const wantsJson = req.accepts(["html", "json"]) === "json" || req.query.format === "json";
    if (wantsJson) {
      res.json({ url, state });
      return;
    }
    res.redirect(url);
  } catch (err) {
    if (err instanceof MicrosoftAuthError) {
      res.status(err.status).json({ error: err.message, code: err.code });
      return;
    }
    throw err;
  }
});

router.get("/auth/microsoft/callback", async (req, res): Promise<void> => {
  const code = typeof req.query.code === "string" ? req.query.code : undefined;
  const state = typeof req.query.state === "string" ? req.query.state : undefined;
  const oauthError = typeof req.query.error === "string" ? req.query.error : undefined;

  if (oauthError) {
    const desc = typeof req.query.error_description === "string" ? req.query.error_description : oauthError;
    res.status(401).send(`Microsoft login was denied: ${desc}`);
    return;
  }

  if (!code || !state || !consumeLoginState(state)) {
    res.status(400).send("Invalid or expired Microsoft login state. Start sign-in again.");
    return;
  }

  try {
    await completeMicrosoftLogin(code);
    const redirectTo = process.env.MICROSOFT_LOGIN_SUCCESS_URL?.trim() || "/";
    res.redirect(redirectTo);
  } catch (err) {
    if (err instanceof MicrosoftAuthError) {
      res.status(err.status).send(err.message);
      return;
    }
    throw err;
  }
});

router.post("/auth/microsoft/logout", (_req, res): void => {
  clearMicrosoftLogin();
  res.sendStatus(204);
});

export default router;
