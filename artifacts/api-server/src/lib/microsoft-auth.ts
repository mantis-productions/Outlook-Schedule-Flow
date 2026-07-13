import {
  ConfidentialClientApplication,
  type AuthenticationResult,
  type AuthorizationUrlRequest,
  type AuthorizationCodeRequest,
} from "@azure/msal-node";
import { logger } from "./logger";

export type MicrosoftAuthMode = "entra-app" | "entra-delegated" | "replit-connector" | "unconfigured";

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

export class MicrosoftAuthError extends Error {
  constructor(
    message: string,
    public readonly code: "not_configured" | "token_expired" | "consent_required" | "invalid_grant" | "unknown",
    public readonly status = 401,
  ) {
    super(message);
  }
}

const GRAPH_SCOPES = [
  "https://graph.microsoft.com/Calendars.ReadWrite",
  "https://graph.microsoft.com/Calendars.Read",
  "https://graph.microsoft.com/User.Read",
  "offline_access",
];

const APP_ONLY_SCOPES = ["https://graph.microsoft.com/.default"];

function getTenantId(): string | undefined {
  return process.env.AZURE_TENANT_ID?.trim() || process.env.MICROSOFT_TENANT_ID?.trim();
}

function getClientId(): string | undefined {
  return process.env.AZURE_CLIENT_ID?.trim() || process.env.MICROSOFT_CLIENT_ID?.trim();
}

function getClientSecret(): string | undefined {
  return process.env.AZURE_CLIENT_SECRET?.trim() || process.env.MICROSOFT_CLIENT_SECRET?.trim();
}

function getRedirectUri(): string | undefined {
  return process.env.AZURE_REDIRECT_URI?.trim() || process.env.MICROSOFT_REDIRECT_URI?.trim();
}

function isReplitConnectorMode(): boolean {
  if (process.env.OUTLOOK_AUTH_MODE?.trim() === "replit") return true;
  if (getClientId() || getClientSecret() || getTenantId()) return false;
  // On Replit, fall back to the managed Outlook connector when Entra
  // credentials haven't been supplied yet.
  return process.env.REPL_ID !== undefined;
}

function isAppOnlyMode(): boolean {
  if (isReplitConnectorMode()) return false;
  const mode = process.env.OUTLOOK_AUTH_MODE?.trim();
  if (mode === "app") return true;
  if (mode === "delegated") return false;
  // Default to app-only when credentials are present — best fit for reading
  // every rep mailbox without requiring a dispatcher login per request.
  return Boolean(getClientId() && getClientSecret() && getTenantId());
}

let msalApp: ConfidentialClientApplication | null = null;

function getMsalApp(): ConfidentialClientApplication {
  const tenantId = getTenantId();
  const clientId = getClientId();
  const clientSecret = getClientSecret();

  if (!tenantId || !clientId || !clientSecret) {
    throw new MicrosoftAuthError(
      "Microsoft Entra is not configured. Set AZURE_TENANT_ID, AZURE_CLIENT_ID, and AZURE_CLIENT_SECRET.",
      "not_configured",
      503,
    );
  }

  if (!msalApp) {
    msalApp = new ConfidentialClientApplication({
      auth: {
        clientId,
        authority: `https://login.microsoftonline.com/${tenantId}`,
        clientSecret,
      },
    });
  }
  return msalApp;
}

export function getMicrosoftAuthMode(): MicrosoftAuthMode {
  if (isReplitConnectorMode()) return "replit-connector";
  if (!getClientId() || !getClientSecret() || !getTenantId()) return "unconfigured";
  return isAppOnlyMode() ? "entra-app" : "entra-delegated";
}

let appOnlyToken: { accessToken: string; expiresOn: Date } | null = null;

async function acquireAppOnlyToken(): Promise<string> {
  const app = getMsalApp();
  const now = Date.now();
  if (appOnlyToken && appOnlyToken.expiresOn.getTime() - 60_000 > now) {
    return appOnlyToken.accessToken;
  }

  const result = await app.acquireTokenByClientCredential({
    scopes: APP_ONLY_SCOPES,
  });

  if (!result?.accessToken) {
    throw new MicrosoftAuthError(
      "Could not acquire a Microsoft Graph app token. Confirm admin consent was granted for Calendars.ReadWrite and Calendars.Read application permissions.",
      "consent_required",
      403,
    );
  }

  appOnlyToken = {
    accessToken: result.accessToken,
    expiresOn: result.expiresOn ?? new Date(now + 3_600_000),
  };
  return result.accessToken;
}

// In-memory delegated session for the signed-in dispatcher. For production
// you'd persist this in Redis/Postgres; for this app a single dispatcher
// session per server instance is enough to prove the login flow.
let delegatedSession: AuthenticationResult | null = null;
const pendingStates = new Map<string, number>();

export function createLoginState(): string {
  const state = crypto.randomUUID();
  pendingStates.set(state, Date.now());
  for (const [key, created] of pendingStates) {
    if (Date.now() - created > 10 * 60_000) pendingStates.delete(key);
  }
  return state;
}

export function consumeLoginState(state: string): boolean {
  const created = pendingStates.get(state);
  if (!created || Date.now() - created > 10 * 60_000) return false;
  pendingStates.delete(state);
  return true;
}

export async function getMicrosoftLoginUrl(state: string): Promise<string> {
  const redirectUri = getRedirectUri();
  if (!redirectUri) {
    throw new MicrosoftAuthError(
      "AZURE_REDIRECT_URI is required for delegated Microsoft login.",
      "not_configured",
      503,
    );
  }

  const request: AuthorizationUrlRequest = {
    scopes: GRAPH_SCOPES,
    redirectUri,
    state,
    prompt: "select_account",
  };

  return getMsalApp().getAuthCodeUrl(request);
}

export async function completeMicrosoftLogin(code: string): Promise<AuthenticationResult> {
  const redirectUri = getRedirectUri();
  if (!redirectUri) {
    throw new MicrosoftAuthError("AZURE_REDIRECT_URI is required.", "not_configured", 503);
  }

  const request: AuthorizationCodeRequest = {
    code,
    scopes: GRAPH_SCOPES,
    redirectUri,
  };

  try {
    const result = await getMsalApp().acquireTokenByCode(request);
    if (!result?.accessToken) {
      throw new MicrosoftAuthError("Microsoft login did not return an access token.", "unknown");
    }
    delegatedSession = result;
    return result;
  } catch (err) {
    logger.warn({ err }, "Microsoft delegated login failed");
    throw new MicrosoftAuthError(
      "Microsoft login failed or was denied. Confirm the Entra app has delegated Calendars.ReadWrite and Calendars.Read permissions with admin consent.",
      "invalid_grant",
      401,
    );
  }
}

export function clearMicrosoftLogin(): void {
  delegatedSession = null;
}

async function acquireDelegatedToken(): Promise<string> {
  if (!delegatedSession?.accessToken) {
    throw new MicrosoftAuthError(
      "Microsoft sign-in required. Connect your Microsoft account before reading or booking Outlook calendars.",
      "token_expired",
      401,
    );
  }

  const expiresOn = delegatedSession.expiresOn?.getTime() ?? 0;
  if (expiresOn - 60_000 > Date.now()) {
    return delegatedSession.accessToken;
  }

  if (!delegatedSession.account) {
    throw new MicrosoftAuthError("Microsoft session expired — please sign in again.", "token_expired", 401);
  }

  const refreshed = await getMsalApp().acquireTokenSilent({
    account: delegatedSession.account,
    scopes: GRAPH_SCOPES,
  });

  if (!refreshed?.accessToken) {
    delegatedSession = null;
    throw new MicrosoftAuthError("Microsoft session expired — please sign in again.", "token_expired", 401);
  }

  delegatedSession = refreshed;
  return refreshed.accessToken;
}

export async function getGraphAccessToken(): Promise<string | null> {
  const mode = getMicrosoftAuthMode();
  if (mode === "replit-connector" || mode === "unconfigured") return null;
  if (mode === "entra-app") return acquireAppOnlyToken();
  return acquireDelegatedToken();
}

export async function getMicrosoftAuthStatus(): Promise<MicrosoftAuthStatus> {
  const mode = getMicrosoftAuthMode();

  if (mode === "unconfigured") {
    return {
      mode,
      connected: false,
      error: "Microsoft Entra is not configured. Add AZURE_TENANT_ID, AZURE_CLIENT_ID, and AZURE_CLIENT_SECRET.",
    };
  }

  if (mode === "replit-connector") {
    return {
      mode,
      connected: true,
      scopes: ["replit-connector"],
    };
  }

  if (mode === "entra-app") {
    try {
      await acquireAppOnlyToken();
      return {
        mode,
        connected: true,
        scopes: APP_ONLY_SCOPES,
        expiresAt: appOnlyToken?.expiresOn.toISOString(),
      };
    } catch (err) {
      const message =
        err instanceof MicrosoftAuthError
          ? err.message
          : "Could not acquire Microsoft Graph app token.";
      return { mode, connected: false, error: message };
    }
  }

  if (!delegatedSession?.accessToken) {
    return {
      mode,
      connected: false,
      error: "Sign in with Microsoft to connect Outlook.",
    };
  }

  return {
    mode,
    connected: true,
    user: {
      displayName: delegatedSession.account?.name ?? undefined,
      email: delegatedSession.account?.username ?? undefined,
    },
    scopes: delegatedSession.scopes,
    expiresAt: delegatedSession.expiresOn?.toISOString(),
  };
}

export function graphErrorMessage(status: number, body: unknown): string {
  const text = typeof body === "string" ? body : JSON.stringify(body);
  if (status === 401) {
    return "Microsoft Graph rejected the access token. Reconnect Microsoft or verify the Entra app credentials.";
  }
  if (status === 403) {
    if (text.includes("ErrorAccessDenied") || text.includes("accessDenied")) {
      return "Missing calendar permission. Grant Calendars.ReadWrite (and Calendars.Read for availability) with admin consent, and ensure the signed-in account has delegate/full-access on each rep mailbox.";
    }
    return "Microsoft Graph denied this request. Confirm admin consent and mailbox delegate permissions.";
  }
  if (status === 404) {
    return "Rep mailbox not found in Microsoft 365. Verify the rep's email/UPN in Manage Reps matches their real sign-in address.";
  }
  if (status === 429) {
    return "Microsoft Graph rate limit hit. Wait a moment and refresh availability.";
  }
  return `Microsoft Graph request failed (${status}).`;
}
