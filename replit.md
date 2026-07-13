# KitchenMart Dispatch

Dispatcher calendar for booking field sales rep appointments. Reads real Outlook availability via Microsoft Graph, books events on rep calendars, and syncs linked HubSpot meetings.

## Run & Operate

- `pnpm --filter @workspace/api-server run dev` — run the API server (port 5000)
- `pnpm --filter @workspace/kitchenmart-dispatch run dev` — run the dispatcher UI
- `pnpm run typecheck` — full typecheck across all packages
- `pnpm run build` — typecheck + build all packages
- `pnpm --filter @workspace/api-spec run codegen` — regenerate API hooks and Zod schemas from the OpenAPI spec
- `pnpm --filter @workspace/db run push` — push DB schema changes (dev only)

### Required env

| Variable | Purpose |
|----------|---------|
| `DATABASE_URL` | Postgres connection string |
| `PORT` | Server port |
| `BASE_PATH` | Vite base path for the dispatch UI |

### Microsoft Outlook (choose one auth mode)

**Option A — Microsoft Entra app-only (recommended for production)**

Reads and writes every rep mailbox without a per-request dispatcher login.

| Variable | Purpose |
|----------|---------|
| `AZURE_TENANT_ID` | KitchenMart M365 tenant ID |
| `AZURE_CLIENT_ID` | Entra app (client) ID |
| `AZURE_CLIENT_SECRET` | Entra app client secret |
| `OUTLOOK_AUTH_MODE` | Set to `app` (default when creds are present) |

**Option B — Microsoft Entra delegated login**

Dispatcher signs in with Microsoft; the signed-in account must have delegate/full-access on each rep mailbox.

| Variable | Purpose |
|----------|---------|
| `AZURE_TENANT_ID` | KitchenMart M365 tenant ID |
| `AZURE_CLIENT_ID` | Entra app (client) ID |
| `AZURE_CLIENT_SECRET` | Entra app client secret |
| `AZURE_REDIRECT_URI` | OAuth callback, e.g. `https://your-host/api/auth/microsoft/callback` |
| `OUTLOOK_AUTH_MODE` | Set to `delegated` |
| `MICROSOFT_LOGIN_SUCCESS_URL` | Optional post-login redirect (defaults to `/`) |

**Option C — Replit Outlook connector (Replit only)**

Set `OUTLOOK_AUTH_MODE=replit` or omit Entra credentials on Replit; Graph calls proxy through `@replit/connectors-sdk`.

## Microsoft Entra app registration

1. In [Microsoft Entra admin center](https://entra.microsoft.com) → **App registrations** → **New registration**
2. Name: `KitchenMart Dispatch`
3. Supported account types: **Accounts in this organizational directory only**
4. Redirect URI (delegated mode only): Web → `https://<your-host>/api/auth/microsoft/callback`

### API permissions (admin consent required)

**App-only mode (`OUTLOOK_AUTH_MODE=app`)**

| Permission | Type | Why |
|------------|------|-----|
| `Calendars.ReadWrite` | Application | Create/update/delete rep calendar events |
| `Calendars.Read` | Application | `getSchedule` availability refresh |

**Delegated mode (`OUTLOOK_AUTH_MODE=delegated`)**

| Permission | Type | Why |
|------------|------|-----|
| `Calendars.ReadWrite` | Delegated | Book meetings on delegate-accessible mailboxes |
| `Calendars.Read` | Delegated | Read availability via `getSchedule` + `calendarView` |
| `User.Read` | Delegated | Show signed-in dispatcher in the UI |

5. **Certificates & secrets** → create a client secret → copy to `AZURE_CLIENT_SECRET`
6. **Grant admin consent** for the KitchenMart tenant
7. Ensure the app (app-only) or signed-in dispatcher account (delegated) has **delegate or full-access** on each rep mailbox listed in **Manage Reps**

## Stack

- pnpm workspaces, Node.js 24, TypeScript 5.9
- API: Express 5 + `@azure/msal-node` for Microsoft Graph auth
- UI: React + Vite (`artifacts/kitchenmart-dispatch`)
- DB: PostgreSQL + Drizzle ORM
- Validation: Zod (`zod/v4`), `drizzle-zod`
- API codegen: Orval (from OpenAPI spec)

## Where things live

| Area | Path |
|------|------|
| Dispatcher UI | `artifacts/kitchenmart-dispatch/src/dispatch/OutlookOverlay.tsx` |
| API server | `artifacts/api-server/src/` |
| Microsoft auth | `artifacts/api-server/src/lib/microsoft-auth.ts` |
| Graph / Outlook | `artifacts/api-server/src/lib/outlook.ts` |
| OpenAPI spec | `lib/api-spec/openapi.yaml` |
| Rep directory schema | `lib/db/src/schema/reps.ts` |

## Architecture decisions

- **calendarView for slot grid, getSchedule for availability refresh** — `getSchedule` returns free/busy only; `calendarView` returns full events so KitchenMart status tags in subjects can be decoded.
- **App-only auth by default** — server reads all rep mailboxes without requiring dispatcher login on every request.
- **Replit connector fallback** — when running on Replit without Entra env vars, Graph calls continue to work via the managed connector.
- **Fixed business timezone** — all wall-clock times use `America/New_York` regardless of the dispatcher's OS timezone.
- **Graph `timeZone: UTC`** — UTC ISO instants from the client are sent to Graph with `timeZone: "UTC"` so digits aren't re-interpreted as local time.

## Product

- Master board + per-rep week views (Mon–Fri, 8:00–17:30, 30-min slots)
- Click a slot → Outlook-style booking modal (Save = hold, Send = email attendees)
- HubSpot contact search + deal association on bookings
- Live availability refresh from Outlook
- Manage Reps admin panel (fix rep email/UPN without redeploy)

## Gotchas

- Rep `email` in the database must be the real Microsoft 365 UPN — Graph keys off this for every read/write.
- Run `pnpm --filter @workspace/db run push` before first API start or seeding will fail loudly.
- HubSpot uses the **meetings** engagement object, not the gated "appointments" object.
- After changing `openapi.yaml`, run `pnpm --filter @workspace/api-spec run codegen`.
