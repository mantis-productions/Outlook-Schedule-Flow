---
    name: KitchenMart dispatcher calendar
    description: Conventions for the KitchenMart Outlook-overlay dispatcher calendar mockup (master + 10 rep tabs), before real Microsoft Graph / HubSpot integration begins.
    ---

    - Slot color coding is fixed by the client: ORANGE = open/available slot, LIGHT BLUE = initial appointment (booked first meeting). Do not introduce other color meanings without asking.
    - Every filled slot must show: rep name, first 3 digits of zip code, 3-letter territory code.
    - UI target is an Outlook task pane add-in (embedded in Outlook desktop/web/mobile), with a Master tab (combined view across all 10 reps) plus one tab per rep.
    - Planned real architecture (not yet built): Microsoft Graph getSchedule for merged multi-rep free/busy, Graph event creation on click, flowing into HubSpot the same way existing meetings sync. Requires KitchenMart M365 tenant admin consent (delegated or app-only permissions) — user confirmed they have both M365 admin access and HubSpot API access.
    - Mockup lives at artifacts/mockup-sandbox/src/components/mockups/kitchenmart-calendar/OutlookOverlay.tsx — visual/interaction only, no live data.
    