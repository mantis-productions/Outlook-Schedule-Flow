---
    name: KitchenMart dispatcher calendar
    description: Conventions for the KitchenMart Outlook-overlay dispatcher calendar mockup (master + 10 rep tabs), before real Microsoft Graph / HubSpot integration begins.
    ---

    - Full slot status set is fixed by the client (9 statuses + empty): orange=Open/Available, light blue=Initial Appointment, green=Booked, dark gray=Day Off, red=Closed, dark blue=Holiday, dark red=Canceled, dark teal=Showroom, purple=At Vendor. Do not introduce other color meanings without asking.
    - Clicking any slot opens an Outlook-style "New Meeting" invite modal (calendar picker, title, recipients, date/time, location, notes, status dropdown, day time-slot panel, Save/Send) instead of cycling status directly — status is now only changed via the modal's dropdown.
    - Every filled slot must show: rep name, first 3 digits of zip code, 3-letter territory code.
    - UI target is an Outlook task pane add-in (embedded in Outlook desktop/web/mobile), with a Master tab (combined view across all 10 reps) plus one tab per rep.
    - Planned real architecture (not yet built): Microsoft Graph getSchedule for merged multi-rep free/busy, Graph event creation on click, flowing into HubSpot the same way existing meetings sync. Requires KitchenMart M365 tenant admin consent (delegated or app-only permissions) — user confirmed they have both M365 admin access and HubSpot API access.
    - Mockup lives at artifacts/mockup-sandbox/src/components/mockups/kitchenmart-calendar/OutlookOverlay.tsx — visual/interaction only, no live data.
    - Invite modal's Calendar dropdown actually reassigns the booking: saving recomputes the target rep/day/time key from draft.calendarId/date/startTime and moves the slot object there, deleting the old key if it changed. No conflict/double-booking check exists yet.
    - Real Graph/HubSpot data now backs the calendar. Custom multi-state statuses that a calendar API has no native field for can be encoded as a tag prefixed onto the event/record title and decoded on read, when the API only guarantees free/busy or a generic subject. "Open" (no event) must be modeled as absence of a record, not a special record type — clearing a slot means deleting, not writing.
    - When batching per-entity calls to an external API (e.g. one calendar per rep), isolate failures per entity inside the batch response handling so one bad/invalid mailbox degrades only that entity's data, not the whole request.
    - A resource an app depends on entirely (e.g. a directory table every calendar endpoint reads) should fail app startup loudly if it can't be reached/seeded, rather than logging and continuing — silent continuation just defers the same failure to the first real request.
    