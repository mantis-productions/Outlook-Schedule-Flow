import { Router, type IRouter } from "express";
import { SearchHubspotContactsQueryParams } from "@workspace/api-zod";
import { searchContacts, listContactDeals, HubspotError } from "../lib/hubspot";

const router: IRouter = Router();

router.get("/hubspot/contacts", async (req, res): Promise<void> => {
  const parsed = SearchHubspotContactsQueryParams.safeParse(req.query);
  if (!parsed.success) {
    res.status(400).json({ error: parsed.error.message });
    return;
  }

  try {
    const contacts = await searchContacts(parsed.data.q);
    res.json(contacts);
  } catch (err) {
    if (err instanceof HubspotError) {
      req.log.error({ err }, "HubSpot contact search failed");
      res.status(502).json({ error: "Could not search HubSpot contacts." });
      return;
    }
    throw err;
  }
});

router.get("/hubspot/contacts/:contactId/deals", async (req, res): Promise<void> => {
  const contactId = Array.isArray(req.params.contactId) ? req.params.contactId[0] : req.params.contactId;

  try {
    const deals = await listContactDeals(contactId);
    res.json(deals);
  } catch (err) {
    if (err instanceof HubspotError) {
      req.log.error({ err }, "HubSpot deal lookup failed");
      res.status(502).json({ error: "Could not load deals for this contact." });
      return;
    }
    throw err;
  }
});

export default router;
