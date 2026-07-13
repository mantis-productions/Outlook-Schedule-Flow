import { db, repsTable } from "@workspace/db";
import { logger } from "./logger";

// Placeholder KitchenMart directory used only to seed a brand-new,
// empty database. The email column is what real Graph calls key off of
// — once the KitchenMart M365 admin gives us the real UPNs (and grants
// the connected scheduling mailbox delegate/full-access permission on
// each), fix these rows via the "Manage Reps" admin panel in the
// dispatcher calendar (PATCH /reps/:repId) rather than editing this file
// and redeploying.
const SEED_REPS: { name: string; email: string; territory: string; zipPrefix: string }[] = [
  { name: "Mike R.", email: "mike.reyes@kitchenmart.com", territory: "NWD", zipPrefix: "331" },
  { name: "Sarah L.", email: "sarah.lin@kitchenmart.com", territory: "SWD", zipPrefix: "332" },
  { name: "Dave C.", email: "dave.chen@kitchenmart.com", territory: "NED", zipPrefix: "333" },
  { name: "Jessica M.", email: "jessica.moore@kitchenmart.com", territory: "SED", zipPrefix: "334" },
  { name: "Tom H.", email: "tom.hayes@kitchenmart.com", territory: "CEN", zipPrefix: "335" },
  { name: "Rachel B.", email: "rachel.brooks@kitchenmart.com", territory: "NWD", zipPrefix: "331" },
  { name: "Kevin W.", email: "kevin.walsh@kitchenmart.com", territory: "SWD", zipPrefix: "332" },
  { name: "Amanda P.", email: "amanda.patel@kitchenmart.com", territory: "NED", zipPrefix: "333" },
  { name: "Brian S.", email: "brian.shaw@kitchenmart.com", territory: "SED", zipPrefix: "334" },
  { name: "John D.", email: "john.diaz@kitchenmart.com", territory: "CEN", zipPrefix: "335" },
];

export async function seedRepsIfEmpty(): Promise<void> {
  const existing = await db.select({ id: repsTable.id }).from(repsTable).limit(1);
  if (existing.length > 0) return;

  await db.insert(repsTable).values(SEED_REPS).onConflictDoNothing();
  logger.info({ count: SEED_REPS.length }, "Seeded placeholder rep directory — update emails to real KitchenMart UPNs before going live");
}
