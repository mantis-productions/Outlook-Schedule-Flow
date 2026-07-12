import { pgTable, text, serial, timestamp } from "drizzle-orm/pg-core";
import { createInsertSchema } from "drizzle-zod";
import { z } from "zod/v4";

// Field sales reps that dispatchers can book same-day home appointments for.
// Seeded on server startup (see artifacts/api-server/src/lib/seedReps.ts).
// `email` must be the rep's real Microsoft 365 mailbox (UPN) — it is used to
// read Outlook/Graph availability and to create calendar events on their
// behalf, so it must be kept in sync with the KitchenMart tenant's directory.
export const repsTable = pgTable("reps", {
  id: serial("id").primaryKey(),
  name: text("name").notNull(),
  email: text("email").notNull().unique(),
  territory: text("territory").notNull(),
  zipPrefix: text("zip_prefix").notNull(),
  createdAt: timestamp("created_at", { withTimezone: true })
    .notNull()
    .defaultNow(),
});

export const insertRepSchema = createInsertSchema(repsTable).omit({
  id: true,
  createdAt: true,
});
export type InsertRep = z.infer<typeof insertRepSchema>;
export type Rep = typeof repsTable.$inferSelect;
