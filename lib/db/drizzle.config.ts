import { defineConfig } from "drizzle-kit";
import { existsSync } from "node:fs";
import path from "path";

// Load a local `.env` (walking up from cwd) so `pnpm --filter @workspace/db
// run push` picks up DATABASE_URL during local development. Real env vars are
// not overridden, so hosted environments are unaffected.
(() => {
  let dir = process.cwd();
  while (true) {
    const candidate = path.join(dir, ".env");
    if (existsSync(candidate)) {
      process.loadEnvFile(candidate);
      return;
    }
    const parent = path.dirname(dir);
    if (parent === dir) return;
    dir = parent;
  }
})();

if (!process.env.DATABASE_URL) {
  throw new Error("DATABASE_URL, ensure the database is provisioned");
}

export default defineConfig({
  schema: path.join(__dirname, "./src/schema/index.ts"),
  dialect: "postgresql",
  dbCredentials: {
    url: process.env.DATABASE_URL,
  },
});
