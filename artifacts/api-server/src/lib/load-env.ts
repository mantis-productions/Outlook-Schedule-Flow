import { existsSync } from "node:fs";
import path from "node:path";

// Load the nearest `.env` for local development. Walks up from the current
// working directory so it works whether the server is started from the repo
// root or from this artifact's own directory (pnpm --filter sets cwd to the
// package dir). Real environment variables always win — Node's loadEnvFile
// does not override values already present in process.env — so hosted
// deploys (Replit, etc.) are unaffected.
//
// Imported for its side effect as the very first import in index.ts, before
// anything reads DATABASE_URL / PORT, since ES module imports run in order.
function loadNearestEnvFile(): void {
  let dir = process.cwd();
  // eslint-disable-next-line no-constant-condition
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
}

loadNearestEnvFile();
