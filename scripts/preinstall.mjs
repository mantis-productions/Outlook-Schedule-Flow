// Cross-platform preinstall guard (runs on Windows/macOS/Linux without a
// Unix shell). Uses only Node built-ins since it executes before any
// dependency is installed. Replaces the previous `sh -c '...'` invocation,
// which failed on Windows where `sh` is unavailable.
import { rmSync } from "node:fs";

// Keep pnpm as the single source of truth for the lockfile.
for (const stray of ["package-lock.json", "yarn.lock"]) {
  rmSync(stray, { force: true });
}

const userAgent = process.env.npm_config_user_agent ?? "";
if (!userAgent.startsWith("pnpm/")) {
  console.error("Use pnpm instead (e.g. `pnpm install`).");
  process.exit(1);
}
