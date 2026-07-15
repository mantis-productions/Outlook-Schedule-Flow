import "./lib/load-env";
import app from "./app";
import { logger } from "./lib/logger";
import { seedRepsIfEmpty } from "./lib/seedReps";

const rawPort = process.env["PORT"];

if (!rawPort) {
  throw new Error(
    "PORT environment variable is required but was not provided.",
  );
}

const port = Number(rawPort);

if (Number.isNaN(port) || port <= 0) {
  throw new Error(`Invalid PORT value: "${rawPort}"`);
}

seedRepsIfEmpty()
  .then(() => {
    app.listen(port, (err) => {
      if (err) {
        logger.error({ err }, "Error listening on port");
        process.exit(1);
      }

      logger.info({ port }, "Server listening");
    });
  })
  .catch((err) => {
    // The rep directory backs every calendar endpoint (/reps, /schedule,
    // /events). If we can't reach or seed it — most commonly because the
    // `reps` table hasn't been provisioned yet via `pnpm --filter db push`
    // — fail loudly at startup instead of serving requests that will 500.
    logger.error(
      { err },
      "Failed to seed rep directory — is the `reps` table provisioned? Run `pnpm --filter db push`.",
    );
    process.exit(1);
  });
