---
name: Orval/OpenAPI codegen gotchas
description: Reusable pitfalls when generating Zod validators and TS types from openapi.yaml via orval in this monorepo.
---

- Orval names every generated Zod validator after the operation, not the referenced component schema (`<OperationIdPascal>Body`/`Response`/`Params`/`QueryParams`) — importing the component schema name (e.g. `EventInput`) works for the TS type but not the runtime validator.
- An operation that combines a path param with a query param makes orval emit a Zod object also named `<OperationIdPascal>Params`, colliding with the generated TS type of the same name. Prefer a single opaque path token over path+query on the same operation to avoid this.
- `orval.config.ts`'s zod `coerce.query`/`coerce.param` lists need `'date'` included, or any `format: date-time` query/path param becomes a non-coercing `zod.date()` that rejects plain ISO strings (e.g. from `URLSearchParams`).
- Giving a string schema property `format: email` in openapi.yaml makes orval emit `zod.email()`, a zod v4 top-level API — this breaks the build if the workspace's `zod` catalog version is v3 (`zod.email` doesn't exist on v3's default export). Drop `format: email` and validate email shape manually in the route handler instead, until the workspace zod version is v4.
