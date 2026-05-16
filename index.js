// Microsoft Teams — one Daisy plugin, multiple operations selected
// by the `operation` input. The workflow author drops one node, picks
// the action from a dropdown, and fills the inputs that action needs.
//
// Wire it up:
//   1. Register an app in Azure AD (Microsoft Entra ID) → Add Graph
//      application permissions → Create a client secret. The exact
//      permission list is in the README.
//   2. Create a workspace `generic` config named "microsoft-teams"
//      with three keys: tenantId, clientId, clientSecret.
//   3. `docker compose -f docker-compose.yml -f docker-compose.plugins.yml \
//          --profile microsoft-teams up -d`
//      `npm run install-plugin -- --endpoint http://daisy-microsoft-teams:8080`

import { servePlugin } from "@daisy-workflow/plugin-sdk";
import fs from "node:fs";

import { loadTeamsAuth } from "./lib/client.js";
import { OPERATIONS }    from "./lib/actions.js";

const manifest = JSON.parse(
  fs.readFileSync(new URL("./manifest.json", import.meta.url), "utf8"),
);

servePlugin({
  manifest,
  async execute(input, ctx) {
    const { operation, config = "microsoft-teams" } = input || {};
    if (!operation) throw new Error("`operation` is required (see manifest enum for valid values)");

    const handler = OPERATIONS[operation];
    if (!handler) {
      throw new Error(
        `unknown operation "${operation}". Valid: ${Object.keys(OPERATIONS).join(", ")}`,
      );
    }

    // Resolve auth once per call. Token cache inside the client makes
    // repeated calls in the same execution cheap; this lookup is just
    // pulling fields out of ctx.config.
    const auth = loadTeamsAuth(ctx, config);

    const { status, result, url } = await handler(auth, input, ctx?.signal);

    return {
      ok:        true,
      operation,
      status,
      result,
      url,
    };
  },
  async readyz() { return true; },
});
