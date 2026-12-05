// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 jaingxyz
import { getAccessToken } from "../auth.js";
import { getMe } from "../graph.js";

async function main(): Promise<void> {
  // Force interactive flow if the keychain is missing or stale on the
  // scopes we need. Subsequent calls (incl. /me below) reuse the cached
  // token.
  await getAccessToken({ interactive: true });

  const me = await getMe();
  // Intentionally writes to stdout: this is a CLI script, not the MCP server.
  // eslint-disable-next-line no-console
  console.log(JSON.stringify(me, null, 2));
}

main().catch((err: unknown) => {
  const raw = err instanceof Error ? (err.stack ?? err.message) : String(err);
  const safe = raw.replace(/\r|\n/g, " ");
  console.error(`[whoami] error: ${safe}`);
  process.exit(1);
});
