// SPDX-License-Identifier: AGPL-3.0-or-later
// Copyright (C) 2026 jaingxyz
import { describe, it, expect } from "vitest";
import { dirname, resolve } from "node:path";
import fc from "fast-check";
import {
  assertGraphCursor,
  formatRecipient,
  htmlToText,
} from "../src/tools/read.js";
import { sanitizeFilename } from "../src/tools/attachments.js";
import { formatEmail } from "../src/tools/calendar.js";

describe("property-based fuzzing (fast-check)", () => {
  it("sanitizeFilename always stays confined inside destDir when resolved", () => {
    const destDir = resolve("/tmp/mcp-download-jail");
    fc.assert(
      fc.property(fc.string(), (rawName) => {
        const safe = sanitizeFilename(rawName);
        expect(safe.length).toBeGreaterThan(0);
        expect(safe).not.toMatch(/[/\\]/);
        // eslint-disable-next-line no-control-regex
        expect(safe).not.toMatch(/[\x00-\x1f\x7f]/);
        const fullPath = resolve(destDir, safe);
        expect(dirname(fullPath)).toBe(destDir);
      }),
      { numRuns: 300 },
    );
  });

  it("htmlToText strips script/style payloads and never throws on arbitrary HTML", () => {
    fc.assert(
      fc.property(fc.string(), (s) => {
        const wrapped = `<div><script>__SECRET_SCRIPT_TOKEN__</script><style>__SECRET_STYLE_TOKEN__</style>${s}</div>`;
        const out = htmlToText(wrapped);
        expect(typeof out).toBe("string");
        if (!s.includes("__SECRET_SCRIPT_TOKEN__")) {
          expect(out).not.toContain("__SECRET_SCRIPT_TOKEN__");
        }
        if (!s.includes("__SECRET_STYLE_TOKEN__")) {
          expect(out).not.toContain("__SECRET_STYLE_TOKEN__");
        }
      }),
      { numRuns: 200 },
    );
  });

  it("htmlToText never double-unescapes encoded entities", () => {
    fc.assert(
      fc.property(fc.string(), (s) => {
        const encodedOnce = s.replace(/&/g, "&amp;").replace(/</g, "&lt;");
        const encodedTwice = encodedOnce
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;");
        // Double-encoded "<" (&amp;lt;) must remain "&lt;" after one decode pass.
        if (s.includes("<") && !s.includes("\n")) {
          expect(htmlToText(encodedTwice)).toContain("&lt;");
        }
      }),
      { numRuns: 200 },
    );
  });

  it("assertGraphCursor accepts only https Microsoft Graph hosts", () => {
    const validHosts = [
      "graph.microsoft.com",
      "graph.microsoft.us",
      "dod-graph.microsoft.us",
      "graph.microsoft.de",
      "microsoftgraph.chinacloudapi.cn",
    ];
    fc.assert(
      fc.property(fc.webUrl(), (urlStr) => {
        const parsed = new URL(urlStr);
        const isAllowed =
          parsed.protocol === "https:" &&
          validHosts.includes(parsed.host.toLowerCase());
        if (isAllowed) {
          expect(assertGraphCursor(urlStr)).toBe(urlStr);
        } else {
          expect(() => assertGraphCursor(urlStr)).toThrow(
            /Invalid pagination cursor/,
          );
        }
      }),
      { numRuns: 200 },
    );
  });

  it("formatRecipient and formatEmail handle arbitrary strings safely", () => {
    fc.assert(
      fc.property(
        fc.option(fc.string(), { nil: undefined }),
        fc.option(fc.string(), { nil: undefined }),
        (name, address) => {
          const r = formatRecipient({ emailAddress: { name, address } });
          const e = formatEmail({ name, address });
          expect(r).toBe(e);
        },
      ),
      { numRuns: 200 },
    );
  });
});
