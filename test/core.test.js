// Every file with something left in it, and its clean twin.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { describe, test } from "node:test";
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs";
import { read, verdict } from "../site/core/read.js";

const folder = new URL("./files/", import.meta.url);
export const load = (name) => new Uint8Array(readFileSync(new URL(name, folder)));
const manifest = JSON.parse(readFileSync(new URL("manifest.json", folder), "utf8"));

describe("files made by real programs", () => {
  for (const { file, title, secret, left } of manifest) {
    test(file, async () => {
      const report = await read(load(file), file, pdfjs);
      assert.deepEqual(report.unread, []);
      const content = report.findings.filter((f) => f.level === "content");
      if (!left) {
        assert.deepEqual(content, [], "a clean file");
        assert.notEqual(verdict(report), "stop");
        return;
      }
      const found = report.findings.filter((f) => f.title.includes(title) && f.shown.join("\n").includes(secret));
      assert.ok(found.length, JSON.stringify(report.findings, null, 1));
      for (const f of report.findings) assert.ok(f.remove && f.where && f.shown.length, f.title);
    });
  }
});
