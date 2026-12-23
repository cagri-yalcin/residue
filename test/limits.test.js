// Damaged files, bombs, the command line, and what may never be called clean.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { readFileSync, readdirSync } from "node:fs";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { deflateRawSync } from "node:zlib";
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs";
import { read, verdict } from "../site/core/read.js";
import { parse } from "../site/core/xml.js";

const folder = new URL("./files/", import.meta.url);
const load = (name) => new Uint8Array(readFileSync(new URL(name, folder)));
const path = (name) => fileURLToPath(new URL(name, folder));

/** A zip archive with one member. */
function zip(name, text) {
  const packed = deflateRawSync(Buffer.from(text));
  const title = Buffer.from(name);
  const head = Buffer.alloc(30);
  head.writeUInt32LE(0x04034b50, 0); head.writeUInt16LE(8, 8); head.writeUInt32LE(packed.length, 18); head.writeUInt16LE(title.length, 26);
  const entry = Buffer.alloc(46);
  entry.writeUInt32LE(0x02014b50, 0); entry.writeUInt16LE(8, 10); entry.writeUInt32LE(packed.length, 20); entry.writeUInt16LE(title.length, 28);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(1, 8); end.writeUInt16LE(1, 10); end.writeUInt32LE(46 + title.length, 12);
  end.writeUInt32LE(30 + title.length + packed.length, 16);
  return new Uint8Array(Buffer.concat([head, title, packed, entry, title, end]));
}

test("a file that was cut off is never called clean, and never surprises", async () => {
  for (const name of readdirSync(folder).filter((n) => /clean\.(docx|xlsx|pptx|jpg|png)$/.test(n))) {
    const whole = load(name);
    for (let part = 1; part < 10; part += 1) {
      const report = await read(whole.slice(0, Math.floor((whole.length * part) / 10)), name, pdfjs);
      assert.equal(verdict(report), "unsure", `${name} at ${part}/10`);
      assert.ok(!report.unread.join().includes("did not expect"), `${name}: ${report.unread}`);
    }
  }
});

test("a damaged PDF ends in a report", async () => {
  for (const name of ["pdf-box.left.pdf", "pdf-earlier.left.pdf", "pdf-white-word.left.pdf"]) {
    const whole = load(name);
    for (let i = 0; i < 40; i += 1) {
      const broken = whole.slice();
      for (let k = 0; k < 20; k += 1) broken[(i * 7919 + k * 104729) % broken.length] = (i * 31 + k * 17) & 255;
      assert.ok((await read(broken, name, pdfjs)).kind);
    }
  }
});

test("small files that become large are refused", async () => {
  for (const text of [`<a>${"<b/>".repeat(3_100_000)}</a>`, `<a>${" ".repeat(45 * 1024 * 1024)}</a>`]) {
    const report = await read(zip("word/document.xml", text), "bomb.docx", null);
    assert.equal(verdict(report), "unsure");
    assert.match(report.unread[0], /large/);
  }
});

test("XML knows no files and no entities of its own", () => {
  const tree = parse('<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]><a>&x; &amp;lt; &#65;</a>');
  assert.equal(tree.first("a").text, "&x; &lt; A");
});

test("other files are named, not judged", async () => {
  for (const [bytes, name] of [[new TextEncoder().encode("hello"), "a.txt"], [new Uint8Array(0), "empty.docx"],
    [new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]), "old.doc"], [zip("readme.txt", "x"), "a.zip"]]) {
    const report = await read(bytes, name, pdfjs);
    assert.equal(verdict(report), "unsure", name);
  }
});

test("an unknown part is named", async () => {
  const report = await read(zip("word/document.xml", "<w:document/>"), "a.docx", null);
  assert.equal(verdict(report), "clean");
  assert.deepEqual((await read(load("scan.pdf"), "scan.pdf", pdfjs)).findings.map((f) => f.level), ["trace"]);
});

test("the command line", () => {
  const run = (...args) => spawnSync(process.execPath, [fileURLToPath(new URL("../bin/residue.js", import.meta.url)), ...args], { encoding: "utf8" });
  assert.equal(run(path("pdf-box.clean.pdf")).status, 0);
  const bad = run(path("pdf-box.left.pdf"), path("pdf-box.clean.pdf"));
  assert.equal(bad.status, 1);
  assert.match(bad.stdout, /SECRET Ada Kaya/);
  assert.equal(run(path("manifest.json")).status, 2);
  assert.equal(run("no-such-file.pdf").status, 2);
  assert.equal(run().status, 2);
  assert.equal(JSON.parse(run("--json", path("word-deleted.left.docx")).stdout)[0].verdict, "stop");
});
