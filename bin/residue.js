#!/usr/bin/env node
// residue FILE...   exit codes: 0 nothing left inside, 1 something is, 2 not all of it could be read
import { readFile, stat } from "node:fs/promises";
import { basename } from "node:path";
import { fileURLToPath } from "node:url";
import { Worker, isMainThread, parentPort, workerData } from "node:worker_threads";
import { read, verdict } from "../site/core/read.js";

const SECONDS = 90;
const MOST = 200 * 1024 * 1024;

if (isMainThread) process.exitCode = await main(process.argv.slice(2));
else {
  const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const maps = fileURLToPath(new URL("cmaps/", import.meta.resolve("pdfjs-dist/package.json")))
    .replaceAll("\\", "/"); // pdf.js wants its folders to end with this one, on Windows too
  const report = await read(new Uint8Array(await readFile(workerData)), basename(workerData), pdfjs, { cMapUrl: maps, cMapPacked: true });
  parentPort.postMessage({ report: { ...report }, verdict: verdict(report) });
}

async function main(args) {
  const json = args.includes("--json");
  const files = args.filter((a) => a !== "--json");
  if (!files.length || files.some((f) => f.startsWith("-"))) {
    console.error("usage: residue [--json] FILE...   Word, Excel, PowerPoint, PDF, JPEG, PNG, WebP");
    return 2;
  }
  const results = [];
  for (const file of files) results.push(await one(file));
  if (json) console.log(JSON.stringify(results, null, 2));
  else results.forEach(print);
  if (results.some((r) => r.verdict === "stop")) return 1;
  return results.some((r) => r.unread.length) ? 2 : 0;
}

/** Each file in a thread with limits of its own: a drawing of a million lines may not take everything. */
async function one(file) {
  const fail = (why) => ({ file, kind: "unknown", verdict: "unsure", findings: [], unread: [why] });
  try {
    const { size } = await stat(file);
    if (size > MOST) return fail("larger than 200 MB");
  } catch (error) {
    return fail(error.code === "ENOENT" ? "there is no such file" : error.message);
  }
  return new Promise((resolve) => {
    const worker = new Worker(new URL(import.meta.url), { workerData: file, resourceLimits: { maxOldGenerationSizeMb: 2048 }, stdout: true, stderr: true });
    const clock = setTimeout(() => { resolve(fail(`not read within ${SECONDS} seconds`)); worker.terminate(); }, SECONDS * 1000);
    worker.once("message", ({ report, verdict: word }) => {
      clearTimeout(clock);
      resolve({ file, kind: report.kind, verdict: word, findings: report.findings, unread: report.unread });
      worker.terminate();
    });
    worker.once("error", (error) => {
      clearTimeout(clock);
      resolve(fail(error.code === "ERR_WORKER_OUT_OF_MEMORY" ? "it needs too much memory" : error.message));
    });
  });
}

function print(result) {
  const words = { stop: "STILL INSIDE", unsure: "NOT ALL OF IT WAS READ", look: "only names and properties", clean: "nothing found" };
  console.log(`${plain(result.file)}: ${words[result.verdict]}`);
  for (const f of result.findings) {
    console.log(`  ${f.level === "content" ? "!" : "-"} ${f.title} (${plain(f.where)})`);
    for (const line of f.shown.slice(0, 5)) console.log(`      ${plain(line)}`);
    if (f.level === "content") console.log(`      > ${f.remove}`);
  }
  for (const text of result.unread) console.log(`  ? not read: ${plain(text)}`);
}

/** A file may not steer the terminal. */
function plain(text) {
  return text.replace(/[\p{Cc}\p{Cf}]/gu, "");
}
