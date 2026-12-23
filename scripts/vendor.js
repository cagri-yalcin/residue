// Puts pdf.js and the fonts from node_modules beside the page. Nothing is loaded from another server.
import { cpSync, mkdirSync, rmSync } from "node:fs";

const from = (path) => new URL(`../node_modules/${path}`, import.meta.url);
const to = (path) => new URL(`../site/vendor/${path}`, import.meta.url);
rmSync(to(""), { recursive: true, force: true });
mkdirSync(to(""), { recursive: true });
for (const [source, target] of [
  ["pdfjs-dist/legacy/build/pdf.min.mjs", "pdf.min.mjs"],
  ["pdfjs-dist/legacy/build/pdf.worker.min.mjs", "pdf.worker.min.mjs"],
  ["pdfjs-dist/LICENSE", "LICENSE-pdfjs.txt"],
  ["pdfjs-dist/cmaps", "cmaps"],
  ["@fontsource/courier-prime/files/courier-prime-latin-400-normal.woff2", "courier-prime.woff2"],
  ["@fontsource/courier-prime/files/courier-prime-latin-700-normal.woff2", "courier-prime-bold.woff2"],
  ["@fontsource/courier-prime/files/courier-prime-latin-ext-400-normal.woff2", "courier-prime-ext.woff2"],
  ["@fontsource/courier-prime/LICENSE", "LICENSE-courier-prime.txt"],
  ["@fontsource-variable/instrument-sans/files/instrument-sans-latin-wght-normal.woff2", "instrument-sans.woff2"],
  ["@fontsource-variable/instrument-sans/files/instrument-sans-latin-ext-wght-normal.woff2", "instrument-sans-ext.woff2"],
  ["@fontsource-variable/instrument-sans/LICENSE", "LICENSE-instrument-sans.txt"],
]) cpSync(from(source), to(target), { recursive: true });
