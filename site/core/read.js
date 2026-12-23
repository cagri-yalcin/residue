// The one door: bytes and a name go in, a report comes out.
import { Report } from "./finding.js";
import { kindOfImage, readImage } from "./image.js";
import { readOffice } from "./office.js";
import { readPdf } from "./pdf.js";
import { Unreadable, Zip } from "./zip.js";

const OLD = { doc: "Word", xls: "Excel", ppt: "PowerPoint", docm: "", rtf: "RTF" };

export async function read(bytes, name, pdfjs, options) {
  const fail = (why, kind = "unknown file") => {
    const report = new Report(name, kind);
    report.unread.push(why);
    return report;
  };
  try {
    if (kindOfImage(bytes)) return readImage(bytes, name);
    const head = new TextDecoder("latin1").decode(bytes.subarray(0, 1024));
    if (head.includes("%PDF-")) return await readPdf(bytes, name, pdfjs, options);
    if (Zip.looksLike(bytes)) {
      const report = await readOffice(bytes, name);
      return report ?? fail("this archive is no Word, Excel or PowerPoint file");
    }
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf) {
      const end = name.split(".").at(-1).toLowerCase();
      return fail(OLD[end] ? `files of the old format .${end} are not read; save it as .${end}x and try again`
        : "an old Office file, or one with a password; save it anew without a password and try again", "old Office file");
    }
    return fail("only Word, Excel, PowerPoint, PDF, JPEG, PNG and WebP are read");
  } catch (error) {
    if (error instanceof Unreadable) return fail(error.message);
    return fail(`the file is damaged in a way this program did not expect (${error?.message ?? error})`);
  }
}

/** For people: is there something to do? Never "clean" when a part was not read. */
export function verdict(report) {
  const content = report.findings.filter((f) => f.level === "content").length;
  if (content) return "stop";
  if (report.unread.length) return "unsure";
  return report.findings.some((f) => f.level === "person") ? "look" : "clean";
}
