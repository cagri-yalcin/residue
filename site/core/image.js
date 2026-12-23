// Photos and pictures: place, camera, names, an older preview, and what stands behind the end.
import { Report } from "./finding.js";

const TAGS = {
  0x010e: "description", 0x010f: "maker", 0x0110: "model", 0x0131: "software", 0x0132: "changed",
  0x013b: "artist", 0x8298: "copyright", 0x9003: "taken", 0x9286: "comment", 0xa430: "owner",
  0xa431: "serial number", 0xa435: "lens serial number", 0x9c9b: "title", 0x9c9c: "comment",
  0x9c9d: "author", 0x9c9e: "keywords", 0x9c9f: "subject",
};
const SIZE = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8];

export function kindOfImage(b) {
  if (b[0] === 0xff && b[1] === 0xd8) return "jpeg";
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e) return "png";
  if (ascii(b, 0, 4) === "RIFF" && ascii(b, 8, 4) === "WEBP") return "webp";
  return null;
}

const ascii = (b, at, n) => String.fromCharCode(...b.subarray(at, at + n));
const utf8 = (b) => new TextDecoder().decode(b);

export function readImage(bytes, name) {
  const kind = kindOfImage(bytes);
  const report = new Report(name, { jpeg: "photo", png: "picture", webp: "picture" }[kind]);
  const parts = { jpeg, png, webp }[kind](bytes);
  if (parts.broken) report.unread.push("the picture ends before it should; the rest was not read");
  for (const block of parts.exif) exif(block, report, parts.size);
  for (const block of parts.xmp) xmp(utf8(block), report);
  for (const [key, text] of parts.texts) {
    report.add(/prompt|parameters|workflow/i.test(key) ? "content" : "person",
      /prompt|parameters|workflow/i.test(key) ? "The instructions for the picture generator" : "A note inside the picture",
      key, text, "Save it again without metadata.");
  }
  if (parts.behind > 16) {
    const rest = bytes.subarray(bytes.length - parts.behind);
    // Motion photos keep a film there; some old tools left the uncropped picture.
    const film = ascii(rest, 4, 4) === "ftyp" || utf8(rest.subarray(0, 4096)).includes("ftyp");
    report.add("content", film ? "A film behind the photo" : "Data behind the end of the picture",
      "after the last byte that is shown", `${parts.behind.toLocaleString("en")} bytes`,
      film ? "Export the still picture; turn off motion photos." : "Open the picture and save it as a new file.");
  }
  return report.sort();
}

function jpeg(b) {
  const out = { exif: [], xmp: [], texts: [], behind: 0, size: null, broken: false };
  let at = 2;
  while (at + 4 <= b.length) {
    if (b[at] !== 0xff) break;
    const marker = b[at + 1];
    if (marker === 0xff) { at += 1; continue; }
    if (marker === 0xd9) break;
    const length = (b[at + 2] << 8) | b[at + 3];
    const body = b.subarray(at + 4, at + 2 + length);
    if (marker === 0xe1 && ascii(body, 0, 4) === "Exif") out.exif.push(body.subarray(6));
    if (marker === 0xe1 && ascii(body, 0, 5) === "http:") {
      out.xmp.push(body.subarray(body.indexOf(0) + 1));
    }
    if (marker === 0xfe) out.texts.push(["comment", utf8(body)]);
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      out.size = [(body[3] << 8) | body[4], (body[1] << 8) | body[2]];
    }
    at += 2 + length;
    if (marker === 0xda) {
      while (at + 1 < b.length && !(b[at] === 0xff && b[at + 1] !== 0 && !(b[at + 1] >= 0xd0 && b[at + 1] <= 0xd7))) at += 1;
    }
  }
  if (b[at] === 0xff && b[at + 1] === 0xd9) out.behind = b.length - at - 2;
  else out.broken = true;
  return out;
}

function png(b) {
  const out = { exif: [], xmp: [], texts: [], behind: 0, size: null, broken: true };
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let at = 8;
  while (at + 12 <= b.length) {
    const length = view.getUint32(at);
    const type = ascii(b, at + 4, 4);
    const body = b.subarray(at + 8, at + 8 + length);
    if (type === "IHDR") out.size = [view.getUint32(at + 8), view.getUint32(at + 12)];
    if (type === "eXIf") out.exif.push(body);
    if (type === "tEXt" || type === "iTXt" || type === "zTXt") {
      const end = body.indexOf(0);
      const key = utf8(body.subarray(0, end));
      let value = body.subarray(end + 1);
      let packed = type === "zTXt";
      if (type === "iTXt") {
        packed = value[0] === 1;
        value = value.subarray(value.indexOf(0, value.indexOf(0, 2) + 1) + 1);
      }
      if (key === "XML:com.adobe.xmp") out.xmp.push(value);
      else if (!/^(Software|date:|Creation Time)/i.test(key)) {
        out.texts.push([key, packed ? "(packed text)" : utf8(value)]);
      }
    }
    at += 12 + length;
    if (type === "IEND") {
      out.behind = b.length - at;
      out.broken = false;
      break;
    }
  }
  return out;
}

function webp(b) {
  const out = { exif: [], xmp: [], texts: [], behind: 0, size: null, broken: false };
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const end = 8 + view.getUint32(4, true);
  let at = 12;
  while (at + 8 <= Math.min(end, b.length)) {
    const type = ascii(b, at, 4);
    const length = view.getUint32(at + 4, true);
    const body = b.subarray(at + 8, at + 8 + length);
    if (type === "EXIF") out.exif.push(ascii(body, 0, 4) === "Exif" ? body.subarray(6) : body);
    if (type === "XMP ") out.xmp.push(body);
    at += 8 + length + (length & 1);
  }
  if (end > b.length) out.broken = true;
  else out.behind = b.length - end - (end & 1);
  return out;
}

function exif(block, report, size) {
  const view = new DataView(block.buffer, block.byteOffset, block.byteLength);
  const little = ascii(block, 0, 2) === "II";
  const u16 = (at) => view.getUint16(at, little);
  const u32 = (at) => view.getUint32(at, little);
  const seen = new Set();

  function table(at) {
    const values = new Map();
    if (!at || at + 2 > block.length || seen.has(at)) return [values, 0];
    seen.add(at);
    const count = u16(at);
    for (let i = 0; i < count && at + 14 + i * 12 <= block.length; i += 1) {
      const entry = at + 2 + i * 12;
      const type = u16(entry + 2);
      const n = u32(entry + 4);
      const length = (SIZE[type] ?? 1) * n;
      const start = length > 4 ? u32(entry + 8) : entry + 8;
      if (start + length > block.length) continue;
      values.set(u16(entry), { type, n, start, bytes: block.subarray(start, start + length) });
    }
    const next = at + 2 + count * 12;
    return [values, next + 4 <= block.length ? u32(next) : 0];
  }
  const number = (v, i = 0) => {
    if (v.type === 5 || v.type === 10) return u32(v.start + i * 8) / (u32(v.start + i * 8 + 4) || 1);
    return v.type === 3 ? u16(v.start + i * 2) : u32(v.start + i * 4);
  };
  const words = (tag, v) => {
    if (tag >= 0x9c9b && tag <= 0x9c9f) return new TextDecoder("utf-16le").decode(v.bytes);
    if (tag === 0x9286) return utf8(v.bytes.subarray(8));
    return utf8(v.bytes);
  };

  try {
    const [main, next] = table(u32(4));
    const [camera] = table(main.has(0x8769) ? number(main.get(0x8769)) : 0);
    const [gps] = table(main.has(0x8825) ? number(main.get(0x8825)) : 0);
    if (gps.has(2) && gps.has(4)) {
      const degrees = (tag) => number(gps.get(tag)) + number(gps.get(tag), 1) / 60 + number(gps.get(tag), 2) / 3600;
      const sign = (tag, minus) => (gps.has(tag) && ascii(gps.get(tag).bytes, 0, 1) === minus ? -1 : 1);
      const place = [sign(1, "S") * degrees(2), sign(3, "W") * degrees(4)];
      if (place.some((n) => n !== 0) && place.every(Number.isFinite)) {
        report.add("content", "The place where the photo was taken", "GPS",
          `${place[0].toFixed(5)}, ${place[1].toFixed(5)}`,
          "Share it without the location, or save it again without metadata.");
      }
    }
    const all = new Map([...main, ...camera]);
    const lines = (names) => [...all].filter(([tag]) => names.includes(TAGS[tag]))
      .map(([tag, v]) => [TAGS[tag], words(tag, v).replace(/\0/g, "").trim()])
      .filter(([, text]) => text).map(([key, text]) => `${key}: ${text}`);
    const who = lines(["artist", "owner", "author", "serial number", "lens serial number", "copyright",
      "description", "title", "comment", "keywords", "subject"]);
    if (who.length) report.add("person", "Names and numbers of the camera", "EXIF", who, "Save it again without metadata.");
    const how = lines(["maker", "model", "software", "taken", "changed"]);
    if (how.length) report.add("trace", "Camera and time", "EXIF", how, "Save it again without metadata.");

    const [small] = table(next);
    if (small.has(0x0201) && small.has(0x0202) && size) {
      const start = number(small.get(0x0201));
      const preview = block.subarray(start, start + number(small.get(0x0202)));
      const old = kindOfImage(preview) === "jpeg" ? jpeg(preview).size : null;
      const turned = (a, b) => Math.abs(a[0] / a[1] - b[0] / b[1]) / (b[0] / b[1]) > 0.1;
      if (old && turned(old, size) && turned([old[1], old[0]], size)) {
        report.add("content", "A small preview of the picture before it was cropped", "EXIF",
          `the preview is ${old.join(" × ")}, the picture ${size.join(" × ")}`, "Save it again without metadata.");
      }
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    report.unread.push("a part of the EXIF data is damaged");
  }
}

function xmp(text, report) {
  const found = [];
  for (const [what, pattern] of [
    ["creator", /<dc:creator>([\s\S]*?)<\/dc:creator>/], ["title", /<dc:title>([\s\S]*?)<\/dc:title>/],
    ["description", /<dc:description>([\s\S]*?)<\/dc:description>/],
    ["person", /PersonDisplayName(?:="|>)([^"<]+)/], ["made from", /(?:stRef:filePath|photoshop:ICCProfile__)(?:="|>)([^"<]+)/],
  ]) {
    const value = pattern.exec(text)?.[1].replace(/<[^>]+>/g, " ").trim();
    if (value) found.push(`${what}: ${value}`);
  }
  if (found.length) report.add("person", "Names in the description of the picture", "XMP", found, "Save it again without metadata.");
}
