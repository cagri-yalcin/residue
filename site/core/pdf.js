// PDF files. Reading the format itself is the work of pdf.js (Mozilla); this module asks what a
// reader does not see: text under boxes, in the colour of the paper, beside the page, in layers
// that are switched off, and in earlier versions of the file that are still in it.
import { Report } from "./finding.js";
import { kindOfImage, readImage } from "./image.js";

const PAGES = 300;
/** A page that takes longer is named as not read. Some drawings hold millions of lines. */
const PATIENCE = 20_000;
const IDENTITY = [1, 0, 0, 1, 0, 0];
const NOWHERE = [0, 0, 0, 0];

export async function readPdf(bytes, name, pdfjs, options = {}) {
  const report = new Report(name, "PDF");
  let doc;
  try {
    doc = await open(bytes, pdfjs, options);
  } catch (error) {
    report.unread.push(error?.name === "PasswordException" ? "the file has a password; save it without one and try again"
      : "the PDF is damaged");
    return report;
  }
  const lines = [];
  const found = { covered: [], pale: [], layer: [], outside: [], silent: [], comments: [], fields: [] };
  /** Where on which page, for a picture of it and for the tests. */
  report.spots = [];
  const authors = new Set();
  const layers = await doc.getOptionalContentConfig().catch(() => null);
  for (let n = 1; n <= Math.min(doc.numPages, PAGES); n += 1) {
    let page;
    let operations;
    let items;
    let notes;
    try {
      page = await doc.getPage(n);
      operations = await soon(page.getOperatorList({ annotationMode: pdfjs.AnnotationMode.ENABLE }));
      ({ items } = await page.getTextContent());
      notes = await page.getAnnotations({ intent: "display" });
    } catch (error) {
      report.unread.push(`page ${n}${error instanceof Late ? ", which takes too long" : ""}`);
      if (error instanceof Late) {
        await doc.loadingTask?.destroy?.();
        return report.sort();
      }
      continue;
    }
    lines.push(...items.map((item) => item.str.trim()).filter(Boolean));
    const spots = look(operations, pdfjs.OPS, page, layers, boxes(notes));
    // What the reader sees elsewhere on the page is no secret: a shadow, a title that is painted twice.
    const seen = bare(spots.filter((s) => !s.kind).map((s) => s.text).join(""));
    for (const spot of spots) {
      if (!spot.kind || !bare(spot.text) || (spot.kind !== "silent" && seen.includes(bare(spot.text)))) continue;
      found[spot.kind].push(`page ${n}: ${spot.text.trim()}`);
      report.spots.push({ page: n, ...spot });
    }
    for (const note of notes) {
      const text = note.contentsObj?.str?.trim();
      if (note.subtype === "Widget") {
        const value = [note.fieldValue].flat().filter((v) => typeof v === "string" && v.trim() && v !== "Off").join(", ");
        if (value && (note.annotationFlags & 2 || note.hidden)) found.fields.push(`page ${n}, ${note.fieldName}: ${value}`);
      } else if (text && note.subtype !== "Link") {
        const who = note.titleObj?.str;
        found.comments.push(`page ${n}: ${text}${who ? `  (${who})` : ""}`);
      }
      if (note.titleObj?.str && note.subtype !== "Widget") authors.add(note.titleObj.str);
    }
    page.cleanup();
  }
  if (doc.numPages > PAGES) report.unread.push(`pages ${PAGES + 1} to ${doc.numPages}`);
  for (const [kind, title, where, remove] of [
    ["covered", "Text under a box or a picture", "on the page", "A box hides nothing in a PDF. Use a tool that redacts, and look again."],
    ["pale", "Text in the colour of what is behind it", "on the page", "Remove it in the document the PDF was made from."],
    ["outside", "Text beside the visible page", "cut off when the page was cropped", "Print the page into a new PDF."],
    ["layer", "Text in a layer that is switched off", "layers", "Remove the layer and save anew."],
    ["fields", "Hidden form fields that are filled in", "form", "Print it into a new PDF."],
    ["comments", "Comments", "notes on the page", "Delete the comments, or print it into a new PDF."],
  ]) {
    if (found[kind].length) report.add("content", title, where, found[kind], remove);
  }
  if (found.silent.length) {
    report.add("trace", "An invisible layer of text, as text recognition leaves it", "behind the scan", found.silent,
      "Normal for a scan. If something in the picture was blacked out, its words may still be here: read them.");
  }
  if (authors.size) report.add("person", "Who wrote the comments", "notes on the page", [...authors], "Delete the comments.");
  await earlier(bytes, lines, pdfjs, options, report);
  const files = await doc.getAttachments().then((m) => [...(m ?? new Map()).values()], () => {
    report.unread.push("the list of attached files");
    return [];
  });
  if (files.length) {
    report.add("content", "Files attached to the PDF", "attachments",
      files.map((f) => (f.description ? `${f.filename}: ${f.description}` : f.filename)), "Delete the attachments.");
  }
  await names(doc, report);
  photos(bytes, report);
  await doc.loadingTask?.destroy?.();
  return report.sort();
}

class Late extends Error {}

function soon(promise) {
  let clock;
  const late = new Promise((_, reject) => {
    clock = setTimeout(() => reject(new Late()), PATIENCE);
  });
  return Promise.race([promise, late]).finally(() => clearTimeout(clock));
}

/** Letters and digits only: programs cut words into pieces in different ways. */
const bare = (text) => text.normalize("NFKC").replace(/[^\p{L}\p{N}]/gu, "");

function open(bytes, pdfjs, options) {
  // pdf.js takes the memory away with it, so it gets a copy.
  return pdfjs.getDocument({ ...options, data: bytes.slice(), verbosity: 0, isEvalSupported: false, disableFontFace: true, useSystemFonts: false,
    // Pictures as numbers, because it matters whether one can be seen through.
    // A larger one is left out, and then counts as something that may hide nothing.
    isOffscreenCanvasSupported: false, isImageDecoderSupported: false, maxImageSize: 30_000_000 }).promise;
}

async function textOf(page) {
  return (await page.getTextContent()).items.map((item) => item.str.trim()).filter(Boolean);
}

// ---- the page as it is painted ----------------------------------------------------

const times = (m, n) => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];
const put = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];

function area(matrix, [x0, y0, x1, y1]) {
  const corners = [[x0, y0], [x1, y0], [x0, y1], [x1, y1]].map(([x, y]) => put(matrix, x, y));
  const xs = corners.map((c) => c[0]);
  const ys = corners.map((c) => c[1]);
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}
const inside = ([x0, y0, x1, y1], [x, y]) => x > x0 && x < x1 && y > y0 && y < y1;

/** Places somebody marked to be blacked out, without ever doing it. */
function boxes(notes) {
  return notes.filter((n) => n.subtype === "Redact").map((n) => n.rect);
}

function look({ fnArray, argsArray }, OPS, page, layers, late) {
  const fills = new Set([OPS.fill, OPS.eoFill, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke]);
  const state = { matrix: IDENTITY, colour: "#000000", alpha: 1, blend: false, size: 0, spacing: 0, words: 0, stretch: 1,
    leading: 0, rise: 0, mode: 0, clip: null, mask: false, upright: false, window: false };
  let now = { ...state };
  const stack = [];
  let text = IDENTITY;
  let line = IDENTITY;
  const glyphs = [];
  const covers = [];
  const marks = [];
  let clipping = false;

  const show = (items) => {
    const start = glyphs.length;
    for (const item of items) {
      if (typeof item === "number") {
        text = times(text, [1, 0, 0, 1, (-item / 1000) * now.size * now.stretch, 0]);
        continue;
      }
      if (!item) continue;
      const wide = (item.width / 1000) * now.size;
      const whole = times(now.matrix, text);
      glyphs.push({
        text: item.unicode, at: put(whole, wide / 2, now.rise + now.size * 0.3), order: covers.length,
        // Bottom, middle and top of a small letter: a line that crosses it out covers only one of them.
        points: [0.05, 0.25, 0.45].map((h) => put(whole, wide / 2, now.rise + now.size * h)), colour: now.colour,
        mode: now.mode, alpha: now.alpha, layer: marks.some((m) => m), run: start, high: now.size * Math.hypot(whole[2], whole[3]),
        clipped: now.clip && !inside(now.clip, put(whole, wide / 2, now.rise + now.size * 0.3)), upright: now.upright, masked: now.mask,
      });
      const step = (wide + now.spacing + (item.isSpace ? now.words : 0)) * now.stretch;
      text = times(text, [1, 0, 0, 1, step, 0]);
    }
  };
  const cover = (box, colour) => {
    const seen = common(now.clip, box);
    if (seen) covers.push({ box: seen, colour: now.window ? "shape" : colour });
  };
  const move = (x, y) => {
    line = times(line, [1, 0, 0, 1, x, y]);
    text = line;
  };

  fnArray.forEach((fn, i) => {
    const args = argsArray[i] ?? [];
    switch (fn) {
      case OPS.save: stack.push(now); now = { ...now }; break;
      case OPS.restore: now = stack.pop() ?? now; break;
      case OPS.transform: now.matrix = times(now.matrix, args); break;
      case OPS.paintFormXObjectBegin:
        stack.push(now);
        now = { ...now, matrix: args[0] ? times(now.matrix, args[0]) : now.matrix };
        if (args[1]) now.clip = common(now.clip, area(now.matrix, args[1])) ?? NOWHERE; // its edge cuts
        break;
      case OPS.paintFormXObjectEnd: now = stack.pop() ?? now; break;
      case OPS.beginAnnotation: // a box drawn as a comment is painted after the page
        stack.push(now);
        now = { ...state, matrix: times(args[2] ?? IDENTITY, args[3] ?? IDENTITY), clip: args[1] ? area(IDENTITY, args[1]) : null };
        break;
      case OPS.endAnnotation: now = stack.pop() ?? now; break;
      case OPS.setGState:
        for (const [key, value] of args[0]) {
          if (key === "ca") now.alpha = value;
          if (key === "BM") now.blend = !["source-over", "Normal"].includes(value);
          if (key === "Font") [, now.size] = value;
          if (key === "SMask") now.mask = Boolean(value);
        }
        break;
      case OPS.setFillRGBColor: [now.colour] = args; break;
      case OPS.setFillTransparent: now.colour = null; break;
      case OPS.setFillColorN: now.colour = "pattern"; break;
      case OPS.beginText: text = line = IDENTITY; break;
      case OPS.setFont:
        [, now.size] = args;
        now.upright = !ordinary(page, args[0]);
        break;
      case OPS.clip: case OPS.eoClip: clipping = true; break;
      case OPS.setCharSpacing: [now.spacing] = args; break;
      case OPS.setWordSpacing: [now.words] = args; break;
      case OPS.setHScale: now.stretch = args[0] / 100; break;
      case OPS.setLeading: now.leading = Math.abs(args[0]); break;
      case OPS.setTextRise: [now.rise] = args; break;
      case OPS.setTextRenderingMode: [now.mode] = args; break;
      case OPS.endText: now.window ||= now.mode > 3; break;
      case OPS.setTextMatrix: text = line = [...(args.length === 1 ? args[0] : args)]; break;
      case OPS.moveText: move(args[0], args[1]); break;
      case OPS.setLeadingMoveText: now.leading = Math.abs(args[1]); move(args[0], args[1]); break;
      case OPS.nextLine: move(0, -now.leading); break;
      case OPS.showText: show(args[0]); break;
      case OPS.beginMarkedContentProps: marks.push(args[0] === "OC" && !visible(layers, args[1])); break;
      case OPS.beginMarkedContent: marks.push(false); break;
      case OPS.endMarkedContent: marks.pop(); break;
      case OPS.constructPath:
        if (args[2] && !marks.some((m) => m)) {
          const boxes_ = rectangles(args[1]);
          const solid = fills.has(args[0]) && now.colour && now.colour !== "pattern" && now.alpha > 0.95 && !now.blend && !now.mask;
          if (solid && boxes_) for (const box of boxes_) cover(area(now.matrix, box), now.colour);
          // Some other shape: what is written on it may be readable or not. It hides nothing for sure.
          else if (args[0] !== OPS.endPath) cover(area(now.matrix, args[2]), "shape");
        }
        if (clipping) {
          if (args[2]) now.clip = common(now.clip, area(now.matrix, args[2])) ?? NOWHERE;
          clipping = false;
        }
        break;
      case OPS.paintImageMaskXObject: case OPS.paintImageMaskXObjectGroup: case OPS.paintSolidColorImageMask:
        cover(area(now.matrix, [0, 0, 1, 1]), "shape"); break;
      case OPS.shadingFill: cover(now.clip ?? [-1e9, -1e9, 1e9, 1e9], "shape"); break;
      case OPS.paintImageXObject: case OPS.paintInlineImageXObject: case OPS.paintJpegXObject:
        cover(area(now.matrix, [0, 0, 1, 1]), now.alpha > 0.95 && !now.blend && !now.mask && solidPicture(page, args[0]) ? "picture" : "shape");
        break;
      default:
    }
  });

  const [x0, y0, x1, y1] = page.view;
  const view = [Math.min(x0, x1), Math.min(y0, y1), Math.max(x0, x1), Math.max(y0, y1)];
  // Neighbouring letters with the same fate become one line.
  const spots = [];
  let last = null;
  const partly = new Set(glyphs.filter((g) => inside(view, g.at)).map((g) => g.run));
  for (const glyph of glyphs) {
    // A word that only sticks out over the edge is not beside the page.
    const kind = !glyph.layer && !glyph.upright && !partly.has(glyph.run) ? "outside" : reason(glyph, covers, late);
    const [x, y] = glyph.at;
    const half = glyph.high / 2;
    if (last && kind === last.kind && (glyph.run === last.run || Math.abs(y - last.y) <= 1)) {
      if (glyph.run !== last.run) last.text += " ";
      last.text += glyph.text;
      last.box = [Math.min(last.box[0], x - half / 2), Math.min(last.box[1], y - half), Math.max(last.box[2], x + half / 2), Math.max(last.box[3], y + half)];
    } else {
      last = { kind, text: glyph.text, box: [x - half / 2, y - half, x + half / 2, y + half] };
      spots.push(last);
    }
    last.run = glyph.run;
    last.y = y;
  }
  return spots.map(({ kind, text: words, box }) => ({ kind, text: words, box }));
}

/** null: the reader sees it, or nobody can tell. */
function reason(glyph, covers, late) {
  if (glyph.layer) return "layer";
  // From mode 4 on, the letters are a window through which something else is seen.
  if (glyph.upright || glyph.clipped || glyph.masked || glyph.mode > 3) return null;
  const after = covers.slice(glyph.order).filter((c) => c.colour !== "shape");
  const boxes_ = [...after.map((c) => c.box), ...late];
  if (glyph.points.every((point) => boxes_.some((box) => inside(box, point)))) return "covered";
  if (glyph.mode === 3 || glyph.alpha < 0.03) return "silent";
  if (glyph.mode === 1 || glyph.colour === "pattern") return null;
  const ground = covers.slice(0, glyph.order).findLast((c) => inside(c.box, glyph.at))?.colour ?? "#ffffff";
  return same(glyph.colour, ground) ? "pale" : null;
}

function common(a, b) {
  if (!a) return b;
  const box = [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])];
  return box[0] < box[2] && box[1] < box[3] ? box : null;
}

/** Fonts that write from top to bottom, or that are drawings, are measured in another way. */
function ordinary(page, name) {
  try {
    const font = page.commonObjs.get(name);
    return !font.vertical && !font.isType3Font;
  } catch {
    return true;
  }
}

function solidPicture(page, name) {
  try {
    const picture = typeof name === "string" ? (name.startsWith("g_") ? page.commonObjs : page.objs).get(name) : name;
    if (picture.kind !== 3 || !picture.data) return picture.kind === 1 || picture.kind === 2;
    for (let i = 3; i < picture.data.length; i += 4) if (picture.data[i] < 250) return false;
    return true;
  } catch {
    return false;
  }
}

function same(a, b) {
  if (!/^#[0-9a-f]{6}$/i.test(a ?? "") || !/^#[0-9a-f]{6}$/i.test(b)) return false;
  return [1, 3, 5].every((i) => Math.abs(parseInt(a.slice(i, i + 2), 16) - parseInt(b.slice(i, i + 2), 16)) <= 8);
}

function visible(layers, group) {
  try {
    return layers === null || layers.isVisible(group);
  } catch {
    return true;
  }
}

/** The path as boxes, or null if there is anything else in it, as in a letter or a map. */
function rectangles([data]) {
  const found = [];
  let points = [];
  let other = false;
  const flush = () => {
    const xs = [...new Set(points.map((p) => Math.round(p[0] * 100)))];
    const ys = [...new Set(points.map((p) => Math.round(p[1] * 100)))];
    if (points.length >= 4 && xs.length === 2 && ys.length === 2) {
      found.push([Math.min(...xs) / 100, Math.min(...ys) / 100, Math.max(...xs) / 100, Math.max(...ys) / 100]);
    } else if (points.length > 1) other = true;
    points = [];
  };
  for (let i = 0; data && i < data.length;) {
    const step = data[i];
    if (step === 0) flush();
    if (step === 0 || step === 1) { points.push([data[i + 1], data[i + 2]]); i += 3; }
    else if (step === 2) { other = true; i += 7; }
    else if (step === 3) { other = true; i += 5; }
    else i += 1;
  }
  flush();
  return other || !found.length ? null : found;
}

// ---- the file around the pages ------------------------------------------------------

/** A PDF may be changed by writing behind its end. What was there before is still there. */
async function earlier(bytes, lines, pdfjs, options, report) {
  const ends = [];
  const text = new TextDecoder("latin1").decode(bytes);
  for (let at = text.indexOf("%%EOF"); at >= 0; at = text.indexOf("%%EOF", at + 5)) ends.push(at + 5);
  const now = new Set(lines);
  const today = bare(lines.join(""));
  const gone = [];
  let versions = 0;
  for (const end of ends.slice(0, -1).slice(-10)) {
    // The first part of a file made for the web ends with the same mark and is no version.
    if (!/startxref\s+[1-9]\d*\s+%%EOF$/.test(text.slice(Math.max(0, end - 60), end))) continue;
    try {
      const old = await open(bytes.subarray(0, end), pdfjs, options);
      versions += 1;
      for (let n = 1; n <= Math.min(old.numPages, PAGES); n += 1) {
        for (const line of await textOf(await old.getPage(n))) {
          if (!now.has(line) && !today.includes(bare(line)) && bare(line)) {
            now.add(line);
            gone.push(`page ${n}: ${line}`);
          }
        }
      }
      await old.loadingTask?.destroy?.();
    } catch {
      report.unread.push("an earlier version of the file");
    }
  }
  if (gone.length) {
    report.add("content", "Text from an earlier version of the file", "before the last change", gone,
      "Print it into a new PDF, or use Save As instead of Save.");
  } else if (versions) {
    report.add("trace", "Earlier versions of the file", "before the last change",
      `${versions}; their text is the same as today's`, "Print it into a new PDF.");
  }
}

async function names(doc, report) {
  const { info, metadata } = await doc.getMetadata().catch(() => ({ info: null }));
  if (!info) {
    report.unread.push("the properties");
    return;
  }
  const usual = /^(anonymous|untitled|unspecified|unknown|\(anonymous\)|\(unspecified\))$/i;
  const line = (label, value) => {
    const text = [value].flat().filter((v) => typeof v === "string").join(", ").trim();
    return text && !usual.test(text) ? [`${label}: ${text}`] : [];
  };
  const people = [...line("author", info.Author), ...line("author", metadata?.get("dc:creator"))];
  if (people.length) report.add("person", "Names in the properties", "File > Properties", [...new Set(people)], "Remove them before export, or print it into a new PDF.");
  const rest = [...line("title", info.Title), ...line("subject", info.Subject), ...line("keywords", info.Keywords), ...line("made with", info.Creator)];
  if (rest.length) report.add("trace", "Other properties", "File > Properties", rest, "Remove them before export.");
}

/** Photos are often put into a PDF as they are, with the place in them. */
function photos(bytes, report) {
  const text = new TextDecoder("latin1").decode(bytes);
  let n = 0;
  for (let at = text.indexOf("stream"); at >= 0 && n < 200; at = text.indexOf("stream", at + 6)) {
    if (text.startsWith("end", at - 3)) continue;
    const start = at + 6 + (text[at + 6] === "\r" ? 2 : 1);
    const photo = bytes.subarray(start, start + 4);
    if (kindOfImage(photo) !== "jpeg") continue;
    n += 1;
    const end = text.indexOf("endstream", start);
    const inner = readImage(bytes.subarray(start, end < 0 ? undefined : end), `photo ${n}`);
    // Behind the picture there is only the line end of the PDF.
    report.include({ findings: inner.findings.filter((f) => f.where !== "after the last byte that is shown"), unread: [] }, `photo ${n}`);
  }
}
