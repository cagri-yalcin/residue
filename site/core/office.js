// Word, Excel and PowerPoint files (since 2007): a zip archive of XML.
import { Report } from "./finding.js";
import { kindOfImage, readImage } from "./image.js";
import { parse } from "./xml.js";
import { Zip } from "./zip.js";

const INSPECT = "In Office: File > Info > Check for Issues > Inspect Document.";
const PLACE = /^(file:|[a-z]:[\\/]|\\\\)/i;

export async function readOffice(bytes, name, depth = 0) {
  const zip = new Zip(bytes);
  const kind = zip.members.has("word/document.xml") ? "Word document"
    : zip.members.has("xl/workbook.xml") ? "Excel workbook"
      : zip.members.has("ppt/presentation.xml") ? "PowerPoint presentation" : null;
  if (!kind) return null;
  const report = new Report(name, kind);
  const file = new Package(zip, report);
  if (kind[0] === "W") await word(file, report);
  if (kind[0] === "E") await excel(file, report);
  if (kind[0] === "P") await powerpoint(file, report);
  await properties(file, report);
  await links(file, report);
  await pictures(file, report);
  await embedded(file, report, depth);
  return report.sort();
}

class Package {
  constructor(zip, report) {
    this.zip = zip;
    this.report = report;
  }

  names(pattern) {
    return this.zip.names(pattern);
  }

  async xml(name) {
    const text = await this.zip.text(name);
    return text === null ? null : parse(text);
  }

  /** Relations of a part: id -> { type, target, external }. */
  async relations(part) {
    const cut = part.lastIndexOf("/") + 1;
    const tree = await this.xml(`${part.slice(0, cut)}_rels/${part.slice(cut)}.rels`);
    const found = new Map();
    for (const node of tree?.all("Relationship") ?? []) {
      const external = node.at("TargetMode") === "External";
      const target = node.at("Target") ?? "";
      found.set(node.at("Id"), {
        type: (node.at("Type") ?? "").split("/").at(-1), external,
        target: external ? target : resolve(part.slice(0, cut), target),
      });
    }
    return found;
  }
}

function resolve(folder, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = folder.split("/").slice(0, -1);
  for (const step of target.split("/")) {
    if (step === "..") parts.pop();
    else if (step !== ".") parts.push(step);
  }
  return parts.join("/");
}

const on = (node) => node !== undefined && !["0", "false", "off", "none"].includes(node.at("val"));

// ---- Word ----------------------------------------------------------------------

async function word(file, report) {
  const styles = await file.xml("word/styles.xml");
  const vanishing = new Set();
  for (const style of styles?.all("style") ?? []) {
    if (on(style.child("rPr")?.child("vanish"))) vanishing.add(style.at("styleId"));
  }
  const parts = file.names(/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/);
  const removed = [];
  const hidden = [];
  const pale = [];
  const authors = new Set();
  for (const part of parts) {
    const tree = await file.xml(part);
    for (const node of tree.all("del", "moveFrom")) {
      const text = node.all("delText", "t").map((t) => t.own).join("");
      if (text.trim()) removed.push(byWhom(node, text));
      if (node.at("author")) authors.add(node.at("author"));
    }
    for (const node of tree.all("ins", "rPrChange", "pPrChange")) if (node.at("author")) authors.add(node.at("author"));
    for (const run of tree.all("r")) {
      if (run.inside("del", "moveFrom")) continue;
      const text = run.all("t").map((t) => t.own).join("");
      if (!text.trim()) continue;
      const style = run.child("rPr");
      const paragraph = run.inside("p")?.child("pPr");
      const names = [style?.child("rStyle")?.at("val"), paragraph?.child("pStyle")?.at("val")];
      if (style?.child("vanish") ? on(style.child("vanish")) : names.some((n) => vanishing.has(n))) hidden.push(text);
      else if (invisible(style, run)) pale.push(text);
    }
  }
  if (removed.length) {
    report.add("content", "Deleted text that is still there", "tracked changes", removed,
      "Review > Accept All Changes, and save.");
  }
  if (hidden.length) {
    report.add("content", "Hidden text", "in the text", hidden, `${INSPECT} Show it with Ctrl+Shift+8.`);
  }
  if (pale.length) {
    report.add("content", "Text nobody can see: white, or smaller than 2 points", "in the text", pale,
      "Delete it; the colour hides it only from the eye.");
  }
  if (authors.size) {
    report.add("person", "Who changed the text", "tracked changes", [...authors], "Review > Accept All Changes, and save.");
  }
  const notes = [];
  for (const part of file.names(/^word\/comments\d*\.xml$/)) {
    for (const node of (await file.xml(part)).all("comment")) {
      notes.push(byWhom(node, node.all("t").map((t) => t.own).join("")));
    }
  }
  if (notes.length) report.add("content", "Comments", "in the margin", notes, "Review > Delete > Delete All Comments.");
  const variables = (await file.xml("word/settings.xml"))?.all("docVar") ?? [];
  if (variables.length) {
    report.add("content", "Values that a macro or a program left", "document variables",
      variables.map((v) => `${v.at("name")}: ${v.at("val")}`), "Copy the text into a new document.");
  }
}

function byWhom(node, text) {
  const author = node.at("author");
  const day = (node.at("date") ?? "").slice(0, 10);
  const who = [author, day].filter(Boolean).join(", ");
  return who ? `${text.trim()}  (${who})` : text;
}

function invisible(style, run) {
  if (!style) return false;
  const size = Number(style.child("sz")?.at("val"));
  if (size > 0 && size < 4) return true;
  if (!/^(fff[0-9a-f]{3}|f[ef]f[ef]f[ef])$/i.test(style.child("color")?.at("val") ?? "")) return false;
  // White on a dark ground is an ordinary heading of a table.
  const grounds = [style.child("shd"), run.inside("p")?.child("pPr")?.child("shd"), run.inside("tc")?.child("tcPr")?.child("shd")];
  if (style.child("highlight") || run.inside("txbxContent")) return false;
  if (run.inside("tbl") && run.inside("tbl").first("tblStyle")) return false;
  return !grounds.some((g) => g && !/^(auto|ffffff)$/i.test(g.at("fill") ?? "auto"));
}

// ---- Excel ----------------------------------------------------------------------

async function excel(file, report) {
  const book = await file.xml("xl/workbook.xml");
  const targets = await file.relations("xl/workbook.xml");
  const strings = ((await file.xml("xl/sharedStrings.xml"))?.child("sst")?.children ?? [])
    .filter((n) => n.name === "si").map((n) => n.all("t").filter((t) => !t.inside("rPh")).map((t) => t.own).join(""));
  const styles = await cellStyles(file);
  const used = new Set();
  for (const sheet of book.all("sheet")) {
    const part = targets.get(sheet.at("id"))?.target;
    const tree = part ? await file.xml(part) : null;
    const name = sheet.at("name");
    if (!tree) {
      if (part) report.unread.push(`the sheet ${name}`);
      continue;
    }
    const lost = { rows: [], columns: [], cells: [] };
    const columns = tree.all("col").filter((c) => on2(c.at("hidden")) || c.at("width") === "0");
    const everything = [];
    for (const row of tree.all("row")) {
      const line = [];
      for (const cell of row.children) {
        if (cell.name !== "c") continue;
        const value = content(cell, strings, used);
        if (value === "") continue;
        line.push(value);
        const column = number(cell.at("r"));
        if (columns.some((c) => column >= Number(c.at("min")) && column <= Number(c.at("max")))) {
          lost.columns.push(`${cell.at("r")}: ${value}`);
        } else if (styles[Number(cell.at("s") ?? 0)]) lost.cells.push(`${cell.at("r")}: ${value}`);
      }
      if (!line.length) continue;
      everything.push(line.join(" | "));
      if (on2(row.at("hidden")) || row.at("ht") === "0") lost.rows.push(`row ${row.at("r") ?? "?"}: ${line.join(" | ")}`);
    }
    const state = sheet.at("state");
    if (state === "hidden" || state === "veryHidden") {
      if (everything.length) {
        report.add("content", state === "hidden" ? "A hidden sheet" : "A hidden sheet that Excel does not even list",
          `sheet ${name}`, everything, state === "hidden" ? "Right click on a sheet > Unhide, then delete it."
            : "Alt+F11, set Visible to -1, then delete it.");
      }
      continue;
    }
    if (lost.rows.length) report.add("content", "Hidden rows", `sheet ${name}`, lost.rows, "Delete them. A filter hides rows as well.");
    if (lost.columns.length) report.add("content", "Hidden columns", `sheet ${name}`, lost.columns, "Unhide and delete them.");
    if (lost.cells.length) {
      report.add("content", "Cells nobody can see: white, or with a format that shows nothing", `sheet ${name}`,
        lost.cells, "Empty the cells.");
    }
  }
  const orphans = strings.filter((text, i) => text.trim() && !used.has(i));
  if (orphans.length) {
    report.add("content", "Text of cells that no longer exist", "list of all words", orphans,
      "Save it once with Excel, which writes the list anew.");
  }
  await excelNotes(file, report);
  await excelSources(file, report);
}

/** One word may stand in a million cells; written out each time it would fill the memory. */
const LONG = 500;

const on2 = (value) => value === "1" || value === "true";

function number(address) {
  let n = 0;
  for (const letter of /^[A-Z]+/.exec(address ?? "")?.[0] ?? "") n = n * 26 + letter.charCodeAt(0) - 64;
  return n;
}

function content(cell, strings, used) {
  const value = cell.child("v")?.own ?? "";
  if (cell.at("t") === "s" && value !== "") {
    used.add(Number(value));
    return (strings[Number(value)] ?? "").slice(0, LONG);
  }
  if (cell.at("t") === "inlineStr") return cell.all("t").map((t) => t.own).join("");
  return value.slice(0, LONG);
}

/** For each cell style: does it hide what is in the cell? */
async function cellStyles(file) {
  const tree = await file.xml("xl/styles.xml");
  if (!tree) return [];
  const list = (name) => tree.first(name)?.children ?? [];
  const white = list("fonts").map((f) => /^(ff)?ffffff$/i.test(f.child("color")?.at("rgb") ?? "") || f.child("color")?.at("theme") === "0");
  const plain = list("fills").map((f) => {
    const type = f.child("patternFill")?.at("patternType");
    const ground = f.child("patternFill")?.child("fgColor")?.at("rgb") ?? "";
    return !f.child("gradientFill") && (!type || type === "none" || (type === "solid" && /^(ff)?ffffff$/i.test(ground)));
  });
  const silent = new Set(list("numFmts").filter((f) => /^;;;?$|^"";"";""/.test(f.at("formatCode") ?? "")).map((f) => f.at("numFmtId")));
  return list("cellXfs").map((x) => silent.has(x.at("numFmtId"))
    || (white[Number(x.at("fontId"))] && plain[Number(x.at("fillId") ?? 0)] !== false));
}

async function excelNotes(file, report) {
  const notes = [];
  const people = new Map();
  for (const part of file.names(/^xl\/persons\/.*\.xml$/)) {
    for (const p of (await file.xml(part)).all("person")) people.set(p.at("id"), p.at("displayName"));
  }
  for (const part of file.names(/^xl\/(comments\/)?comments?\d*\.xml$/)) {
    const tree = await file.xml(part);
    const authors = tree.all("author").map((a) => a.own);
    for (const c of tree.all("comment")) {
      const text = c.all("t").map((t) => t.own).join("");
      if (text.startsWith("[Threaded comment]")) continue;
      notes.push(`${c.at("ref")}: ${text}  (${authors[Number(c.at("authorId"))] ?? "?"})`);
    }
  }
  for (const part of file.names(/^xl\/threadedComments\/.*\.xml$/)) {
    for (const c of (await file.xml(part)).all("threadedComment")) {
      notes.push(`${c.at("ref")}: ${c.child("text")?.own ?? ""}  (${people.get(c.at("personId")) ?? "?"})`);
    }
  }
  if (notes.length) report.add("content", "Comments", "cells", notes, "Review > Delete, for each of them.");
}

async function excelSources(file, report) {
  for (const part of file.names(/^xl\/pivotCache\/pivotCacheRecords\d+\.xml$/)) {
    const definition = part.replace("Records", "Definition");
    const fields = (await file.xml(definition))?.all("cacheField") ?? [];
    const names = fields.map((f) => f.at("name"));
    const shared = fields.map((f) => (f.child("sharedItems")?.children ?? []).map((i) => i.at("v") ?? ""));
    const rows = (await file.xml(part)).all("r").map((r) => r.children
      .map((v, i) => (v.name === "x" ? shared[i]?.[Number(v.at("v"))] : v.at("v")) ?? "").join(" | "));
    if (rows.length) {
      report.add("content", "All rows behind a pivot table", "a copy kept for the pivot table", [names.join(" | "), ...rows],
        "Copy the table and paste it as values, or turn off PivotTable Options > Data > Save source data with file.");
    }
  }
  for (const part of file.names(/^xl\/externalLinks\/externalLink\d+\.xml$/)) {
    const values = (await file.xml(part)).all("v").map((v) => v.own);
    if (values.length) {
      report.add("content", "Values from another workbook", "a copy kept for its links", values,
        "Data > Edit Links > Break Link.");
    }
  }
  const old = [];
  for (const part of file.names(/^xl\/revisions\/revisionLog\d+\.xml$/)) {
    for (const change of (await file.xml(part)).all("rcc")) {
      const before = change.child("oc");
      const text = before?.child("v")?.own || before?.all("t").map((t) => t.own).join("");
      if (text) old.push(`${before.at("r")}: ${text}`);
    }
  }
  if (old.length) {
    report.add("content", "Old values of cells", "history of a shared workbook", old, "Review > Unshare Workbook, and save.");
  }
  const connections = (await file.xml("xl/connections.xml"))?.all("connection") ?? [];
  const lines = connections.map((c) => [c.at("name"), c.first("dbPr")?.at("connection"), c.first("dbPr")?.at("command"),
    c.first("webPr")?.at("url")].filter(Boolean).join(": "));
  if (lines.length) report.add("content", "How to reach a database", "data connections", lines, "Data > Queries & Connections > Delete.");
  if (file.names(/^xl\/model\//).length) report.unread.push("the data model of Power Pivot, which holds a copy of its tables");
}

// ---- PowerPoint -----------------------------------------------------------------

async function powerpoint(file, report) {
  const deck = await file.xml("ppt/presentation.xml");
  const targets = await file.relations("ppt/presentation.xml");
  const size = deck.first("sldSz");
  const [width, height] = [Number(size?.at("cx")), Number(size?.at("cy"))];
  const said = [];
  const outside = [];
  let number_ = 0;
  for (const entry of deck.first("sldIdLst")?.children ?? []) {
    number_ += 1;
    const part = targets.get(relationId(entry))?.target;
    const tree = part ? await file.xml(part) : null;
    if (!tree) {
      report.unread.push(`slide ${number_}`);
      continue;
    }
    const words = (node) => node.all("t").map((t) => t.own).join(" ").trim();
    if (["0", "false"].includes(tree.first("sld")?.at("show"))) {
      report.add("content", "A hidden slide", `slide ${number_}`, words(tree) || "(pictures only)", "Delete the slide.");
    }
    for (const shape of tree.all("sp", "pic", "graphicFrame")) {
      if (on2(shape.first("cNvPr")?.at("hidden"))) {
        outside.push(`slide ${number_}, hidden: ${words(shape) || shape.first("cNvPr").at("name")}`);
        continue;
      }
      const frame = shape.first("xfrm");
      if (!frame || shape.inside("grpSp")) continue;
      const [x, y] = [Number(frame.child("off")?.at("x")), Number(frame.child("off")?.at("y"))];
      const [w, h] = [Number(frame.child("ext")?.at("cx")), Number(frame.child("ext")?.at("cy"))];
      if (x >= width || y >= height || x + w <= 0 || y + h <= 0) {
        outside.push(`slide ${number_}: ${words(shape) || shape.first("cNvPr")?.at("name") || "a picture"}`);
      }
    }
    for (const { type, target } of (await file.relations(part)).values()) {
      if (type !== "notesSlide") continue;
      const notes = (await file.xml(target))?.all("sp").filter((s) => s.first("ph")?.at("type") === "body").map(words).join(" ").trim();
      if (notes) said.push(`slide ${number_}: ${notes}`);
    }
  }
  if (outside.length) report.add("content", "Things beside the slide, or hidden on it", "slides", outside, "Zoom out and delete them.");
  if (said.length) report.add("content", "Notes of the speaker", "below the slides", said, `${INSPECT} Presentation Notes.`);
  const authors = new Map();
  for (const part of file.names(/^ppt\/(commentAuthors|authors)\.xml$/)) {
    for (const a of (await file.xml(part)).all("cmAuthor", "author")) authors.set(a.at("id"), a.at("name"));
  }
  const notes = [];
  for (const part of file.names(/^ppt\/comments\/.*\.xml$/)) {
    for (const c of (await file.xml(part)).all("cm")) {
      const text = c.child("text")?.own ?? c.all("t").map((t) => t.own).join("");
      notes.push(`${text}  (${authors.get(c.at("authorId")) ?? "?"})`);
    }
  }
  if (notes.length) report.add("content", "Comments", "slides", notes, "Review > Delete > Delete All Comments.");
}

const relationId = (entry) => Object.values(entry.attributes).find((v) => /^rId/.test(v));

// ---- all of them ----------------------------------------------------------------

async function properties(file, report) {
  const names = [];
  const small = [];
  const core = await file.xml(file.names(/^(docProps\/core\w*|package\/services\/metadata\/core-properties\/\w+)\.(xml|psmdcp)$/)[0] ?? "");
  const app = await file.xml("docProps/app.xml");
  const take = (tree, name, label, list) => {
    const text = tree?.first(name)?.own.trim();
    if (text) list.push(`${label}: ${text}`);
  };
  take(core, "creator", "author", names);
  take(core, "lastModifiedBy", "last changed by", names);
  take(app, "Company", "company", names);
  take(app, "Manager", "manager", names);
  take(core, "title", "title", small);
  take(core, "subject", "subject", small);
  take(core, "keywords", "keywords", small);
  take(core, "description", "remark", small);
  take(app, "Template", "template", small);
  take(app, "TotalTime", "minutes of work", small);
  const usual = /^(python-docx|openpyxl|)$/;
  const people = names.filter((line) => !usual.test(line.split(": ").at(-1)));
  if (people.length) report.add("person", "Names in the properties", "File > Info", people, INSPECT);
  const real = small.filter((line) => !/^(template: (Normal(\.dotm?)?)?|minutes of work: 0|remark: generated by python-docx|title: (Word Document|PowerPoint Presentation))$/.test(line));
  if (real.length) report.add("trace", "Other properties", "File > Info", real, INSPECT);
  const own = (await file.xml("docProps/custom.xml"))?.all("property") ?? [];
  if (own.length) {
    report.add("person", "Properties of a company or a program", "File > Info",
      own.map((p) => `${p.at("name")}: ${p.children.map((c) => c.text).join(" ")}`), INSPECT);
  }
}

async function links(file, report) {
  const found = new Set();
  for (const part of file.names(/\.rels$/)) {
    for (const node of (await file.xml(part)).all("Relationship")) {
      const target = node.at("Target") ?? "";
      if (node.at("TargetMode") === "External" && PLACE.test(target)) found.add(decodeURI_(target));
    }
  }
  if (found.size) {
    report.add("person", "Folders on your computer or in your network", "links", [...found],
      "Remove the link, or attach the template Normal.dotm again.");
  }
}

function decodeURI_(text) {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}

async function pictures(file, report) {
  let cropped = 0;
  for (const part of file.names(/^(word|xl|ppt)\/(document|slides\/slide\d+|drawings\/drawing\d+)\.xml$/)) {
    for (const crop of (await file.xml(part)).all("srcRect")) {
      if (["l", "t", "r", "b"].some((side) => Number(crop.at(side) ?? 0) > 500)) cropped += 1;
    }
  }
  if (cropped) {
    report.add("content", "The cut-off parts of cropped pictures", "pictures",
      `${cropped} picture${cropped > 1 ? "s are" : " is"} stored whole; whoever opens the file can undo the crop`,
      "Picture Format > Compress Pictures > Delete cropped areas.");
  }
  for (const part of file.names(/^(word|xl|ppt)\/media\//)) {
    const bytes = await file.zip.read(part);
    if (kindOfImage(bytes)) report.include(readImage(bytes, part), `picture ${part.split("/").at(-1)}`);
  }
}

async function embedded(file, report, depth) {
  for (const part of file.names(/^(word|xl|ppt)\/(embeddings\/[^/]+|activeX\/[^/]+\.bin)$/)) {
    const label = part.split("/").at(-1);
    const bytes = await file.zip.read(part);
    if (!Zip.looksLike(bytes) || depth > 2) {
      report.unread.push(`the file ${label} inside this one`);
      continue;
    }
    const inner = await readOffice(bytes, label, depth + 1);
    const kind = inner ? inner.kind.toLowerCase() : "zip archive";
    report.add("content", "A whole file inside this one", label, inner ? await summary(bytes, kind) : `a ${kind}`,
      "Paste charts and tables as a picture, or break the link to their data.");
    if (inner) report.include({ findings: inner.findings.filter((f) => f.level === "content"), unread: inner.unread }, label);
  }
  await other(file, report);
  if (file.names(/vbaProject\.bin$/).length) report.unread.push("the macros; they may hold names, paths and passwords");
}

async function summary(bytes, kind) {
  const zip = new Zip(bytes);
  if (kind !== "excel workbook") return `a ${kind}`;
  const tree = parse((await zip.text("xl/workbook.xml")) ?? "");
  const strings = parse((await zip.text("xl/sharedStrings.xml")) ?? "").all("si").map((n) => n.all("t").map((t) => t.own).join(""));
  const rows = [];
  for (const part of zip.names(/^xl\/worksheets\/[^/]+\.xml$/)) {
    for (const row of parse(await zip.text(part)).all("row")) {
      rows.push(row.children.filter((c) => c.name === "c").map((c) => content(c, strings, new Set())).filter(Boolean).join(" | "));
    }
  }
  const sheets = tree.all("sheet").map((s) => s.at("name"));
  return [`a workbook with the sheet${sheets.length > 1 ? "s" : ""} ${sheets.join(", ")}`, ...rows];
}

// What this program knows. A part that is not here is named, so that nobody takes silence for an answer.
const KNOWN = new RegExp([
  String.raw`^\[Content_Types\]\.xml$`, String.raw`\.rels$`, "/$", String.raw`^docProps/(core\w*|app|custom)\.xml$`, "^package/services/metadata/", "^_xmlsignatures/",
  String.raw`^docProps/thumbnail\.\w+$`, "/media/", "/embeddings/", "/activeX/", "/theme/", "/fonts/", "vbaProject", "vbaData",
  String.raw`^word/(document|header\d*|footer\d*|footnotes|endnotes|comments\w*|people|styles|stylesWithEffects|numbering|settings|webSettings|fontTable)\.xml$`,
  String.raw`^word/(glossary/|charts/|diagrams/)`,
  String.raw`^customXml/itemProps\d+\.xml$`,
  String.raw`^xl/(workbook|sharedStrings|styles|metadata|calcChain|connections)\.xml$`,
  String.raw`^xl/(worksheets/|chartsheets/|drawings/|comments|threadedComments/|persons/|tables/|pivotCache/|pivotTables/|externalLinks/|printerSettings/|charts/|model/|slicers?|ctrlProps/|queryTables/|revisions/|xmlMaps\.xml)`,
  String.raw`^ppt/(presentation|presProps|viewProps|tableStyles|commentAuthors|authors|revisionInfo)\.xml$`,
  String.raw`^ppt/(slides|slideLayouts|slideMasters|notesSlides|notesMasters|handoutMasters|comments|charts|drawings|diagrams|tags|printerSettings|ink|changesInfos)/`,
].join("|"));

async function other(file, report) {
  for (const part of file.names(/./)) {
    if (KNOWN.test(part)) continue;
    const text = /\.xml$/.test(part) ? (await file.xml(part)).text.trim() : "";
    // Word keeps an empty list of sources in customXml; that says nothing.
    if (/\.xml$/.test(part) && !text) continue;
    if (/customProperty\d*\.bin$/.test(part)) {
      const value = new TextDecoder("utf-16le").decode(await file.zip.read(part));
      report.add("person", "Data of a company or a program", part, value || "(empty)", INSPECT);
      continue;
    }
    if (/^customXml\//.test(part)) report.add("person", "Data of a company or a program", part, text, INSPECT);
    else report.unread.push(`the part ${part}`);
  }
}
