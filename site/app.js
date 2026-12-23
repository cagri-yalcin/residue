import { read, verdict } from "./core/read.js";

const MOST = 200 * 1024 * 1024;
const results = document.querySelector("#results");
const drop = document.querySelector("#drop");
const input = document.querySelector("#file");
let reader;

/** pdf.js is large, so it is loaded when the first PDF comes. */
async function pdfjs() {
  if (!reader) {
    reader = await import("./vendor/pdf.min.mjs");
    reader.GlobalWorkerOptions.workerSrc = new URL("vendor/pdf.worker.min.mjs", import.meta.url).href;
  }
  return reader;
}

async function look(files) {
  results.replaceChildren();
  for (const file of files) {
    const place = document.createElement("p");
    place.textContent = `Reading ${file.name} …`;
    results.append(place);
    // Let the browser paint the line before the work begins.
    await new Promise((done) => setTimeout(done, 30));
    let report;
    if (file.size > MOST) report = { name: file.name, kind: "file", findings: [], unread: ["it is larger than 200 MB"] };
    else {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const pdf = new TextDecoder("latin1").decode(bytes.subarray(0, 1024)).includes("%PDF-");
      report = await read(bytes, file.name, pdf ? await pdfjs() : null,
        { cMapUrl: new URL("vendor/cmaps/", import.meta.url).href, cMapPacked: true });
    }
    place.replaceWith(sheet(report));
  }
}

function sheet(report) {
  const node = document.querySelector("#sheet").content.cloneNode(true).firstElementChild;
  const set = (selector, text) => { node.querySelector(selector).textContent = text; };
  const content = report.findings.filter((f) => f.level === "content");
  const rest = report.findings.filter((f) => f.level !== "content");
  const word = verdict(report);
  node.dataset.verdict = word;
  set(".name", report.name);
  set(".verdict", {
    stop: content.length === 1 ? "Do not send it yet: one thing is still inside." : `Do not send it yet: ${count(content.length)} things are still inside.`,
    unsure: "I could not read all of it.",
    look: "Nothing hidden found, only names.",
    clean: "Nothing hidden found.",
  }[word]);
  const unread = report.unread.length ? `Not read: ${report.unread.join("; ")}. Something may be in there.` : "";
  set(".meaning", unread || (word === "look" ? "The file says who made it. Decide whether that may be known." : ""));

  const list = node.querySelector(".content");
  for (const f of content) {
    const item = document.createElement("li");
    const left = document.createElement("div");
    left.append(element("h3", f.title), element("p", f.where, "where"));
    const right = document.createElement("div");
    const carbon = element("p", "", "carbon");
    for (const line of f.shown) carbon.append(element("span", line));
    right.append(carbon, element("p", `To remove it: ${f.remove}`, "remove"));
    item.append(left, right);
    list.append(item);
  }
  const more = node.querySelector(".rest");
  if (!rest.length) more.remove();
  else {
    more.open = word === "look";
    more.querySelector("summary").textContent = rest.length === 1 ? "One more thing the file tells" : `${count(rest.length, true)} more things the file tells`;
    for (const f of rest) {
      const item = element("li", `${f.title}: `);
      item.append(element("span", f.shown.join("; ")));
      more.querySelector("ul").append(item);
    }
  }
  return node;
}

function element(name, text, style) {
  const node = document.createElement(name);
  node.textContent = text;
  if (style) node.className = style;
  return node;
}

function count(n, first = false) {
  const word = ["no", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine"][n] ?? String(n);
  return first ? word[0].toUpperCase() + word.slice(1) : word;
}

input.addEventListener("change", () => { if (input.files.length) look([...input.files]); input.value = ""; });
for (const [event, over] of [["dragover", true], ["dragleave", false], ["drop", false]]) {
  document.addEventListener(event, (e) => {
    e.preventDefault();
    drop.classList.toggle("over", over);
    if (event === "drop" && e.dataTransfer.files.length) look([...e.dataTransfer.files]);
  });
}
async function example(name) {
  const answer = await fetch(new URL(`examples/${name}`, import.meta.url));
  await look([new File([await answer.blob()], name)]);
}
for (const button of document.querySelectorAll("[data-example]")) {
  button.addEventListener("click", () => example(button.dataset.example));
}
