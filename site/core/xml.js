// A small XML reader. It knows no entities but the five of XML and loads nothing,
// so a document cannot make it open a file or grow without end.

import { Unreadable } from "./zip.js";

/** Each element costs far more memory than its text. A real workbook of this size opens slowly in Excel too. */
const MOST_NODES = 3_000_000;

const NAMED = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

function decode(text) {
  return text.replace(/&(#x?[0-9a-fA-F]+|\w+);/g, (whole, name) => {
    if (name[0] !== "#") return NAMED[name] ?? whole;
    const code = name[1] === "x" ? parseInt(name.slice(2), 16) : parseInt(name.slice(1), 10);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
  });
}

export class Node {
  constructor(name, attributes, parent) {
    this.name = name;
    this.attributes = attributes;
    this.parent = parent;
    this.children = [];
    this.own = "";
  }

  /** Attribute by its name with or without the prefix: at("val") reads w:val. */
  at(name) {
    return this.attributes[name];
  }

  *walk() {
    const stack = [...this.children].reverse();
    while (stack.length) {
      const node = stack.pop();
      yield node;
      for (let i = node.children.length - 1; i >= 0; i -= 1) stack.push(node.children[i]);
    }
  }

  all(...names) {
    return [...this.walk()].filter((node) => names.includes(node.name));
  }

  first(...names) {
    for (const node of this.walk()) if (names.includes(node.name)) return node;
    return undefined;
  }

  child(name) {
    return this.children.find((node) => node.name === name);
  }

  inside(...names) {
    for (let node = this.parent; node; node = node.parent) if (names.includes(node.name)) return node;
    return undefined;
  }

  get text() {
    let text = this.own;
    for (const node of this.walk()) text += node.own;
    return text;
  }
}

/** Names lose their prefix: <w:del> becomes "del". Mixed text keeps no order; no part needs it. */
export function parse(source) {
  const root = new Node("", {}, null);
  let node = root;
  let count = 0;
  const token = /<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|<[?!][^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  for (const match of source.matchAll(token)) {
    const [, cdata, closed, opened, attributes, empty, text] = match;
    if (cdata !== undefined) node.own += cdata;
    else if (text !== undefined) node.own += decode(text);
    else if (closed !== undefined) node = node.parent ?? root;
    else if (opened !== undefined) {
      count += 1;
      if (count > MOST_NODES) throw new Unreadable("a part of this file is too large to look at");
      const found = {};
      for (const [, name, , a, b] of attributes.matchAll(/([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g)) {
        const value = decode(a ?? b ?? "");
        found[name] = value;
        // <sldId id="256" r:id="rId2">: the name without a prefix belongs to the plain one.
        if (name.includes(":")) found[local(name)] ??= value;
      }
      const child = new Node(local(opened), found, node);
      node.children.push(child);
      if (!empty) node = child;
    }
  }
  return root;
}

const local = (name) => name.slice(name.indexOf(":") + 1);
