// What was found, in the words of the person who is about to send the file.

export const LEVELS = ["content", "person", "trace"];

/**
 * level   content: words, numbers or pictures the reader was not meant to get
 *         person:  who made it, where, on which machine
 *         trace:   something small that only tells how it was made
 * shown   the thing itself, so that nobody has to believe it
 */
export function finding(level, title, where, shown, remove) {
  return { level, title, where, shown: excerpt(shown), remove };
}

export function excerpt(value, most = 600) {
  const lines = (Array.isArray(value) ? value : [value])
    .map((line) => String(line ?? "").replace(/[\p{Cc}\p{Cf}]+/gu, " ").replace(/\s+/g, " ").trim())
    .filter(Boolean);
  const shown = [];
  let left = most;
  for (const line of lines) {
    if (left <= 0) break;
    shown.push(line.length > left ? `${line.slice(0, left)}…` : line);
    left -= line.length;
  }
  if (shown.length < lines.length) shown.push(`… and ${lines.length - shown.length} more`);
  return shown;
}

export class Report {
  constructor(name, kind) {
    this.name = name;
    this.kind = kind;
    this.findings = [];
    /** What could not be read. A file with an entry here is never called clean. */
    this.unread = [];
  }

  add(...values) {
    this.findings.push(finding(...values));
  }

  /** Takes over what was found in a file inside this one. */
  include(other, where) {
    for (const found of other.findings) {
      this.findings.push({ ...found, where: `${where}, ${found.where}` });
    }
    this.unread.push(...other.unread.map((text) => `${where}: ${text}`));
  }

  sort() {
    this.findings.sort((a, b) => LEVELS.indexOf(a.level) - LEVELS.indexOf(b.level));
    return this;
  }
}
