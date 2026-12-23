// Reads a zip archive from memory: the central directory, then one member at a time.

/** Decompressing stops here, so that a small file cannot fill the memory. */
export const MOST = 300 * 1024 * 1024;

/** A part of text is taken apart in memory, which needs many times its size. */
const MOST_TEXT = 40 * 1024 * 1024;

export class Unreadable extends Error {}

export class Zip {
  constructor(bytes) {
    this.bytes = bytes;
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.members = new Map();
    this.unpacked = 0;
    this.#directory();
  }

  static looksLike(bytes) {
    return bytes[0] === 0x50 && bytes[1] === 0x4b && (bytes[2] === 3 || bytes[2] === 5);
  }

  #directory() {
    const { view, bytes } = this;
    let end = bytes.length - 22;
    while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end -= 1;
    if (end < 0) throw new Unreadable("the archive has no end; it was probably cut off");
    const count = view.getUint16(end + 10, true);
    let at = view.getUint32(end + 16, true);
    for (let i = 0; i < count; i += 1) {
      if (at + 46 > bytes.length || view.getUint32(at, true) !== 0x02014b50) {
        throw new Unreadable("the list of the archive is damaged");
      }
      const length = view.getUint16(at + 28, true);
      const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + length));
      this.members.set(name, {
        encrypted: (view.getUint16(at + 8, true) & 1) === 1,
        method: view.getUint16(at + 10, true),
        packed: view.getUint32(at + 20, true),
        start: view.getUint32(at + 42, true),
      });
      at += 46 + length + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
    }
  }

  names(pattern) {
    return [...this.members.keys()].filter((name) => pattern.test(name)).sort();
  }

  async read(name) {
    const member = this.members.get(name);
    if (!member) return null;
    if (member.encrypted) throw new Unreadable(`${name} is encrypted`);
    const { view, bytes } = this;
    if (member.start + 30 > bytes.length) throw new Unreadable(`${name} is cut off`);
    const data = member.start + 30 + view.getUint16(member.start + 26, true)
      + view.getUint16(member.start + 28, true);
    const packed = bytes.subarray(data, data + member.packed);
    if (member.method === 0) return packed;
    if (member.method !== 8) throw new Unreadable(`${name} is packed in an unusual way`);
    return this.#inflate(packed, name);
  }

  async #inflate(packed, name) {
    const stream = new Blob([packed]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    const reader = stream.getReader();
    const parts = [];
    let size = 0;
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        size += value.length;
        this.unpacked += value.length;
        if (this.unpacked > MOST) {
          await reader.cancel();
          throw new Unreadable("unpacked, this file is larger than 300 MB");
        }
        parts.push(value);
      }
    } catch (error) {
      if (error instanceof Unreadable) throw error;
      throw new Unreadable(`${name} is damaged`);
    }
    const whole = new Uint8Array(size);
    let at = 0;
    for (const part of parts) {
      whole.set(part, at);
      at += part.length;
    }
    return whole;
  }

  async text(name) {
    const bytes = await this.read(name);
    if (!bytes) return null;
    if (bytes.length > MOST_TEXT) throw new Unreadable(`${name} is larger than 40 MB`);
    const utf16 = (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff);
    return new TextDecoder(utf16 ? (bytes[0] === 0xff ? "utf-16le" : "utf-16be") : "utf-8").decode(bytes);
  }
}
