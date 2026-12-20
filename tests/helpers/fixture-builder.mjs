import zlib from "node:zlib";

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[n] = c >>> 0;
  }
  return table;
})();

export function crc32(bytes) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) {
    c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
  }
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function u16(value) {
  const buf = Buffer.alloc(2);
  buf.writeUInt16LE(value >>> 0, 0);
  return buf;
}

function u32(value) {
  const buf = Buffer.alloc(4);
  buf.writeUInt32LE(value >>> 0, 0);
  return buf;
}

/**
 * Build a small ZIP archive with stored or deflated entries.
 * options:
 *   encrypted: set general-purpose bit 0
 *   zip64: "extra" | "sentinel"
 *   corruptCrc: name of entry whose CRC is wrong
 *   corruptDeflate: name of deflated entry whose compressed bytes are flipped
 *   methodOverride: compression method number written into headers
 *   flags: extra general purpose flags
 *   comment: EOCD archive comment
 */
export function makeZip(entries, options = {}) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const nameSet = new Set();
  for (const entry of entries) {
    const name = String(entry.name);
    if (nameSet.has(name)) throw new Error("duplicate fixture entry " + name);
    nameSet.add(name);
    const nameBytes = Buffer.from(name, "utf8");
    const raw = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(String(entry.data == null ? "" : entry.data), "utf8");
    const method = entry.method == null ? ((options.defaultMethod == null) ? 8 : options.defaultMethod) : entry.method;
    const compressed = method === 8 ? Buffer.from(zlib.deflateRawSync(raw)) : Buffer.from(raw);
    if (options.corruptDeflate === name && compressed.length > 0) {
      compressed[Math.floor(compressed.length / 2)] ^= 0xFF;
    }
    let storedCrc = crc32(raw);
    if (options.corruptCrc === name) storedCrc = (storedCrc ^ 0xFFFFFFFF) >>> 0;
    const compSize = compressed.length;
    let uncompSize = raw.length;
    let extra = Buffer.alloc(0);
    let versionNeeded = 20;
    if (options.zip64 === "extra") {
      extra = Buffer.concat([u16(0x0001), u16(0)]);
      versionNeeded = 45;
    } else if (options.zip64 === "sentinel") {
      versionNeeded = 45;
    }
    let flags = Number(options.flags || 0);
    if (options.encrypted) flags |= 0x0001;
    const methodWritten = options.methodOverride == null ? method : options.methodOverride;
    const versionWritten = options.versionNeeded == null ? versionNeeded : options.versionNeeded;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034B50, 0);
    local.writeUInt16LE(versionWritten, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(methodWritten, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0, 12);
    local.writeUInt32LE(storedCrc, 14);
    local.writeUInt32LE(options.zip64 === "sentinel" ? 0xFFFFFFFF : compSize, 18);
    local.writeUInt32LE(options.zip64 === "sentinel" ? 0xFFFFFFFF : uncompSize, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(extra.length, 28);

    localParts.push(local, nameBytes, extra, compressed);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014B50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(versionWritten, 6);
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(methodWritten, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0, 14);
    central.writeUInt32LE(storedCrc, 16);
    central.writeUInt32LE(options.zip64 === "sentinel" ? 0xFFFFFFFF : compSize, 20);
    central.writeUInt32LE(options.zip64 === "sentinel" ? 0xFFFFFFFF : uncompSize, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt16LE(extra.length, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, nameBytes, extra);

    offset += local.length + nameBytes.length + extra.length + compressed.length;
  }

  const centralDir = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054B50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralDir.length, 12);
  eocd.writeUInt32LE(offset, 16);
  const comment = Buffer.from(options.comment || "", "utf8");
  eocd.writeUInt16LE(comment.length, 20);
  return Buffer.concat([...localParts, centralDir, eocd, comment]);
}

export function documentXml(bodyXml) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:document xmlns:w="${WML}" xmlns:w14="${W14}" xmlns:w15="${W15}"><w:body>${bodyXml}</w:body></w:document>`;
}

export function commentsXml(comments) {
  const parts = comments.map((comment) => {
    const attrs = [
      `w:id="${comment.id}"`,
      `w:author="${comment.author || ""}"`,
      `w:date="${comment.date || ""}"`
    ];
    if (comment.done != null) attrs.push(`w:done="${comment.done}"`);
    const paragraphs = (Array.isArray(comment.paragraphs) ? comment.paragraphs : [comment.text || ""])
      .map((text, idx) => {
        const paraId = comment.paraIds && comment.paraIds[idx] ? ` w14:paraId="${comment.paraIds[idx]}"` : "";
        return `<w:p${paraId}><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
      }).join("");
    return `<w:comment ${attrs.join(" ")}>${paragraphs}</w:comment>`;
  }).join("");
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:comments xmlns:w="${WML}" xmlns:w14="${W14}">${parts}</w:comments>`;
}

export function commentsExtendedXml(entries) {
  const parts = entries.map((entry) =>
    `<w15:commentEx w15:paraId="${entry.paraId}" w15:done="${entry.done}"/>`
  ).join("");
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w15:commentsEx xmlns:w15="${W15}">${parts}</w15:commentsEx>`;
}

export function escapeXml(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function buildDocx(options = {}) {
  const bodyXml = options.bodyXml != null ? options.bodyXml : "";
  const deflate = options.deflate !== false;
  const entries = [
    { name: "[Content_Types].xml", method: 0, data: '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>' },
    { name: "_rels/.rels", method: 0, data: '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>' },
    { name: "word/document.xml", method: deflate ? 8 : 0, data: options.documentXml || documentXml(bodyXml) }
  ];
  if (options.comments != null) {
    const xml = typeof options.comments === "string" ? options.comments : commentsXml(options.comments);
    entries.push({ name: "word/comments.xml", method: deflate ? 8 : 0, data: xml });
  }
  if (options.commentsExtended != null) {
    const xml = typeof options.commentsExtended === "string" ? options.commentsExtended : commentsExtendedXml(options.commentsExtended);
    entries.push({ name: "word/commentsExtended.xml", method: 0, data: xml });
  }
  return makeZip(entries, options.zipOptions || {});
}

export function runXml(id, text, extra = "") {
  return `<w:r${extra}><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
}

export function delRunXml(id, text, author = "Maya Editor", date = "2026-12-18T10:01:00Z") {
  return `<w:del w:id="${id}" w:author="${escapeXml(author)}" w:date="${date}"><w:r><w:delText xml:space="preserve">${escapeXml(text)}</w:delText></w:r></w:del>`;
}

export function insRunXml(id, text, author = "Maya Editor", date = "2026-12-18T10:00:00Z") {
  return `<w:ins w:id="${id}" w:author="${escapeXml(author)}" w:date="${date}">${runXml(id, text)}</w:ins>`;
}
