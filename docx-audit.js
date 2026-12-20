(function (root, factory) {
  "use strict";
  var api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  if (root) root.ClearBriefDocxAudit = api;
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  var LIMITS = Object.freeze({
    maxFileBytes: 20 * 1024 * 1024,
    maxZipEntries: 2000,
    maxEntryBytes: 10 * 1024 * 1024,
    maxTotalXmlBytes: 30 * 1024 * 1024,
    maxXmlDepth: 120,
    maxXmlNodes: 300000,
    maxRevisions: 10000,
    maxComments: 5000,
    maxDiffTokensPerSide: 1500,
    maxDiffCells: 1500000
  });

  var WML_TRANSITIONAL = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var WML_STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main";
  var W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml";
  var XML_NS = "http://www.w3.org/XML/1998/namespace";
  var XMLNS_NS = "http://www.w3.org/2000/xmlns/";

  function AuditError(code, message, detail) {
    this.name = "AuditError";
    this.code = code;
    this.message = message;
    this.detail = detail || null;
  }
  AuditError.prototype = Object.create(Error.prototype);
  AuditError.prototype.constructor = AuditError;

  function fail(code, message, detail) {
    throw new AuditError(code, message, detail);
  }

  function toBytes(value) {
    if (value instanceof Uint8Array) return value;
    if (value instanceof ArrayBuffer) return new Uint8Array(value);
    if (value && value.buffer instanceof ArrayBuffer) {
      return new Uint8Array(value.buffer, value.byteOffset || 0, value.byteLength);
    }
    return null;
  }

  function plural(count, singular, many) {
    return count === 1 ? singular : (many || singular + "s");
  }

  var CRC_TABLE = (function () {
    var table = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) {
        c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function bytesEqual(a, b) {
    if (a.length !== b.length) return false;
    for (var i = 0; i < a.length; i++) {
      if (a[i] !== b[i]) return false;
    }
    return true;
  }

  function isOleContainer(bytes) {
    var magic = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    if (bytes.length < magic.length) return false;
    for (var i = 0; i < magic.length; i++) {
      if (bytes[i] !== magic[i]) return false;
    }
    return true;
  }

  function decodeUtf8Name(bytes) {
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch (err) {
      fail("corrupt_archive", "An archive entry name is not valid UTF-8.");
    }
  }

  function parseZip(rawBytes) {
    var bytes = toBytes(rawBytes);
    if (!bytes) fail("corrupt_archive", "The supplied value is not a byte array.");
    if (bytes.length === 0) fail("corrupt_archive", "The file is empty.");
    if (bytes.length > LIMITS.maxFileBytes) {
      fail("limit_exceeded", "The file is larger than the 20 MB local audit limit.");
    }
    if (isOleContainer(bytes)) {
      fail("encrypted_archive", "The file is a password-protected Office container rather than a plain DOCX ZIP archive. Save an unprotected DOCX copy.");
    }
    if (bytes.length < 22) fail("corrupt_archive", "The file is too small to be a DOCX archive.");

    var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    function u16(offset) { return view.getUint16(offset, true); }
    function u32(offset) { return view.getUint32(offset, true); }

    var eocd = -1;
    var minPos = Math.max(0, bytes.length - 22 - 0xFFFF);
    for (var pos = bytes.length - 22; pos >= minPos; pos--) {
      if (u32(pos) === 0x06054B50 && pos + 22 + u16(pos + 20) === bytes.length) {
        eocd = pos;
        break;
      }
    }
    if (eocd < 0) {
      fail("corrupt_archive", "No ZIP end-of-central-directory record was found. The file may be truncated or damaged.");
    }
    if (eocd >= 20 && u32(eocd - 20) === 0x07064B50) {
      fail("zip64_unsupported", "ZIP64 archives are not supported. Re-save the document as a standard DOCX.");
    }

    var diskNumber = u16(eocd + 4);
    var cdDisk = u16(eocd + 6);
    var entriesOnDisk = u16(eocd + 8);
    var entriesTotal = u16(eocd + 10);
    var cdSize = u32(eocd + 12);
    var cdOffset = u32(eocd + 16);

    if (diskNumber === 0xFFFF || cdDisk === 0xFFFF || entriesOnDisk === 0xFFFF ||
        entriesTotal === 0xFFFF || cdSize === 0xFFFFFFFF || cdOffset === 0xFFFFFFFF) {
      fail("zip64_unsupported", "ZIP64 archives are not supported. Re-save the document as a standard DOCX.");
    }
    if (diskNumber !== 0 || cdDisk !== 0 || entriesOnDisk !== entriesTotal) {
      fail("unsupported_archive", "Multi-volume ZIP archives are not supported.");
    }
    if (entriesTotal > LIMITS.maxZipEntries) {
      fail("limit_exceeded", "The archive has more than " + LIMITS.maxZipEntries + " entries.");
    }
    if (cdOffset > bytes.length || cdSize > bytes.length || cdOffset + cdSize > eocd) {
      fail("corrupt_archive", "The ZIP central directory lies outside the file.");
    }
    if (cdSize < entriesTotal * 46) {
      fail("corrupt_archive", "The ZIP central directory is smaller than its entry count requires.");
    }

    var entries = [];
    var byName = Object.create(null);
    var cursor = cdOffset;
    var cdEnd = cdOffset + cdSize;

    for (var index = 0; index < entriesTotal; index++) {
      if (cursor + 46 > cdEnd || u32(cursor) !== 0x02014B50) {
        fail("corrupt_archive", "The ZIP central directory is damaged at entry " + (index + 1) + ".");
      }
      var versionNeeded = u16(cursor + 6);
      var flags = u16(cursor + 8);
      var method = u16(cursor + 10);
      var crc = u32(cursor + 16);
      var compSize = u32(cursor + 20);
      var uncompSize = u32(cursor + 24);
      var nameLen = u16(cursor + 28);
      var extraLen = u16(cursor + 30);
      var commentLen = u16(cursor + 32);
      var diskStart = u16(cursor + 34);
      var localOffset = u32(cursor + 42);
      var headerEnd = cursor + 46;
      var entryEnd = headerEnd + nameLen + extraLen + commentLen;
      if (entryEnd > cdEnd) fail("corrupt_archive", "A ZIP central directory entry is truncated.");
      if (nameLen === 0) fail("corrupt_archive", "A ZIP entry has an empty name.");
      var nameBytes = bytes.subarray(headerEnd, headerEnd + nameLen);
      var name = decodeUtf8Name(nameBytes);
      if (name.indexOf("\0") !== -1) fail("corrupt_archive", "A ZIP entry name contains a null character.");
      if (name.charAt(0) === "/" || name.indexOf("\\") !== -1 || name.split("/").indexOf("..") !== -1) {
        fail("corrupt_archive", "The archive contains an unsafe entry path.");
      }
      if ((flags & 0x0001) !== 0 || (flags & 0x0040) !== 0) {
        fail("encrypted_archive", "The DOCX archive is encrypted. Remove the password protection and save a plain DOCX copy.");
      }
      if ((flags & 0x2000) === 0 && diskStart !== 0) {
        fail("unsupported_archive", "Multi-volume ZIP archives are not supported.");
      }
      if (diskStart !== 0) fail("unsupported_archive", "Multi-volume ZIP archives are not supported.");

      var extraStart = headerEnd + nameLen;
      var extraEnd = extraStart + extraLen;
      var p = extraStart;
      while (p < extraEnd) {
        if (p + 4 > extraEnd) fail("corrupt_archive", "A ZIP extra field is truncated.");
        var fieldId = u16(p);
        var fieldSize = u16(p + 2);
        p += 4;
        if (p + fieldSize > extraEnd) fail("corrupt_archive", "A ZIP extra field exceeds its record.");
        if (fieldId === 0x0001) {
          fail("zip64_unsupported", "ZIP64 archives are not supported. Re-save the document as a standard DOCX.");
        }
        if (fieldId === 0x9901) {
          fail("encrypted_archive", "The DOCX archive uses AES encryption. Save an unprotected DOCX copy.");
        }
        p += fieldSize;
      }

      if (compSize === 0xFFFFFFFF || uncompSize === 0xFFFFFFFF || localOffset === 0xFFFFFFFF) {
        fail("zip64_unsupported", "ZIP64 archives are not supported. Re-save the document as a standard DOCX.");
      }
      if (versionNeeded >= 45) {
        fail("zip64_unsupported", "ZIP64 archives are not supported. Re-save the document as a standard DOCX.");
      }
      if (method !== 0 && method !== 8) {
        fail("unsupported_compression", "Archive entry " + name + " uses compression method " + method + ". Only stored and deflate entries are supported.");
      }
      if (method === 0 && compSize !== uncompSize) {
        fail("corrupt_archive", "A stored archive entry has mismatched compressed and uncompressed sizes.");
      }
      if (uncompSize > LIMITS.maxEntryBytes) {
        fail("limit_exceeded", "Archive entry " + name + " expands beyond the 10 MB entry limit.");
      }
      if (name.charAt(name.length - 1) === "/" && uncompSize !== 0) {
        fail("corrupt_archive", "A directory entry in the archive carries file data.");
      }

      if (localOffset + 30 > cdOffset || localOffset + 30 > bytes.length) {
        fail("corrupt_archive", "A ZIP local entry header lies outside the archive data.");
      }
      if (u32(localOffset) !== 0x04034B50) {
        fail("corrupt_archive", "A ZIP local entry header signature is missing.");
      }
      var localFlags = u16(localOffset + 6);
      var localMethod = u16(localOffset + 8);
      if ((localFlags & 0x0001) !== 0 || (localFlags & 0x0040) !== 0) {
        fail("encrypted_archive", "The DOCX archive is encrypted. Remove the password protection and save a plain DOCX copy.");
      }
      if (localMethod !== method) {
        fail("corrupt_archive", "Local and central ZIP headers disagree on the compression method.");
      }
      var localNameLen = u16(localOffset + 26);
      var localExtraLen = u16(localOffset + 28);
      var localNameStart = localOffset + 30;
      var localNameEnd = localNameStart + localNameLen;
      if (localNameEnd + localExtraLen > bytes.length || localNameLen !== nameLen) {
        fail("corrupt_archive", "A ZIP local entry header name length is invalid.");
      }
      if (!bytesEqual(bytes.subarray(localNameStart, localNameEnd), nameBytes)) {
        fail("corrupt_archive", "Local and central ZIP headers disagree on the entry name.");
      }
      var dataStart = localNameEnd + localExtraLen;
      var dataEnd = dataStart + compSize;
      if (dataEnd > cdOffset || dataEnd > bytes.length) {
        fail("corrupt_archive", "A ZIP entry data range lies outside the archive data.");
      }
      if (byName[name]) {
        fail("corrupt_archive", "The archive contains duplicate entry name " + name + ".");
      }

      var entry = {
        name: name,
        method: method,
        crc: crc,
        compressedSize: compSize,
        uncompressedSize: uncompSize,
        dataStart: dataStart,
        dataEnd: dataEnd,
        flags: flags
      };
      byName[name] = entry;
      entries.push(entry);
      cursor = entryEnd;
    }

    if (cursor !== cdEnd) {
      fail("corrupt_archive", "The ZIP central directory size does not match its entries.");
    }

    var ranges = entries.map(function (entry) {
      return { start: entry.dataStart, end: entry.dataEnd, name: entry.name };
    }).sort(function (a, b) { return a.start - b.start; });
    for (var r = 1; r < ranges.length; r++) {
      if (ranges[r].start < ranges[r - 1].end) {
        fail("corrupt_archive", "Archive entries overlap in the file.");
      }
    }

    return { entries: entries, byName: byName };
  }

  async function inflateRaw(compressed, expectedSize, maxBytes) {
    if (typeof DecompressionStream !== "function") {
      fail("deflate_unsupported", "This browser does not provide DecompressionStream for compressed DOCX entries.");
    }
    var ds;
    try {
      ds = new DecompressionStream("deflate-raw");
    } catch (err) {
      fail("deflate_unsupported", "This browser does not support raw deflate decompression for DOCX entries.");
    }
    var reader = ds.readable.getReader();
    var writer = ds.writable.getWriter();
    var writeFailure = null;
    var writePromise = writer.write(compressed).then(function () {
      return writer.close();
    }).catch(function (err) {
      writeFailure = err;
    });

    var chunks = [];
    var total = 0;
    try {
      while (true) {
        var result = await reader.read();
        if (result.done) break;
        var chunk = result.value;
        total += chunk.length;
        if (total > maxBytes) {
          fail("limit_exceeded", "A compressed archive entry expands beyond the local audit limit.");
        }
        if (total > expectedSize) {
          fail("corrupt_archive", "A compressed archive entry expands beyond its recorded size.");
        }
        chunks.push(chunk);
      }
    } catch (err) {
      try { await reader.cancel(); } catch (ignore) {}
      try { await writer.abort(); } catch (ignore2) {}
      try { await writePromise; } catch (ignore3) {}
      if (err && err.name === "AuditError") throw err;
      fail("corrupt_archive", "A compressed archive entry could not be decompressed.");
    }
    await writePromise;
    if (writeFailure) fail("corrupt_archive", "A compressed archive entry could not be decompressed.");
    if (total !== expectedSize) {
      fail("corrupt_archive", "A decompressed archive entry does not match its recorded size.");
    }
    var output = new Uint8Array(total);
    var offset = 0;
    for (var c = 0; c < chunks.length; c++) {
      output.set(chunks[c], offset);
      offset += chunks[c].length;
    }
    return output;
  }

  async function extractEntry(bytes, entry, budget) {
    if (entry.uncompressedSize > budget.remaining) {
      fail("limit_exceeded", "Extracting " + entry.name + " would exceed the total XML extraction limit.");
    }
    var output;
    if (entry.method === 0) {
      output = bytes.subarray(entry.dataStart, entry.dataEnd);
      if (output.length !== entry.uncompressedSize) {
        fail("corrupt_archive", "A stored archive entry does not match its recorded size.");
      }
    } else {
      var maxForEntry = Math.min(LIMITS.maxEntryBytes, budget.remaining);
      output = await inflateRaw(bytes.subarray(entry.dataStart, entry.dataEnd), entry.uncompressedSize, maxForEntry);
    }
    if (crc32(output) !== entry.crc) {
      fail("corrupt_archive", "The CRC check failed for " + entry.name + ". The archive may be corrupted.");
    }
    budget.remaining -= output.length;
    return output;
  }

  function decodeXmlBytes(bytes, partName) {
    var encoding = "utf-8";
    var offset = 0;
    if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
      encoding = "utf-16le";
      offset = 2;
    } else if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
      encoding = "utf-16be";
      offset = 2;
    } else if (bytes.length >= 3 && bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) {
      offset = 3;
    }
    try {
      return new TextDecoder(encoding, { fatal: true }).decode(bytes.subarray(offset));
    } catch (err) {
      fail("corrupt_archive", partName + " is not valid " + encoding.toUpperCase() + " text.");
    }
  }

  function decodeEntities(value) {
    var out = "";
    var index = 0;
    while (true) {
      var amp = value.indexOf("&", index);
      if (amp === -1) {
        out += value.slice(index);
        break;
      }
      out += value.slice(index, amp);
      var semi = value.indexOf(";", amp + 1);
      if (semi === -1 || semi - amp > 16) fail("malformed_xml", "An XML entity reference is not terminated.");
      var entity = value.slice(amp + 1, semi);
      if (entity === "amp") out += "&";
      else if (entity === "lt") out += "<";
      else if (entity === "gt") out += ">";
      else if (entity === "quot") out += "\"";
      else if (entity === "apos") out += "'";
      else if (entity.charAt(0) === "#") {
        var codePoint;
        if (entity.charAt(1) === "x" || entity.charAt(1) === "X") {
          if (!/^#[xX][0-9A-Fa-f]+$/.test(entity)) fail("malformed_xml", "An XML numeric entity is invalid.");
          codePoint = parseInt(entity.slice(2), 16);
        } else {
          if (!/^#[0-9]+$/.test(entity)) fail("malformed_xml", "An XML numeric entity is invalid.");
          codePoint = parseInt(entity.slice(1), 10);
        }
        if (!isFinite(codePoint) || codePoint <= 0 || codePoint > 0x10FFFF || (codePoint >= 0xD800 && codePoint <= 0xDFFF)) {
          fail("malformed_xml", "An XML numeric entity is outside the valid Unicode range.");
        }
        out += String.fromCodePoint(codePoint);
      } else {
        fail("malformed_xml", "Unsupported XML entity reference: &" + entity.slice(0, 20) + ";");
      }
      index = semi + 1;
    }
    return out;
  }

  var NAME_RE = /^[A-Za-z_][A-Za-z0-9_.-]*(?::[A-Za-z_][A-Za-z0-9_.-]*)?$/;

  function splitQName(name) {
    var colon = name.indexOf(":");
    if (colon === -1) return { prefix: "", local: name };
    return { prefix: name.slice(0, colon), local: name.slice(colon + 1) };
  }

  function parseXml(input) {
    var text = String(input == null ? "" : input);
    if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
    if (text.trim() === "") fail("malformed_xml", "The XML part is empty.");
    if (/<!(?:DOCTYPE|ENTITY)\b/i.test(text)) {
      fail("unsupported_xml", "DOCTYPE and ENTITY declarations are not accepted in DOCX XML parts.");
    }

    var length = text.length;
    var pos = 0;
    var nodeCount = 0;
    var rootSeen = false;
    var documentNode = { type: "document", children: [], parent: null };
    var initialScope = Object.create(null);
    initialScope[""] = "";
    initialScope.xml = XML_NS;
    var stack = [{ node: documentNode, scope: initialScope }];

    function addNode(node) {
      nodeCount++;
      if (nodeCount > LIMITS.maxXmlNodes) {
        fail("limit_exceeded", "The XML part contains more than " + LIMITS.maxXmlNodes + " nodes.");
      }
      var parent = stack[stack.length - 1].node;
      node.parent = parent;
      parent.children.push(node);
    }

    function skipWs() {
      while (pos < length) {
        var c = text.charCodeAt(pos);
        if (c === 32 || c === 9 || c === 10 || c === 13) pos++;
        else break;
      }
    }

    function parseName() {
      var start = pos;
      while (pos < length) {
        var c = text.charAt(pos);
        if (c === " " || c === "\t" || c === "\n" || c === "\r" || c === "/" || c === ">" || c === "=") break;
        pos++;
      }
      var name = text.slice(start, pos);
      if (!name || !NAME_RE.test(name)) fail("malformed_xml", "An XML name is invalid near character " + start + ".");
      return name;
    }

    while (pos < length) {
      var lt = text.indexOf("<", pos);
      if (lt === -1) {
        var tail = text.slice(pos);
        if (stack.length > 1) {
          if (tail !== "") addNode({ type: "text", value: decodeEntities(tail) });
        } else if (tail.trim() !== "") {
          fail("malformed_xml", "Text appears outside the XML root element.");
        }
        break;
      }
      if (lt > pos) {
        var chunk = text.slice(pos, lt);
        if (stack.length > 1) {
          addNode({ type: "text", value: decodeEntities(chunk) });
        } else if (chunk.trim() !== "") {
          fail("malformed_xml", "Text appears outside the XML root element.");
        }
      }
      pos = lt;

      if (text.startsWith("<!--", pos)) {
        var commentEnd = text.indexOf("-->", pos + 4);
        if (commentEnd === -1) fail("malformed_xml", "An XML comment is not closed.");
        pos = commentEnd + 3;
        continue;
      }
      if (text.startsWith("<?", pos)) {
        var piEnd = text.indexOf("?>", pos + 2);
        if (piEnd === -1) fail("malformed_xml", "An XML processing instruction is not closed.");
        pos = piEnd + 2;
        continue;
      }
      if (text.startsWith("<![CDATA[", pos)) {
        var cdataEnd = text.indexOf("]]>", pos + 9);
        if (cdataEnd === -1) fail("malformed_xml", "An XML CDATA section is not closed.");
        if (stack.length <= 1) fail("malformed_xml", "CDATA appears outside the XML root element.");
        addNode({ type: "text", value: text.slice(pos + 9, cdataEnd) });
        pos = cdataEnd + 3;
        continue;
      }
      if (text.startsWith("</", pos)) {
        pos += 2;
        skipWs();
        var closingName = parseName();
        skipWs();
        if (text.charAt(pos) !== ">") fail("malformed_xml", "A closing XML tag is not terminated.");
        pos++;
        if (stack.length <= 1) fail("malformed_xml", "An unexpected closing tag appears: " + closingName + ".");
        var top = stack[stack.length - 1];
        if (top.node.name !== closingName) {
          fail("malformed_xml", "Closing tag " + closingName + " does not match opening tag " + top.node.name + ".");
        }
        stack.pop();
        continue;
      }
      if (text.startsWith("<!", pos)) {
        fail("unsupported_xml", "Unsupported XML declaration inside a DOCX part.");
      }

      pos++;
      var rawName = parseName();
      var attrs = [];
      var seenAttrs = Object.create(null);
      var selfClosing = false;
      while (true) {
        skipWs();
        if (pos >= length) fail("malformed_xml", "An opening XML tag is not terminated.");
        var ch = text.charAt(pos);
        if (ch === ">") {
          pos++;
          break;
        }
        if (ch === "/") {
          if (text.charAt(pos + 1) !== ">") fail("malformed_xml", "A self-closing XML tag is malformed.");
          pos += 2;
          selfClosing = true;
          break;
        }
        var attrName = parseName();
        skipWs();
        if (text.charAt(pos) !== "=") fail("malformed_xml", "An XML attribute is missing its equals sign.");
        pos++;
        skipWs();
        var quote = text.charAt(pos);
        if (quote !== "\"" && quote !== "'") fail("malformed_xml", "An XML attribute value is not quoted.");
        pos++;
        var valueEnd = text.indexOf(quote, pos);
        if (valueEnd === -1) fail("malformed_xml", "An XML attribute value is not closed.");
        var rawValue = text.slice(pos, valueEnd);
        if (rawValue.indexOf("<") !== -1) fail("malformed_xml", "An XML attribute value contains a raw less-than sign.");
        pos = valueEnd + 1;
        if (seenAttrs[attrName]) fail("malformed_xml", "An XML element repeats attribute " + attrName + ".");
        seenAttrs[attrName] = true;
        attrs.push({ name: attrName, value: decodeEntities(rawValue) });
      }

      var parentScope = stack[stack.length - 1].scope;
      var scope = Object.create(parentScope);
      var a;
      for (a = 0; a < attrs.length; a++) {
        var an = attrs[a].name;
        if (an === "xmlns") scope[""] = attrs[a].value;
        else if (an.indexOf("xmlns:") === 0) scope[an.slice(6)] = attrs[a].value;
      }

      var qn = splitQName(rawName);
      var elementNs = qn.prefix ? scope[qn.prefix] : scope[""];
      if (qn.prefix && (elementNs === undefined || elementNs === "")) {
        fail("malformed_xml", "Undeclared XML namespace prefix: " + qn.prefix + ".");
      }
      if (elementNs === undefined) elementNs = "";

      var resolvedAttrs = [];
      for (a = 0; a < attrs.length; a++) {
        var rawAttrName = attrs[a].name;
        if (rawAttrName === "xmlns" || rawAttrName.indexOf("xmlns:") === 0) continue;
        var aq = splitQName(rawAttrName);
        var attrNs = aq.prefix ? scope[aq.prefix] : "";
        if (aq.prefix && (attrNs === undefined || attrNs === "")) {
          fail("malformed_xml", "Undeclared XML attribute namespace prefix: " + aq.prefix + ".");
        }
        resolvedAttrs.push({ name: rawAttrName, prefix: aq.prefix, local: aq.local, ns: attrNs || "", value: attrs[a].value });
      }

      var depthLimit = stack.length;
      if (depthLimit > LIMITS.maxXmlDepth) {
        fail("limit_exceeded", "The XML part is nested deeper than " + LIMITS.maxXmlDepth + " levels.");
      }
      if (stack.length > 1 && stack[stack.length - 1].node.type === "document") {
        if (rootSeen) fail("malformed_xml", "The XML part contains more than one root element.");
        rootSeen = true;
      } else if (stack.length === 1) {
        if (rootSeen) fail("malformed_xml", "The XML part contains more than one root element.");
        rootSeen = true;
      }

      var node = {
        type: "element",
        name: rawName,
        prefix: qn.prefix,
        local: qn.local,
        ns: elementNs || "",
        attrs: resolvedAttrs,
        children: []
      };
      addNode(node);
      if (!selfClosing) {
        stack.push({ node: node, scope: scope });
      }
    }

    if (stack.length !== 1) {
      fail("malformed_xml", "The XML part has unclosed elements.");
    }
    if (!rootSeen || documentNode.children.length !== 1) {
      fail("malformed_xml", "The XML part must contain exactly one root element.");
    }
    return documentNode.children[0];
  }

  function isWmlNs(ns) {
    return ns === "" || ns === WML_TRANSITIONAL || ns === WML_STRICT;
  }

  function isWmlElement(node, local) {
    if (!node || node.type !== "element" || !isWmlNs(node.ns)) return false;
    return local ? node.local === local : true;
  }

  function getAttr(node, local) {
    if (!node || !node.attrs) return null;
    for (var i = 0; i < node.attrs.length; i++) {
      if (node.attrs[i].local === local) return node.attrs[i].value;
    }
    return null;
  }

  function elementChildren(node) {
    if (!node || !node.children) return [];
    var out = [];
    for (var i = 0; i < node.children.length; i++) {
      if (node.children[i].type === "element") out.push(node.children[i]);
    }
    return out;
  }

  function textOfElement(node) {
    var out = "";
    if (!node || !node.children) return out;
    for (var i = 0; i < node.children.length; i++) {
      if (node.children[i].type === "text") out += node.children[i].value;
    }
    return out;
  }

  var SKIP_PROPERTY_LOCALS = {
    pPr: true, rPr: true, tblPr: true, trPr: true, tcPr: true,
    sectPr: true, tblGrid: true, tblPrEx: true
  };
  var FORMAT_CHANGE_LOCALS = {
    rPrChange: true, pPrChange: true, tblPrChange: true, trPrChange: true,
    tcPrChange: true, sectPrChange: true, tblGridChange: true, numberingChange: true,
    tblPrExChange: true
  };
  var PROPERTY_MARK_LOCALS = {
    ins: true, del: true, cellIns: true, cellDel: true, cellMerge: true,
    moveFrom: true, moveTo: true
  };

  function scanPropertySubtree(node, limitations) {
    var kids = elementChildren(node);
    for (var i = 0; i < kids.length; i++) {
      var child = kids[i];
      if (!isWmlNs(child.ns)) {
        scanPropertySubtree(child, limitations);
        continue;
      }
      if (FORMAT_CHANGE_LOCALS[child.local]) {
        limitations.formattingChanges++;
        continue;
      }
      if (PROPERTY_MARK_LOCALS[child.local]) {
        limitations.propertyMarkRevisions++;
        continue;
      }
      scanPropertySubtree(child, limitations);
    }
  }

  function hasLaterCellSibling(node) {
    var parent = node.parent;
    if (!parent || !parent.children) return false;
    var seen = false;
    for (var i = 0; i < parent.children.length; i++) {
      var child = parent.children[i];
      if (child === node) {
        seen = true;
        continue;
      }
      if (!seen || child.type !== "element") continue;
      if (isWmlElement(child, "tc")) return true;
    }
    return false;
  }

  function emitText(state, ctx, value) {
    if (value === "") return;
    if (ctx.del === 0) state.accepted += value;
    if (ctx.ins === 0) state.rejected += value;
    if (state.revisionStack.length > 0) {
      state.revisionStack[state.revisionStack.length - 1].text += value;
    }
  }

  function extractDocument(root) {
    var body = null;
    var rootKids = elementChildren(root);
    for (var i = 0; i < rootKids.length; i++) {
      if (isWmlElement(rootKids[i], "body")) {
        body = rootKids[i];
        break;
      }
    }
    if (!body) fail("malformed_xml", "word/document.xml has no w:body element.");

    var state = {
      accepted: "",
      rejected: "",
      revisions: [],
      revisionStack: [],
      referencedCommentIds: Object.create(null),
      commentRangeStarts: Object.create(null),
      commentRangeEnds: Object.create(null),
      commentReferences: Object.create(null),
      limitations: { moveRevisions: 0, formattingChanges: 0, propertyMarkRevisions: 0 }
    };

    function walkChildren(node, ctx) {
      for (var c = 0; c < node.children.length; c++) {
        if (node.children[c].type === "element") walk(node.children[c], ctx);
      }
    }

    function walk(node, ctx) {
      var loc = node.local;
      if (isWmlNs(node.ns)) {
        if (loc === "drawing" || loc === "pict") return;
        if (SKIP_PROPERTY_LOCALS[loc]) {
          scanPropertySubtree(node, state.limitations);
          return;
        }
        if (loc === "ins" || loc === "del") {
          if (state.revisions.length >= LIMITS.maxRevisions) {
            fail("limit_exceeded", "The document has more than " + LIMITS.maxRevisions + " tracked revisions.");
          }
          var type = loc === "ins" ? "insertion" : "deletion";
          var revision = {
            index: state.revisions.length + 1,
            type: type,
            element: loc,
            id: getAttr(node, "id"),
            author: getAttr(node, "author") || "",
            date: getAttr(node, "date") || "",
            depth: state.revisionStack.length + 1,
            parentIndex: state.revisionStack.length ? state.revisionStack[state.revisionStack.length - 1].index : null,
            text: ""
          };
          state.revisions.push(revision);
          state.revisionStack.push(revision);
          var revisionCtx = {
            ins: ctx.ins + (type === "insertion" ? 1 : 0),
            del: ctx.del + (type === "deletion" ? 1 : 0)
          };
          walkChildren(node, revisionCtx);
          state.revisionStack.pop();
          return;
        }
        if (loc === "moveFrom" || loc === "moveTo") {
          state.limitations.moveRevisions++;
          var moveCtx = {
            ins: ctx.ins + (loc === "moveTo" ? 1 : 0),
            del: ctx.del + (loc === "moveFrom" ? 1 : 0)
          };
          walkChildren(node, moveCtx);
          return;
        }
        if (loc === "t" || loc === "delText") {
          var raw = textOfElement(node);
          if (raw) emitText(state, ctx, raw);
          return;
        }
        if (loc === "tab" || loc === "ptab") {
          emitText(state, ctx, "\t");
          return;
        }
        if (loc === "br" || loc === "cr") {
          emitText(state, ctx, "\n");
          return;
        }
        if (loc === "noBreakHyphen") {
          emitText(state, ctx, "-");
          return;
        }
        if (loc === "softHyphen" || loc === "instrText" || loc === "delInstrText") return;
        if (loc === "commentRangeStart") {
          var startId = getAttr(node, "id");
          if (startId !== null) {
            state.commentRangeStarts[startId] = true;
            state.referencedCommentIds[startId] = true;
          }
          return;
        }
        if (loc === "commentRangeEnd") {
          var endId = getAttr(node, "id");
          if (endId !== null) {
            state.commentRangeEnds[endId] = true;
            state.referencedCommentIds[endId] = true;
          }
          return;
        }
        if (loc === "commentReference") {
          var refId = getAttr(node, "id");
          if (refId !== null) {
            state.commentReferences[refId] = true;
            state.referencedCommentIds[refId] = true;
          }
          return;
        }
        if (loc === "p") {
          walkChildren(node, ctx);
          emitText(state, ctx, "\n");
          return;
        }
        if (loc === "tc") {
          walkChildren(node, ctx);
          if (hasLaterCellSibling(node)) emitText(state, ctx, "\t");
          return;
        }
      }
      walkChildren(node, ctx);
    }

    walkChildren(body, { ins: 0, del: 0 });

    return {
      acceptedText: state.accepted,
      rejectedText: state.rejected,
      revisions: state.revisions,
      referencedCommentIds: state.referencedCommentIds,
      commentRangeStarts: state.commentRangeStarts,
      commentRangeEnds: state.commentRangeEnds,
      commentReferences: state.commentReferences,
      limitations: state.limitations
    };
  }

  function extractCommentParagraphText(paragraph) {
    var out = "";
    function walk(node) {
      for (var i = 0; i < node.children.length; i++) {
        var child = node.children[i];
        if (child.type !== "element") continue;
        if (isWmlNs(child.ns)) {
          if (child.local === "pPr" || child.local === "rPr") continue;
          if (child.local === "t" || child.local === "delText") {
            out += textOfElement(child);
            continue;
          }
          if (child.local === "tab" || child.local === "ptab") {
            out += "\t";
            continue;
          }
          if (child.local === "br" || child.local === "cr") {
            out += "\n";
            continue;
          }
          if (child.local === "noBreakHyphen") {
            out += "-";
            continue;
          }
          if (child.local === "annotationRef" || child.local === "softHyphen") continue;
        }
        walk(child);
      }
    }
    walk(paragraph);
    return out;
  }

  function extractCommentText(commentNode) {
    var paragraphs = [];
    function find(node) {
      var kids = elementChildren(node);
      for (var i = 0; i < kids.length; i++) {
        if (isWmlElement(kids[i], "p")) paragraphs.push(extractCommentParagraphText(kids[i]));
        else find(kids[i]);
      }
    }
    find(commentNode);
    return paragraphs.join("\n");
  }

  function collectParaIds(node) {
    var ids = [];
    function find(current) {
      if (current.type === "element" && current.local === "paraId") {
        // paraId is an attribute, not an element; kept for clarity.
      }
      if (current.type === "element") {
        for (var a = 0; a < current.attrs.length; a++) {
          if (current.attrs[a].local === "paraId" && current.attrs[a].value) {
            ids.push(current.attrs[a].value);
          }
        }
      }
      if (current.children) {
        for (var i = 0; i < current.children.length; i++) find(current.children[i]);
      }
    }
    find(node);
    return ids;
  }

  function extractCommentsExtended(root) {
    var map = Object.create(null);
    function walk(node) {
      if (node.type === "element" && node.local === "commentEx") {
        var paraId = getAttr(node, "paraId");
        var done = getAttr(node, "done");
        if (paraId) {
          map[paraId] = done === "1" || done === "true" || done === "on";
        }
      }
      if (node.children) {
        for (var i = 0; i < node.children.length; i++) walk(node.children[i]);
      }
    }
    walk(root);
    return map;
  }

  function extractComments(root, extendedMap, referencedIds) {
    var commentNodes = elementChildren(root).filter(function (child) {
      return isWmlElement(child, "comment");
    });
    if (commentNodes.length > LIMITS.maxComments) {
      fail("limit_exceeded", "The document has more than " + LIMITS.maxComments + " comments.");
    }
    var comments = [];
    commentNodes.forEach(function (node, idx) {
      var id = getAttr(node, "id");
      if (id === null) id = String(idx);
      var author = getAttr(node, "author") || "";
      var date = getAttr(node, "date") || "";
      var text = extractCommentText(node);
      var doneAttr = getAttr(node, "done");
      var resolved = doneAttr === "1" || doneAttr === "true" || doneAttr === "on";
      if (!resolved && extendedMap) {
        var paraIds = collectParaIds(node);
        for (var p = 0; p < paraIds.length; p++) {
          if (extendedMap[paraIds[p]] === true) {
            resolved = true;
            break;
          }
        }
      }
      comments.push({
        id: id,
        author: author,
        date: date,
        text: text,
        resolved: resolved,
        referenced: referencedIds[id] === true
      });
    });
    return comments;
  }

  async function analyzeDocx(rawBytes, options) {
    var opts = options || {};
    var bytes = toBytes(rawBytes);
    var zip = parseZip(bytes);
    var budget = { remaining: LIMITS.maxTotalXmlBytes };
    var stats = {
      fileName: opts.name || "",
      fileBytes: bytes.length,
      entryCount: zip.entries.length,
      compression: { stored: 0, deflate: 0 },
      extractedBytes: 0,
      extractedParts: {},
      hasCommentsPart: false,
      hasCommentsExtendedPart: false
    };
    zip.entries.forEach(function (entry) {
      if (entry.method === 0) stats.compression.stored++;
      else if (entry.method === 8) stats.compression.deflate++;
    });

    async function extractPart(name) {
      var entry = zip.byName[name];
      if (!entry) return null;
      var partBytes = await extractEntry(bytes, entry, budget);
      stats.extractedBytes += partBytes.length;
      stats.extractedParts[name] = partBytes.length;
      return decodeXmlBytes(partBytes, name);
    }

    var documentXml = await extractPart("word/document.xml");
    if (documentXml === null) {
      fail("missing_document", "The DOCX archive has no word/document.xml main document part.");
    }
    var documentRoot = parseXml(documentXml);
    if (!isWmlElement(documentRoot, "document")) {
      fail("malformed_xml", "word/document.xml does not have a w:document root element.");
    }
    var document = extractDocument(documentRoot);

    var comments = [];
    var commentsRootNode = null;
    if (zip.byName["word/comments.xml"]) {
      stats.hasCommentsPart = true;
      var commentsXml = await extractPart("word/comments.xml");
      commentsRootNode = parseXml(commentsXml);
      if (!isWmlElement(commentsRootNode, "comments")) {
        fail("malformed_xml", "word/comments.xml does not have a w:comments root element.");
      }
    }

    var extendedMap = null;
    if (zip.byName["word/commentsExtended.xml"]) {
      stats.hasCommentsExtendedPart = true;
      var extendedXml = await extractPart("word/commentsExtended.xml");
      var extendedRoot = parseXml(extendedXml);
      if (extendedRoot.local !== "commentsEx" || (extendedRoot.ns !== "" && extendedRoot.ns !== W15_NS)) {
        fail("malformed_xml", "word/commentsExtended.xml does not have a w15:commentsEx root element.");
      }
      extendedMap = extractCommentsExtended(extendedRoot);
    }

    if (commentsRootNode) {
      comments = extractComments(commentsRootNode, extendedMap, document.referencedCommentIds);
    }

    var authorCounts = Object.create(null);
    document.revisions.forEach(function (revision) {
      var author = revision.author || "Unspecified";
      authorCounts[author] = (authorCounts[author] || 0) + 1;
    });
    var authors = Object.keys(authorCounts).sort().map(function (author) {
      return { author: author, count: authorCounts[author] };
    });
    var insertionCount = 0;
    var deletionCount = 0;
    var nestedCount = 0;
    document.revisions.forEach(function (revision) {
      if (revision.type === "insertion") insertionCount++;
      else deletionCount++;
      if (revision.depth > 1) nestedCount++;
    });

    var resolvedCount = 0;
    var referencedCount = 0;
    var orphanCount = 0;
    comments.forEach(function (comment) {
      if (comment.resolved) resolvedCount++;
      if (comment.referenced) referencedCount++;
      else orphanCount++;
    });

    return {
      fileName: opts.name || "",
      acceptedText: document.acceptedText,
      rejectedText: document.rejectedText,
      revisions: document.revisions,
      revisionSummary: {
        total: document.revisions.length,
        insertions: insertionCount,
        deletions: deletionCount,
        nested: nestedCount,
        authors: authors
      },
      comments: comments,
      commentsPartPresent: stats.hasCommentsPart,
      commentsExtendedPartPresent: stats.hasCommentsExtendedPart,
      commentSummary: {
        total: comments.length,
        resolved: resolvedCount,
        unresolved: comments.length - resolvedCount,
        referenced: referencedCount,
        orphan: orphanCount
      },
      referencedCommentIds: Object.keys(document.referencedCommentIds).sort(),
      limitations: document.limitations,
      archive: stats
    };
  }

  var HEADER_ALIASES = {
    line: ["line", "line_number", "line number", "ln", "paragraph"],
    before: ["before", "old", "original", "from", "find"],
    after: ["after", "new", "replacement", "to", "replace"],
    rule: ["rule", "category", "type", "note", "reason"]
  };

  function buildFirstDifference(a, b, index) {
    var line = 1;
    var column = 1;
    for (var i = 0; i < index; i++) {
      if (a.charCodeAt(i) === 10) {
        line++;
        column = 1;
      } else {
        column++;
      }
    }
    var contextBefore = 36;
    var contextAfter = 64;
    var start = Math.max(0, index - contextBefore);
    var aEnd = Math.min(a.length, index + contextAfter);
    var bEnd = Math.min(b.length, index + contextAfter);
    return {
      index: index,
      line: line,
      column: column,
      revisedSnippet: a.slice(start, aEnd),
      cleanSnippet: b.slice(start, bEnd),
      revisedTail: a.slice(index, index + contextAfter),
      cleanTail: b.slice(index, index + contextAfter)
    };
  }

  function tokenizeForDiff(text) {
    return text.match(/\s+|[^\s]+/g) || [];
  }

  function lcsLength(a, b) {
    if (a.length < b.length) {
      var swap = a;
      a = b;
      b = swap;
    }
    var prev = new Uint32Array(b.length + 1);
    var cur = new Uint32Array(b.length + 1);
    for (var i = 1; i <= a.length; i++) {
      var ai = a[i - 1];
      cur[0] = 0;
      for (var j = 1; j <= b.length; j++) {
        if (ai === b[j - 1]) cur[j] = prev[j - 1] + 1;
        else cur[j] = prev[j] >= cur[j - 1] ? prev[j] : cur[j - 1];
      }
      var tmp = prev;
      prev = cur;
      cur = tmp;
    }
    return prev[b.length];
  }

  function compareTexts(revisedText, cleanText) {
    var a = String(revisedText == null ? "" : revisedText);
    var b = String(cleanText == null ? "" : cleanText);
    if (a === b) {
      return {
        match: true,
        mismatchCount: 0,
        mismatchUnit: "tokens",
        approximate: false,
        limited: false,
        firstDifference: null,
        revisedLength: a.length,
        cleanLength: b.length
      };
    }
    var minLen = Math.min(a.length, b.length);
    var charPrefix = 0;
    while (charPrefix < minLen && a.charCodeAt(charPrefix) === b.charCodeAt(charPrefix)) charPrefix++;
    var firstDifference = buildFirstDifference(a, b, charPrefix);

    var tokensA = tokenizeForDiff(a);
    var tokensB = tokenizeForDiff(b);
    var tPrefix = 0;
    while (tPrefix < tokensA.length && tPrefix < tokensB.length && tokensA[tPrefix] === tokensB[tPrefix]) tPrefix++;
    var tSuffix = 0;
    while (tSuffix < tokensA.length - tPrefix && tSuffix < tokensB.length - tPrefix &&
           tokensA[tokensA.length - 1 - tSuffix] === tokensB[tokensB.length - 1 - tSuffix]) {
      tSuffix++;
    }
    var midA = tokensA.slice(tPrefix, tokensA.length - tSuffix);
    var midB = tokensB.slice(tPrefix, tokensB.length - tSuffix);

    var mismatchCount;
    var unit = "tokens";
    var approximate = false;
    var limited = false;
    if (midA.length === 0 || midB.length === 0) {
      mismatchCount = midA.length + midB.length;
    } else if (midA.length <= LIMITS.maxDiffTokensPerSide && midB.length <= LIMITS.maxDiffTokensPerSide &&
               midA.length * midB.length <= LIMITS.maxDiffCells) {
      var lcs = lcsLength(midA, midB);
      mismatchCount = midA.length + midB.length - 2 * lcs;
    } else {
      var charSuffix = 0;
      while (charSuffix < minLen - charPrefix &&
             a.charCodeAt(a.length - 1 - charSuffix) === b.charCodeAt(b.length - 1 - charSuffix)) {
        charSuffix++;
      }
      var diffA = a.length - charPrefix - charSuffix;
      var diffB = b.length - charPrefix - charSuffix;
      mismatchCount = diffA + diffB;
      unit = "characters";
      approximate = true;
      limited = true;
    }
    return {
      match: false,
      mismatchCount: mismatchCount,
      mismatchUnit: unit,
      approximate: approximate,
      limited: limited,
      firstDifference: firstDifference,
      revisedLength: a.length,
      cleanLength: b.length
    };
  }

  function parseChangeLog(csvText) {
    var input = String(csvText == null ? "" : csvText);
    if (input.charCodeAt(0) === 0xFEFF) input = input.slice(1);
    if (input.trim() === "") {
      return { empty: true, headerError: null, headers: [], rows: [], errors: [] };
    }
    var records = [];
    var fields = [];
    var field = "";
    var inQuotes = false;
    var justClosed = false;
    var line = 1;
    var recordStartLine = 1;
    var errors = [];
    var i = 0;

    function pushField() {
      fields.push(field);
      field = "";
      justClosed = false;
    }
    function pushRecord() {
      pushField();
      records.push({ fields: fields, line: recordStartLine });
      fields = [];
    }

    while (i < input.length) {
      var ch = input[i];
      if (inQuotes) {
        if (ch === "\"") {
          if (input[i + 1] === "\"") {
            field += "\"";
            i += 2;
            continue;
          }
          inQuotes = false;
          justClosed = true;
          i++;
          continue;
        }
        if (ch === "\n") line++;
        field += ch;
        i++;
        continue;
      }
      if (justClosed) {
        if (ch === " " || ch === "\t") {
          i++;
          continue;
        }
        if (ch === ",") {
          pushField();
          i++;
          continue;
        }
        if (ch === "\r" || ch === "\n") {
          if (ch === "\r" && input[i + 1] === "\n") i++;
          pushRecord();
          i++;
          line++;
          recordStartLine = line;
          continue;
        }
        errors.push({ line: recordStartLine, message: "Unexpected character after a closing quote" });
        justClosed = false;
        field += ch;
        i++;
        continue;
      }
      if (ch === "\"") {
        if (field === "") {
          inQuotes = true;
          i++;
          continue;
        }
        errors.push({ line: recordStartLine, message: "A quote appears inside an unquoted field" });
        field += ch;
        i++;
        continue;
      }
      if (ch === ",") {
        pushField();
        i++;
        continue;
      }
      if (ch === "\r" || ch === "\n") {
        if (ch === "\r" && input[i + 1] === "\n") i++;
        pushRecord();
        i++;
        line++;
        recordStartLine = line;
        continue;
      }
      field += ch;
      i++;
    }
    if (inQuotes) {
      errors.push({ line: recordStartLine, message: "Unterminated quoted field" });
    }
    if (inQuotes || justClosed || field !== "" || fields.length > 0) {
      pushRecord();
    }

    var cleanRecords = [];
    for (var r = 0; r < records.length; r++) {
      var rec = records[r];
      var allEmpty = true;
      for (var f = 0; f < rec.fields.length; f++) {
        if (rec.fields[f].trim() !== "") {
          allEmpty = false;
          break;
        }
      }
      if (!allEmpty) cleanRecords.push(rec);
    }
    if (cleanRecords.length === 0) {
      return { empty: true, headerError: null, headers: [], rows: [], errors: errors };
    }

    var headerFields = cleanRecords[0].fields.map(function (name) {
      return String(name).trim().toLowerCase();
    });
    var indices = {};
    var canonicalNames = ["line", "before", "after", "rule"];
    canonicalNames.forEach(function (canonical) {
      var aliases = HEADER_ALIASES[canonical];
      indices[canonical] = -1;
      for (var h = 0; h < headerFields.length; h++) {
        if (aliases.indexOf(headerFields[h]) !== -1) {
          indices[canonical] = h;
          break;
        }
      }
    });
    var missingRequired = [];
    if (indices.before === -1) missingRequired.push("before");
    if (indices.after === -1) missingRequired.push("after");
    if (missingRequired.length > 0) {
      return {
        empty: false,
        headerError: "Change log is missing required column(s): " + missingRequired.join(", ") + ". Expected header: line,before,after,rule or compatible names.",
        headers: headerFields,
        rows: [],
        errors: errors
      };
    }

    var rows = [];
    for (var k = 1; k < cleanRecords.length; k++) {
      var rowRecord = cleanRecords[k];
      var columnCountError = null;
      if (rowRecord.fields.length !== headerFields.length) {
        columnCountError = "Expected " + headerFields.length + " columns but found " + rowRecord.fields.length;
      }
      var valueAt = function (name) {
        var idx = indices[name];
        return idx >= 0 && idx < rowRecord.fields.length ? rowRecord.fields[idx] : "";
      };
      rows.push({
        rowNumber: rows.length + 1,
        csvLine: rowRecord.line,
        columnCountError: columnCountError,
        line: valueAt("line").trim(),
        before: valueAt("before"),
        after: valueAt("after"),
        rule: valueAt("rule").trim()
      });
    }
    return {
      empty: false,
      headerError: null,
      headers: headerFields,
      rows: rows,
      errors: errors
    };
  }

  function lineNumberAt(text, index) {
    var line = 1;
    var limit = Math.max(0, Math.min(index, text.length));
    for (var i = 0; i < limit; i++) {
      if (text.charCodeAt(i) === 10) line++;
    }
    return line;
  }

  function inputNeededFromError(base, err, fileName) {
    var code = err && err.code ? err.code : "parse_error";
    var message = err && err.message ? err.message : "The supplied file could not be parsed safely.";
    if (!(err instanceof AuditError) && !(err && err.code)) {
      message = "The supplied file could not be parsed safely.";
    }
    base.status = "input_needed";
    base.statusTitle = "INPUT NEEDED";
    base.summary = (fileName ? fileName + ": " : "") + message + " No pass or fail result is shown.";
    base.errors.push({ code: code, file: fileName || "", message: message });
    base.issues = [];
    return base;
  }

  function emptyResult() {
    return {
      status: "input_needed",
      statusTitle: "INPUT NEEDED",
      summary: "",
      errors: [],
      issues: [],
      limitations: [],
      skippedChecks: [],
      limits: LIMITS,
      revised: null,
      clean: null,
      archive: null,
      cleanArchive: null,
      revisions: [],
      revisionSummary: { total: 0, insertions: 0, deletions: 0, nested: 0, authors: [] },
      comments: [],
      commentSummary: { total: 0, resolved: 0, unresolved: 0, referenced: 0, orphan: 0 },
      commentsPartPresent: false,
      log: {
        provided: false, usable: false, headerError: null, errors: [],
        rows: [], verifiedRows: [], flaggedRows: [], totalRows: 0
      },
      unloggedComputed: false,
      unloggedRevisions: [],
      cleanComparison: {
        provided: false, match: null, mismatchCount: null, mismatchUnit: null,
        approximate: false, limited: false, firstDifference: null,
        revisedLength: null, cleanLength: null
      }
    };
  }

  async function auditDocx(request) {
    var req = request || {};
    var revisedSupplied = req.revisedBytes != null;
    var cleanSupplied = req.cleanBytes != null;
    var revisedBytes = revisedSupplied ? toBytes(req.revisedBytes) : null;
    var cleanBytes = cleanSupplied ? toBytes(req.cleanBytes) : null;
    var revisedName = String(req.revisedName || "revised.docx");
    var cleanName = String(req.cleanName || "clean.docx");
    var logText = req.logText == null ? "" : String(req.logText);
    var result = emptyResult();

    if (!revisedSupplied) {
      result.errors.push({ code: "missing_revised", file: revisedName, message: "A revised DOCX file is required." });
      result.summary = "Load a revised DOCX file with tracked changes to start the audit.";
      return result;
    }
    if (!revisedBytes || revisedBytes.length === 0) {
      return inputNeededFromError(result, new AuditError("corrupt_archive", "The revised DOCX file is empty."), revisedName);
    }

    try {
      result.revised = await analyzeDocx(revisedBytes, { name: revisedName });
    } catch (err) {
      return inputNeededFromError(result, err, revisedName);
    }
    result.archive = result.revised.archive;

    if (cleanSupplied) {
      if (!cleanBytes || cleanBytes.length === 0) {
        return inputNeededFromError(result, new AuditError("corrupt_archive", "The clean copy DOCX is empty."), cleanName);
      }
      try {
        result.clean = await analyzeDocx(cleanBytes, { name: cleanName });
        result.cleanArchive = result.clean.archive;
      } catch (err) {
        return inputNeededFromError(result, err, cleanName);
      }
    }

    var revised = result.revised;
    var revisions = revised.revisions;
    result.revisions = revisions;
    result.revisionSummary = revised.revisionSummary;
    result.comments = revised.comments;
    result.commentSummary = revised.commentSummary;
    result.commentsPartPresent = revised.commentsPartPresent;

    var limitations = [];
    if (revised.limitations.moveRevisions > 0) {
      limitations.push({
        code: "move_revisions",
        message: "Move revisions (w:moveFrom or w:moveTo) were found: " + revised.limitations.moveRevisions +
          " occurrence(s). Their text feeds the accepted and rejected text views, but moves are not listed as normal insertions or deletions and their log coverage is not audited."
      });
    }
    if (revised.limitations.formattingChanges > 0) {
      limitations.push({
        code: "formatting_changes",
        message: "Formatting change records were found: " + revised.limitations.formattingChanges +
          " occurrence(s). Formatting-only edits are not audited."
      });
    }
    if (revised.limitations.propertyMarkRevisions > 0) {
      limitations.push({
        code: "property_mark_revisions",
        message: "Tracked paragraph or table mark revisions were found: " + revised.limitations.propertyMarkRevisions +
          " occurrence(s). Mark revisions can change layout and are not text-audited."
      });
    }

    var logProvided = logText.trim() !== "";
    var log = result.log;
    log.provided = logProvided;
    var parsedLog = parseChangeLog(logText);
    log.headerError = parsedLog.headerError;
    log.errors = parsedLog.errors;

    var seenRows = Object.create(null);
    var rows = [];

    if (logProvided) {
      if (parsedLog.headerError) {
        result.issues.push({ severity: "fail", code: "log_header", message: parsedLog.headerError });
      }
      parsedLog.errors.forEach(function (csvError) {
        result.issues.push({
          severity: "fail",
          code: "log_csv",
          message: "CSV line " + csvError.line + ": " + csvError.message
        });
      });
      if (!parsedLog.headerError && parsedLog.errors.length === 0) {
        log.usable = true;
        parsedLog.rows.forEach(function (raw) {
          var row = {
            rowNumber: raw.rowNumber,
            csvLine: raw.csvLine,
            line: raw.line,
            before: raw.before,
            after: raw.after,
            rule: raw.rule,
            status: "verified",
            issues: [],
            warnings: [],
            linkedInsertions: [],
            linkedDeletions: [],
            foundBeforeLine: null,
            foundAfterLine: null,
            lineMatches: null
          };
          if (raw.columnCountError) {
            row.status = "malformed_row";
            row.issues.push(raw.columnCountError);
            rows.push(row);
            return;
          }
          var beforeBlank = row.before.trim() === "";
          var afterBlank = row.after.trim() === "";
          if (beforeBlank && afterBlank) {
            row.status = "missing_field";
            row.issues.push("Row needs before text or after text");
            rows.push(row);
            return;
          }
          var key = row.line + "\u0000" + row.before + "\u0000" + row.after + "\u0000" + row.rule;
          if (seenRows[key] != null) {
            row.status = "duplicate";
            row.issues.push("Duplicate of row " + seenRows[key]);
            rows.push(row);
            return;
          }
          seenRows[key] = row.rowNumber;
          if (row.line !== "" && !/^[1-9][0-9]*$/.test(row.line)) {
            row.status = "invalid_line";
            row.issues.push("Line must be a positive whole number when present");
            rows.push(row);
            return;
          }
          if (!beforeBlank && !afterBlank && row.before === row.after) {
            row.status = "same_text";
            row.issues.push("Before and after text are identical");
            rows.push(row);
            return;
          }

          var beforeIndex = beforeBlank ? -1 : revised.rejectedText.indexOf(row.before);
          var afterIndex = afterBlank ? -1 : revised.acceptedText.indexOf(row.after);
          var beforeFound = beforeBlank || beforeIndex !== -1;
          var afterFound = afterBlank || afterIndex !== -1;
          if (beforeIndex !== -1) row.foundBeforeLine = lineNumberAt(revised.rejectedText, beforeIndex);
          if (afterIndex !== -1) row.foundAfterLine = lineNumberAt(revised.acceptedText, afterIndex);

          if (!beforeFound && !afterFound) {
            row.status = "unmatched_both";
            row.issues.push("Before text not found in rejected text and after text not found in accepted text");
            rows.push(row);
            return;
          }
          if (!beforeFound) {
            row.status = "unmatched_before";
            row.issues.push("Before text not found in rejected text");
            rows.push(row);
            return;
          }
          if (!afterFound) {
            row.status = "unmatched_after";
            row.issues.push("After text not found in accepted text");
            rows.push(row);
            return;
          }

          revisions.forEach(function (revision) {
            var matchText = revision.text.trim();
            if (!matchText) return;
            if (revision.type === "insertion" && !afterBlank && row.after.indexOf(matchText) !== -1) {
              row.linkedInsertions.push(revision.index);
            }
            if (revision.type === "deletion" && !beforeBlank && row.before.indexOf(matchText) !== -1) {
              row.linkedDeletions.push(revision.index);
            }
          });

          if (row.linkedInsertions.length === 0 && row.linkedDeletions.length === 0) {
            row.status = "no_matching_revision";
            row.issues.push("Both texts exist in the document but no tracked revision is covered by this row");
            rows.push(row);
            return;
          }

          var lineReference = row.foundBeforeLine !== null ? row.foundBeforeLine : row.foundAfterLine;
          if (row.line !== "" && lineReference !== null) {
            row.lineMatches = Number(row.line) === lineReference;
            if (!row.lineMatches) {
              row.warnings.push("Logged line " + row.line + " does not match line " + lineReference + " in the extracted text.");
            }
          }
          rows.push(row);
        });
      }
    }

    log.rows = rows;
    log.totalRows = rows.length;
    log.verifiedRows = rows.filter(function (row) { return row.status === "verified"; });
    log.flaggedRows = rows.filter(function (row) { return row.status !== "verified"; });

    if (log.usable) {
      log.flaggedRows.forEach(function (row) {
        var detail = row.issues.join("; ");
        result.issues.push({
          severity: "fail",
          code: "log_row_" + row.status,
          message: "Change-log CSV row " + row.rowNumber + " (line " + row.csvLine + ", " + row.status + "): " + detail + "."
        });
      });
    }

    if (logProvided && log.usable) {
      revisions.forEach(function (revision) {
        var matchText = revision.text.trim();
        revision.matchText = matchText;
        if (!matchText) {
          revision.logged = false;
          return;
        }
        if (revision.type === "insertion") {
          revision.logged = log.verifiedRows.some(function (row) {
            return row.after.trim() !== "" && row.after.indexOf(matchText) !== -1;
          });
        } else {
          revision.logged = log.verifiedRows.some(function (row) {
            return row.before.trim() !== "" && row.before.indexOf(matchText) !== -1;
          });
        }
      });
      result.unloggedComputed = true;
      result.unloggedRevisions = revisions.filter(function (revision) {
        return revision.logged === false;
      }).map(function (revision) {
        return {
          index: revision.index,
          type: revision.type,
          id: revision.id,
          author: revision.author,
          date: revision.date,
          depth: revision.depth,
          text: revision.text,
          reason: revision.text.trim() === ""
            ? "Revision has no text to match a change-log row"
            : "No verified change-log row contains this " + (revision.type === "insertion" ? "after" : "before") + " text"
        };
      });
      result.unloggedRevisions.forEach(function (revision) {
        result.issues.push({
          severity: "fail",
          code: "unlogged_revision",
          message: "Unlogged " + revision.type + " revision " + (revision.id !== null ? "#" + revision.id : "#" + revision.index) +
            " by " + (revision.author || "Unspecified") + ": " + JSON.stringify(revision.text) + "."
        });
      });
    } else if (logProvided) {
      revisions.forEach(function (revision) {
        revision.logged = null;
        revision.matchText = revision.text.trim();
      });
      result.unloggedComputed = false;
    } else {
      revisions.forEach(function (revision) {
        revision.logged = null;
        revision.matchText = revision.text.trim();
      });
      result.unloggedComputed = false;
      result.skippedChecks.push({
        code: "log_not_provided",
        message: "Change-log cross-check skipped because no CSV was supplied."
      });
    }

    if (result.clean) {
      var clean = result.clean;
      var cleanOtherMarkers = clean.limitations.moveRevisions + clean.limitations.formattingChanges + clean.limitations.propertyMarkRevisions;
      var cleanHasTracked = clean.revisions.length > 0 || cleanOtherMarkers > 0;
      if (cleanHasTracked) {
        limitations.push({
          code: "clean_copy_has_revisions",
          message: "The clean copy contains tracked revision markers (" + clean.revisions.length +
            " text revision(s) parsed, " + cleanOtherMarkers +
            " move, formatting or mark marker(s) found). Its accepted text was used for the comparison, so treat the clean copy as provisional."
        });
      }
      var comparison = compareTexts(revised.acceptedText, clean.acceptedText);
      result.cleanComparison = {
        provided: true,
        match: comparison.match,
        mismatchCount: comparison.mismatchCount,
        mismatchUnit: comparison.mismatchUnit,
        approximate: comparison.approximate,
        limited: comparison.limited,
        firstDifference: comparison.firstDifference,
        revisedLength: comparison.revisedLength,
        cleanLength: comparison.cleanLength
      };
      if (!comparison.match) {
        var first = comparison.firstDifference;
        result.issues.push({
          severity: "fail",
          code: "clean_copy_mismatch",
          message: "Accepted revised text differs from the clean copy at character " + first.index +
            " (line " + first.line + ", column " + first.column + "). " +
            (comparison.approximate
              ? "Approximate differing characters: " + comparison.mismatchCount + "."
              : "Differing word or whitespace tokens: " + comparison.mismatchCount + ".")
        });
        if (comparison.limited) {
          limitations.push({
            code: "comparison_approximate",
            message: "The clean copy mismatch count is approximate because the differing section is larger than the " +
              LIMITS.maxDiffTokensPerSide + " token per side diff limit."
          });
        }
      }
    } else {
      result.skippedChecks.push({
        code: "clean_not_provided",
        message: "Clean-copy comparison skipped because no clean DOCX was supplied."
      });
    }

    result.limitations = limitations;
    limitations.forEach(function (limitation) {
      result.issues.push({ severity: "limited", code: limitation.code, message: limitation.message });
    });

    var hasFailure = result.issues.some(function (issue) { return issue.severity === "fail"; });
    if (hasFailure) {
      result.status = "fail";
      result.statusTitle = "FAIL";
    } else if (limitations.length > 0) {
      result.status = "limited";
      result.statusTitle = "REVIEW LIMITED";
    } else {
      result.status = "pass";
      result.statusTitle = "PASS";
    }

    var summaryParts = [];
    if (result.status === "pass") {
      summaryParts.push(revisionSummarySentence(result.revisionSummary));
      if (log.usable) {
        summaryParts.push(log.verifiedRows.length + " logged " + plural(log.verifiedRows.length, "row") +
          " verified and every tracked revision is covered by a verified change-log row.");
        if (log.verifiedRows.some(function (row) { return row.warnings.length > 0; })) {
          summaryParts.push("Some logged line numbers differ from the extracted text lines and are shown as warnings.");
        }
      } else {
        summaryParts.push("Change-log checks were skipped because no CSV was supplied.");
      }
      if (result.clean) {
        summaryParts.push("The clean copy matches the accepted revised text exactly.");
      } else {
        summaryParts.push("The clean-copy comparison was skipped because no clean DOCX was supplied.");
      }
      if (result.commentSummary.unresolved > 0) {
        summaryParts.push(result.commentSummary.unresolved + " unresolved " +
          plural(result.commentSummary.unresolved, "comment") + " noted.");
      }
    } else if (result.status === "limited") {
      summaryParts.push(revisionSummarySentence(result.revisionSummary));
      summaryParts.push(limitations.length + " limitation" + (limitations.length === 1 ? "" : "s") +
        " leave part of the delivery record unverified. See the limitations list.");
      if (log.usable && log.verifiedRows.length > 0) {
        summaryParts.push(log.verifiedRows.length + " logged " + plural(log.verifiedRows.length, "row") + " passed the checks that ran.");
      }
      if (result.clean && result.cleanComparison.match) {
        summaryParts.push("The clean copy matches the accepted revised text.");
      }
    } else {
      var failParts = [];
      if (parsedLog.headerError) failParts.push("The change-log header is invalid.");
      if (parsedLog.errors.length > 0) failParts.push(parsedLog.errors.length + " change-log CSV " + plural(parsedLog.errors.length, "error") + " found.");
      if (log.usable && log.flaggedRows.length > 0) {
        failParts.push("Flagged change-log rows: " + log.flaggedRows.length + ".");
      }
      if (result.unloggedComputed && result.unloggedRevisions.length > 0) {
        failParts.push("Unlogged tracked revisions: " + result.unloggedRevisions.length + ".");
      }
      if (result.clean && !result.cleanComparison.match) {
        failParts.push("Clean copy mismatch: " + result.cleanComparison.mismatchCount +
          (result.cleanComparison.approximate ? " approximate differing characters." : " differing word or whitespace tokens."));
      }
      if (limitations.length > 0) {
        failParts.push("Limitations also apply: " + limitations.length + ".");
      }
      result.summary = failParts.join(" ") || "The delivery evidence needs review.";
    }
    if (result.status !== "fail") result.summary = summaryParts.join(" ");
    return result;
  }

  function revisionSummarySentence(summary) {
    return summary.total + " tracked " + plural(summary.total, "revision") + " parsed: " +
      summary.insertions + " " + plural(summary.insertions, "insertion") + " and " +
      summary.deletions + " " + plural(summary.deletions, "deletion") + ".";
  }

  function escapeCsvField(value) {
    var text = String(value == null ? "" : value);
    if (/[",\r\n]/.test(text)) return "\"" + text.replace(/"/g, "\"\"") + "\"";
    return text;
  }

  function buildVerifiedCsv(result) {
    var lines = ["line,before,after,rule"];
    if (result && result.log && result.log.usable) {
      result.log.verifiedRows.forEach(function (row) {
        lines.push([row.line, row.before, row.after, row.rule].map(escapeCsvField).join(","));
      });
    }
    return lines.join("\n") + "\n";
  }

  function formatLinkedRevisions(indices) {
    var list = indices || [];
    if (list.length === 0) return "0";
    return String(list.length) + " (#" + list.join(", #") + ")";
  }

  function mdCell(value) {
    return String(value == null ? "" : value)
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/\r?\n/g, " ")
      .replace(/\t/g, " ");
  }

  function mdCode(value) {
    return "`" + String(value == null ? "" : value).replace(/`/g, "'").replace(/\r/g, "\\r").replace(/\n/g, "\\n").replace(/\t/g, "\\t") + "`";
  }

  function buildMarkdownSummary(result) {
    var lines = [];
    var status = result.statusTitle || "INPUT NEEDED";
    lines.push("# DOCX Tracked-Changes Delivery Audit");
    lines.push("");
    lines.push("**Status:** " + status);
    lines.push("");
    if (result.summary) {
      lines.push(result.summary);
      lines.push("");
    }
    if (result.errors && result.errors.length > 0) {
      lines.push("## Blocking input errors");
      lines.push("");
      result.errors.forEach(function (error) {
        lines.push("- " + (error.file ? mdCode(error.file) + ": " : "") + "[" + error.code + "] " + error.message);
      });
      lines.push("");
      lines.push("## Limits");
      lines.push("");
      lines.push("- Maximum file size: " + result.limits.maxFileBytes + " bytes");
      lines.push("- Maximum archive entries: " + result.limits.maxZipEntries);
      lines.push("- Maximum uncompressed entry size: " + result.limits.maxEntryBytes + " bytes");
      lines.push("- Maximum total XML extraction: " + result.limits.maxTotalXmlBytes + " bytes");
      lines.push("- Maximum XML depth: " + result.limits.maxXmlDepth);
      lines.push("- Maximum XML nodes: " + result.limits.maxXmlNodes);
      lines.push("");
      return lines.join("\n");
    }

    lines.push("## Inputs");
    lines.push("");
    lines.push("- Revised DOCX: " + (result.revised ? mdCode(result.revised.fileName || "revised.docx") : "not parsed"));
    lines.push("- Clean DOCX: " + (result.clean ? mdCode(result.clean.fileName || "clean.docx") : "not supplied"));
    lines.push("- Change-log CSV: " + (result.log.provided ? "supplied" : "not supplied"));
    lines.push("");

    lines.push("## Issues");
    lines.push("");
    var blockingIssues = (result.issues || []).filter(function (issue) {
      return issue.severity === "fail";
    });
    if (blockingIssues.length === 0) {
      lines.push("No blocking issues were found.");
    } else {
      blockingIssues.forEach(function (issue) {
        lines.push("- [" + issue.code + "] " + issue.message);
      });
    }
    lines.push("");

    lines.push("## Revision counts");
    lines.push("");
    if (result.revisionSummary) {
      lines.push("- Insertions: " + result.revisionSummary.insertions);
      lines.push("- Deletions: " + result.revisionSummary.deletions);
      lines.push("- Total revisions: " + result.revisionSummary.total);
      lines.push("- Nested revisions: " + result.revisionSummary.nested);
      if (result.revisionSummary.authors && result.revisionSummary.authors.length > 0) {
        lines.push("- Authors: " + result.revisionSummary.authors.map(function (entry) {
          return mdCell(entry.author) + " (" + entry.count + ")";
        }).join("; "));
      } else {
        lines.push("- Authors: none");
      }
    } else {
      lines.push("- No revisions parsed");
    }
    lines.push("");

    lines.push("## Tracked revisions");
    lines.push("");
    if (result.revisions && result.revisions.length > 0) {
      lines.push("| # | Id | Type | Author | Date | Logged | Text |");
      lines.push("|---|---|---|---|---|---|---|");
      result.revisions.forEach(function (revision) {
        var loggedText = revision.logged === true ? "logged" : (revision.logged === false ? "unlogged" : "not checked");
        var revisionId = revision.id !== null && revision.id !== undefined && String(revision.id) !== "" ? revision.id : "none";
        lines.push("| " + revision.index + " | " + mdCell(revisionId) + " | " + revision.type + " | " + mdCell(revision.author || "Unspecified") +
          " | " + mdCell(revision.date || "") + " | " + loggedText + " | " + mdCell(JSON.stringify(revision.text)) + " |");
      });
    } else {
      lines.push("No tracked insertions or deletions were found.");
    }
    lines.push("");

    lines.push("## Comments");
    lines.push("");
    var cs = result.commentSummary || { total: 0, resolved: 0, unresolved: 0, referenced: 0, orphan: 0 };
    lines.push("- Total comments: " + cs.total);
    lines.push("- Unresolved comments: " + cs.unresolved);
    lines.push("- Resolved comments: " + cs.resolved);
    lines.push("- Referenced comments: " + cs.referenced);
    lines.push("- Orphan comments without a body marker: " + cs.orphan);
    lines.push("");
    if (result.comments && result.comments.length > 0) {
      lines.push("| Id | Author | Date | State | Referenced | Text |");
      lines.push("|---|---|---|---|---|---|");
      result.comments.forEach(function (comment) {
        lines.push("| " + mdCell(comment.id) + " | " + mdCell(comment.author || "Unspecified") + " | " + mdCell(comment.date || "") +
          " | " + (comment.resolved ? "resolved" : "unresolved") + " | " + (comment.referenced ? "yes" : "no") +
          " | " + mdCell(JSON.stringify(comment.text)) + " |");
      });
      lines.push("");
    } else if (!result.commentsPartPresent) {
      lines.push("No word/comments.xml part was present.");
      lines.push("");
    }

    lines.push("## Change-log cross-check");
    lines.push("");
    if (!result.log.provided) {
      lines.push("No change-log CSV was supplied, so log checks were skipped.");
      lines.push("");
    } else if (result.log.headerError) {
      lines.push("Header error: " + result.log.headerError);
      lines.push("");
    } else if (result.log.errors && result.log.errors.length > 0) {
      result.log.errors.forEach(function (error) {
        lines.push("- CSV line " + error.line + ": " + error.message);
      });
      lines.push("");
    } else {
      lines.push("- Log rows: " + result.log.totalRows);
      lines.push("- Verified rows: " + result.log.verifiedRows.length);
      lines.push("- Flagged rows: " + result.log.flaggedRows.length);
      lines.push("");
      if (result.log.rows.length > 0) {
        lines.push("| Row | CSV line | Line | Before | After | Rule | Status | Issues | Linked insertions | Linked deletions |");
        lines.push("|---|---|---|---|---|---|---|---|---|---|");
        result.log.rows.forEach(function (row) {
          var notes = row.issues.concat(row.warnings).join("; ");
          lines.push("| " + row.rowNumber + " | " + row.csvLine + " | " + mdCell(row.line || "") + " | " +
            mdCell(JSON.stringify(row.before)) + " | " + mdCell(JSON.stringify(row.after)) + " | " + mdCell(row.rule || "") +
            " | " + row.status + " | " + mdCell(notes) + " | " + mdCell(formatLinkedRevisions(row.linkedInsertions)) +
            " | " + mdCell(formatLinkedRevisions(row.linkedDeletions)) + " |");
        });
        lines.push("");
      }
    }

    lines.push("## Unlogged revisions");
    lines.push("");
    if (!result.unloggedComputed) {
      lines.push("Unlogged revisions were not computed because no usable change-log CSV was supplied.");
      lines.push("");
    } else if (result.unloggedRevisions.length === 0) {
      lines.push("Every tracked insertion and deletion is covered by a verified change-log row.");
      lines.push("");
    } else {
      result.unloggedRevisions.forEach(function (revision) {
        lines.push("- Revision #" + revision.index + " (" + revision.type + ", id " + (revision.id !== null ? revision.id : "none") +
          ", author " + mdCell(revision.author || "Unspecified") + "): " + mdCode(JSON.stringify(revision.text)) + ". " + revision.reason + ".");
      });
      lines.push("");
    }

    lines.push("## Clean copy comparison");
    lines.push("");
    if (!result.cleanComparison.provided) {
      lines.push("No clean DOCX was supplied, so the clean-copy comparison was skipped.");
      lines.push("");
    } else if (result.cleanComparison.match) {
      lines.push("PASS: accepted revised text matches the clean copy exactly (" + result.cleanComparison.revisedLength + " characters).");
      lines.push("");
    } else {
      var diff = result.cleanComparison.firstDifference;
      lines.push("FAIL: accepted revised text differs from the clean copy.");
      lines.push("");
      lines.push("- Mismatch count: " + result.cleanComparison.mismatchCount +
        (result.cleanComparison.approximate ? " approximate differing characters" : " differing word or whitespace tokens"));
      lines.push("- First difference: character " + diff.index + ", line " + diff.line + ", column " + diff.column);
      lines.push("- Accepted revised snippet: " + mdCode(diff.revisedSnippet));
      lines.push("- Clean copy snippet: " + mdCode(diff.cleanSnippet));
      lines.push("- Accepted revised tail: " + mdCode(diff.revisedTail));
      lines.push("- Clean copy tail: " + mdCode(diff.cleanTail));
      lines.push("");
    }

    lines.push("## Limitations and skipped checks");
    lines.push("");
    if (result.limitations.length === 0) {
      lines.push("No unsupported revision features or comparison limits were reported.");
    } else {
      result.limitations.forEach(function (limitation) {
        lines.push("- [" + limitation.code + "] " + limitation.message);
      });
    }
    if (result.skippedChecks && result.skippedChecks.length > 0) {
      result.skippedChecks.forEach(function (check) {
        lines.push("- [" + check.code + "] " + check.message);
      });
    }
    lines.push("");

    lines.push("## Archive checks");
    lines.push("");
    function archiveLines(label, archive) {
      if (!archive) {
        lines.push("- " + label + ": not supplied");
        return;
      }
      lines.push("- " + label + ": " + archive.fileBytes + " bytes, " + archive.entryCount + " archive entries (" +
        archive.compression.stored + " stored, " + archive.compression.deflate + " deflate)");
      var parts = Object.keys(archive.extractedParts).map(function (name) {
        return name + " (" + archive.extractedParts[name] + " bytes)";
      });
      lines.push("- " + label + " extracted XML parts: " + (parts.length ? parts.join("; ") : "none"));
    }
    archiveLines("Revised DOCX", result.archive);
    if (result.clean) archiveLines("Clean DOCX", result.cleanArchive);
    lines.push("");

    lines.push("## Limits");
    lines.push("");
    lines.push("- Maximum file size: " + result.limits.maxFileBytes + " bytes");
    lines.push("- Maximum archive entries: " + result.limits.maxZipEntries);
    lines.push("- Maximum uncompressed entry size: " + result.limits.maxEntryBytes + " bytes");
    lines.push("- Maximum total XML extraction: " + result.limits.maxTotalXmlBytes + " bytes");
    lines.push("- Maximum XML depth: " + result.limits.maxXmlDepth);
    lines.push("- Maximum XML nodes: " + result.limits.maxXmlNodes);
    lines.push("- Maximum tracked revisions: " + result.limits.maxRevisions);
    lines.push("- Maximum comments: " + result.limits.maxComments);
    lines.push("- Maximum diff tokens per side: " + result.limits.maxDiffTokensPerSide);
    lines.push("- Maximum diff comparison cells: " + result.limits.maxDiffCells);
    lines.push("");
    return lines.join("\n");
  }

  return {
    LIMITS: LIMITS,
    AuditError: AuditError,
    crc32: crc32,
    parseZip: parseZip,
    parseXml: parseXml,
    analyzeDocx: analyzeDocx,
    parseChangeLog: parseChangeLog,
    compareTexts: compareTexts,
    auditDocx: auditDocx,
    buildVerifiedCsv: buildVerifiedCsv,
    buildMarkdownSummary: buildMarkdownSummary
  };
});
