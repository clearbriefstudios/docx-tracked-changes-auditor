import test from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";
import {
  buildDocx,
  makeZip,
  documentXml,
  commentsXml,
  commentsExtendedXml,
  runXml,
  insRunXml,
  delRunXml,
  escapeXml
} from "./helpers/fixture-builder.mjs";

const require = createRequire(import.meta.url);
const A = require("../docx-audit.js");
const here = path.dirname(fileURLToPath(import.meta.url));
const projectRoot = path.resolve(here, "..");

function simpleBody() {
  return '<w:p><w:r><w:t xml:space="preserve">The report </w:t></w:r>' +
    insRunXml("1", "clearly ") +
    delRunXml("2", "very much ") +
    '<w:r><w:t>supports the launch plan.</w:t></w:r></w:p>';
}

function simpleLog(extra = "") {
  return "line,before,after,rule\n" +
    "2,,clearly ,insertion\n" +
    "2,very much ,,deletion\n" + extra;
}

function simpleCleanBody() {
  return '<w:p><w:r><w:t>The report clearly supports the launch plan.</w:t></w:r></w:p>';
}

test("stored DOCX parses insertions and deletions with authors", async () => {
  const bytes = buildDocx({ bodyXml: simpleBody(), deflate: false });
  const doc = await A.analyzeDocx(bytes, { name: "revised.docx" });
  assert.equal(doc.acceptedText, "The report clearly supports the launch plan.\n");
  assert.equal(doc.rejectedText, "The report very much supports the launch plan.\n");
  assert.equal(doc.revisionSummary.total, 2);
  assert.equal(doc.revisionSummary.insertions, 1);
  assert.equal(doc.revisionSummary.deletions, 1);
  assert.equal(doc.revisions[0].type, "insertion");
  assert.equal(doc.revisions[0].id, "1");
  assert.equal(doc.revisions[0].author, "Maya Editor");
  assert.equal(doc.revisions[0].date, "2026-12-18T10:00:00Z");
  assert.equal(doc.revisions[0].text, "clearly ");
  assert.equal(doc.revisions[1].type, "deletion");
  assert.equal(doc.revisions[1].id, "2");
  assert.equal(doc.revisions[1].text, "very much ");
  assert.equal(doc.archive.compression.deflate, 0);
  assert.equal(doc.archive.entryCount, 3);
});

test("deflated DOCX entries produce identical text and archive stats", async () => {
  const stored = await A.analyzeDocx(buildDocx({ bodyXml: simpleBody(), deflate: false }));
  const deflated = await A.analyzeDocx(buildDocx({ bodyXml: simpleBody(), deflate: true }));
  assert.equal(deflated.acceptedText, stored.acceptedText);
  assert.equal(deflated.rejectedText, stored.rejectedText);
  assert.deepEqual(deflated.revisions, stored.revisions);
  assert.equal(deflated.archive.compression.deflate, 1);
  assert.equal(deflated.archive.compression.stored, 2);
  assert.ok(deflated.archive.extractedParts["word/document.xml"] > 0);
});

test("nested revisions are partitioned deterministically", async () => {
  const body = '<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r>' +
    '<w:del w:id="10" w:author="Ana" w:date="2026-12-18T09:00:00Z">' +
    '<w:r><w:delText xml:space="preserve">old </w:delText></w:r>' +
    '<w:ins w:id="11" w:author="Ben" w:date="2026-12-18T09:01:00Z"><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins>' +
    '<w:r><w:delText>tail</w:delText></w:r>' +
    '</w:del>' +
    '<w:r><w:t>Z</w:t></w:r></w:p>';
  const doc = await A.analyzeDocx(buildDocx({ bodyXml: body }));
  assert.equal(doc.acceptedText, "A Z\n");
  assert.equal(doc.rejectedText, "A old tailZ\n");
  assert.equal(doc.revisions.length, 2);
  assert.equal(doc.revisions[0].type, "deletion");
  assert.equal(doc.revisions[0].depth, 1);
  assert.equal(doc.revisions[0].parentIndex, null);
  assert.equal(doc.revisions[0].text, "old tail");
  assert.equal(doc.revisions[1].type, "insertion");
  assert.equal(doc.revisions[1].depth, 2);
  assert.equal(doc.revisions[1].parentIndex, 1);
  assert.equal(doc.revisions[1].text, "new ");
  assert.equal(doc.revisionSummary.nested, 1);
});

test("comments extract authors and resolution state from reference markers", async () => {
  const body = '<w:p>' +
    '<w:commentRangeStart w:id="0"/>' +
    '<w:r><w:t xml:space="preserve">Launch date </w:t></w:r>' +
    '<w:commentRangeEnd w:id="0"/>' +
    '<w:r><w:commentReference w:id="0"/></w:r>' +
    '<w:r><w:t>confirmed.</w:t></w:r>' +
    '<w:r><w:commentReference w:id="1"/></w:r>' +
    '</w:p>';
  const comments = [
    { id: 0, author: "Maya Editor", date: "2026-12-18T10:00:00Z", paragraphs: ["Confirm launch date.", "Second line."] },
    { id: 1, author: "Maya Editor", date: "2026-12-18T10:05:00Z", done: "1", text: "Check title." },
    { id: 2, author: "Ben Editor", date: "2026-12-18T10:10:00Z", text: "Resolved through extended part.", paraIds: ["11111111"] },
    { id: 3, author: "Ben Editor", date: "2026-12-18T10:11:00Z", text: "Still open in extended part.", paraIds: ["22222222"] }
  ];
  const extended = [
    { paraId: "11111111", done: "1" },
    { paraId: "22222222", done: "0" }
  ];
  const bytes = buildDocx({ bodyXml: body, comments, commentsExtended: extended });
  const doc = await A.analyzeDocx(bytes);
  assert.equal(doc.revisionSummary.total, 0);
  assert.equal(doc.commentSummary.total, 4);
  assert.equal(doc.commentSummary.resolved, 2);
  assert.equal(doc.commentSummary.unresolved, 2);
  assert.equal(doc.commentSummary.referenced, 2);
  assert.equal(doc.commentSummary.orphan, 2);
  assert.equal(doc.comments[0].id, "0");
  assert.equal(doc.comments[0].text, "Confirm launch date.\nSecond line.");
  assert.equal(doc.comments[0].resolved, false);
  assert.equal(doc.comments[0].referenced, true);
  assert.equal(doc.comments[1].resolved, true);
  assert.equal(doc.comments[1].referenced, true);
  assert.equal(doc.comments[2].resolved, true);
  assert.equal(doc.comments[2].referenced, false);
  assert.equal(doc.comments[3].resolved, false);
  assert.equal(doc.comments[3].referenced, false);
  assert.equal(doc.acceptedText, "Launch date confirmed.\n");
  assert.equal(doc.archive.hasCommentsPart, true);
  assert.ok(doc.archive.extractedParts["word/comments.xml"] > 0);
});

test("table cells and paragraph breaks are deterministic. Entities and tab or br tokens are handled", async () => {
  const body =
    '<w:tbl><w:tr>' +
    '<w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:p><w:r><w:t>Status</w:t></w:r></w:p></w:tc>' +
    '</w:tr><w:tr>' +
    '<w:tc><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:p><w:r><w:t xml:space="preserve">Ready </w:t></w:r>' + insRunXml("3", "for review") + '</w:p></w:tc>' +
    '</w:tr></w:tbl>' +
    '<w:p><w:r><w:t>A &amp; B&#x21;</w:t><w:tab/><w:t>C</w:t><w:br/><w:t>D</w:t></w:r></w:p>';
  const doc = await A.analyzeDocx(buildDocx({ bodyXml: body }));
  assert.equal(doc.acceptedText, "Region\n\tStatus\nNorth\n\tReady for review\nA & B!\tC\nD\n");
  assert.equal(doc.rejectedText, "Region\n\tStatus\nNorth\n\tReady \nA & B!\tC\nD\n");
  assert.equal(doc.revisions.length, 1);
  assert.equal(doc.revisions[0].text, "for review");
});

test("formatting changes and property marks give REVIEW LIMITED with move revisions", async () => {
  const body =
    '<w:p><w:pPr><w:rPr><w:ins w:id="90" w:author="Ed" w:date="2026-12-18T10:00:00Z"/></w:rPr></w:pPr>' +
    '<w:r><w:rPr><w:b/><w:rPrChange w:id="91" w:author="Ed" w:date="2026-12-18T10:00:00Z"><w:rPr/></w:rPrChange></w:rPr>' +
    '<w:t>Hello</w:t></w:r></w:p>' +
    '<w:p><w:moveFrom w:id="92" w:author="Ed" w:date="2026-12-18T10:00:00Z"><w:r><w:t xml:space="preserve">Old place </w:t></w:r></w:moveFrom>' +
    '<w:moveTo w:id="93" w:author="Ed" w:date="2026-12-18T10:00:00Z"><w:r><w:t>New place</w:t></w:r></w:moveTo></w:p>';
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: body }), revisedName: "moves.docx" });
  assert.equal(result.status, "limited");
  assert.equal(result.statusTitle, "REVIEW LIMITED");
  assert.equal(result.revisionSummary.total, 0);
  assert.equal(result.revised.limitations.moveRevisions, 2);
  assert.equal(result.revised.limitations.formattingChanges, 1);
  assert.equal(result.revised.limitations.propertyMarkRevisions, 1);
  assert.equal(result.revised.acceptedText, "Hello\nNew place\n");
  assert.equal(result.revised.rejectedText, "Hello\nOld place \n");
  const codes = result.limitations.map((item) => item.code).sort();
  assert.deepEqual(codes, ["formatting_changes", "move_revisions", "property_mark_revisions"]);
  assert.match(result.summary, /leave part of the delivery record unverified/);
});

test("malformed and truncated archives fail closed, including corrupt payloads", async () => {
  assert.throws(() => A.parseZip(new Uint8Array()), (err) => err.code === "corrupt_archive");
  assert.throws(() => A.parseZip(Buffer.from("not a zip archive at all")), (err) => err.code === "corrupt_archive");

  const valid = buildDocx({ bodyXml: simpleBody() });
  const truncated = valid.subarray(0, valid.length - 10);
  assert.throws(() => A.parseZip(truncated), (err) => err.code === "corrupt_archive");

  const corruptCrc = buildDocx({ bodyXml: simpleBody(), zipOptions: { corruptCrc: "word/document.xml" } });
  await assert.rejects(A.analyzeDocx(corruptCrc), (err) => err.code === "corrupt_archive");

  const corruptDeflate = buildDocx({ bodyXml: simpleBody(), zipOptions: { corruptDeflate: "word/document.xml" } });
  await assert.rejects(A.analyzeDocx(corruptDeflate), (err) => err.code === "corrupt_archive");

  const missingDoc = makeZip([{ name: "word/other.xml", method: 0, data: "<x/>" }]);
  await assert.rejects(A.analyzeDocx(missingDoc), (err) => err.code === "missing_document");

  const unsafe = makeZip([{ name: "../evil.xml", method: 0, data: "<x/>" }]);
  assert.throws(() => A.parseZip(unsafe), (err) => err.code === "corrupt_archive");

  const badXml = buildDocx({ documentXml: "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p></w:body></w:document>" });
  await assert.rejects(A.analyzeDocx(badXml), (err) => err.code === "malformed_xml");

  const doctype = buildDocx({ documentXml: '<!DOCTYPE x><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>' });
  await assert.rejects(A.analyzeDocx(doctype), (err) => err.code === "unsupported_xml");
});

test("encrypted archives and ZIP64 fail closed, and unsupported compression returns INPUT NEEDED", async () => {
  const encrypted = buildDocx({ bodyXml: simpleBody(), zipOptions: { encrypted: true } });
  await assert.rejects(A.analyzeDocx(encrypted), (err) => err.code === "encrypted_archive");
  const encResult = await A.auditDocx({ revisedBytes: encrypted, revisedName: "protected.docx" });
  assert.equal(encResult.status, "input_needed");
  assert.equal(encResult.statusTitle, "INPUT NEEDED");
  assert.equal(encResult.errors[0].code, "encrypted_archive");
  assert.equal(encResult.errors[0].file, "protected.docx");
  assert.match(encResult.summary, /protected\.docx/);

  const ole = new Uint8Array(64);
  ole.set([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1], 0);
  await assert.rejects(A.analyzeDocx(ole), (err) => err.code === "encrypted_archive");

  const zip64Extra = buildDocx({ bodyXml: simpleBody(), zipOptions: { zip64: "extra" } });
  await assert.rejects(A.analyzeDocx(zip64Extra), (err) => err.code === "zip64_unsupported");
  const zip64Sentinel = buildDocx({ bodyXml: simpleBody(), zipOptions: { zip64: "sentinel" } });
  await assert.rejects(A.analyzeDocx(zip64Sentinel), (err) => err.code === "zip64_unsupported");
  const zip64Version = buildDocx({ bodyXml: simpleBody(), zipOptions: { versionNeeded: 45 } });
  await assert.rejects(A.analyzeDocx(zip64Version), (err) => err.code === "zip64_unsupported");

  const unsupported = buildDocx({ bodyXml: simpleBody(), zipOptions: { methodOverride: 99 } });
  await assert.rejects(A.analyzeDocx(unsupported), (err) => err.code === "unsupported_compression");
  const unsupportedResult = await A.auditDocx({ revisedBytes: unsupported, revisedName: "odd.docx" });
  assert.equal(unsupportedResult.status, "input_needed");
  assert.equal(unsupportedResult.errors[0].code, "unsupported_compression");
});

test("XML parser handles entities and CDATA. It also handles comments and processing instructions within limits", () => {
  const root = A.parseXml("<?xml version=\"1.0\"?><!-- note --><w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>A &amp; B<![CDATA[ <raw> ]]>&#65;</w:t></w:r></w:p>");
  assert.equal(root.local, "p");
  const textNode = root.children[0].children[0];
  assert.equal(textNode.children.map((child) => child.value).join(""), "A & B <raw> A");
  assert.throws(() => A.parseXml("<a><b></a>"), (err) => err.code === "malformed_xml");
  assert.throws(() => A.parseXml("<a/><b/>"), (err) => err.code === "malformed_xml");
  assert.throws(() => A.parseXml("<w:p><w:r></w:p>"), (err) => err.code === "malformed_xml");
  assert.throws(() => A.parseXml("<u:p/>"), (err) => err.code === "malformed_xml");
  assert.throws(() => A.parseXml("<a>&nbsp;</a>"), (err) => err.code === "malformed_xml");
  const deep = "<a>".repeat(A.LIMITS.maxXmlDepth + 5) + "x" + "</a>".repeat(A.LIMITS.maxXmlDepth + 5);
  assert.throws(() => A.parseXml(deep), (err) => err.code === "limit_exceeded");
});

test("change-log CSV parser handles quotes and aliases. Blank lines and header errors are covered too", () => {
  const parsed = A.parseChangeLog("\uFEFFrule,after,before,line\n\"grammar, style\",\"new \"\"quoted\"\" text\",\"old, text\",2\n\n");
  assert.equal(parsed.headerError, null);
  assert.equal(parsed.errors.length, 0);
  assert.equal(parsed.rows.length, 1);
  assert.equal(parsed.rows[0].line, "2");
  assert.equal(parsed.rows[0].before, "old, text");
  assert.equal(parsed.rows[0].after, "new \"quoted\" text");
  assert.equal(parsed.rows[0].rule, "grammar, style");

  const compatible = A.parseChangeLog("category,new,old,paragraph\nedit,new text,old text,7\n");
  assert.equal(compatible.headerError, null);
  assert.equal(compatible.rows[0].line, "7");
  assert.equal(compatible.rows[0].before, "old text");
  assert.equal(compatible.rows[0].after, "new text");
  assert.equal(compatible.rows[0].rule, "edit");

  const minimal = A.parseChangeLog("before,after\nold,new\n");
  assert.equal(minimal.headerError, null);
  assert.equal(minimal.rows[0].line, "");
  assert.equal(minimal.rows[0].rule, "");

  const multiline = A.parseChangeLog("line,before,after,rule\n1,\"old\nline\",new,edit\n");
  assert.equal(multiline.rows[0].before, "old\nline");
  assert.equal(multiline.rows[0].csvLine, 2);

  const missing = A.parseChangeLog("line,rule\n2,edit\n");
  assert.match(missing.headerError, /before/);
  assert.match(missing.headerError, /after/);

  const unterminated = A.parseChangeLog("line,before,after,rule\n2,\"old,new,edit\n");
  assert.ok(unterminated.errors.some((error) => /Unterminated/.test(error.message)));
  const empty = A.parseChangeLog(" \n\t");
  assert.equal(empty.empty, true);
});

test("change-log validation flags duplicate rows. Invalid lines and same-text rows are flagged too", async () => {
  const log = "line,before,after,rule\n" +
    "2,very much ,,deletion\n" +
    "2,very much ,,deletion\n" +
    "0,,clearly ,insertion\n" +
    "2,foo,foo,same\n" +
    "2,,,empty\n" +
    "2,a,b,c,d\n";
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: simpleBody() }), logText: log });
  assert.equal(result.status, "fail");
  assert.equal(result.log.usable, true);
  assert.deepEqual(result.log.rows.map((row) => row.status), [
    "verified", "duplicate", "invalid_line", "same_text", "missing_field", "malformed_row"
  ]);
  assert.equal(result.log.verifiedRows.length, 1);
  assert.equal(result.log.flaggedRows.length, 5);
  assert.ok(result.issues.some((issue) => issue.code === "log_row_duplicate"));
});

test("unmatched log rows and rows with no matching revision are flagged", async () => {
  const log = "line,before,after,rule\n" +
    "2,not present,not present either,edit\n" +
    "2,missing before,supports the launch plan.,edit\n" +
    "2,The report ,missing after,edit\n" +
    "2,The report ,supports the launch plan.,edit\n";
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: simpleBody() }), logText: log });
  assert.equal(result.status, "fail");
  assert.deepEqual(result.log.rows.map((row) => row.status), [
    "unmatched_both", "unmatched_before", "unmatched_after", "no_matching_revision"
  ]);
  assert.equal(result.log.verifiedRows.length, 0);
  assert.equal(result.log.flaggedRows.length, 4);
  assert.equal(result.unloggedRevisions.length, 2);
});

test("a tracked revision absent from the log is reported as unlogged", async () => {
  const result = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    revisedName: "revised.docx",
    logText: "line,before,after,rule\n2,,clearly ,insertion\n"
  });
  assert.equal(result.status, "fail");
  assert.equal(result.statusTitle, "FAIL");
  assert.equal(result.log.verifiedRows.length, 1);
  assert.equal(result.log.flaggedRows.length, 0);
  assert.equal(result.unloggedRevisions.length, 1);
  assert.equal(result.unloggedRevisions[0].type, "deletion");
  assert.equal(result.unloggedRevisions[0].id, "2");
  assert.equal(result.unloggedRevisions[0].text, "very much ");
  assert.equal(result.revisions[0].logged, true);
  assert.equal(result.revisions[1].logged, false);
  assert.ok(result.issues.some((issue) => issue.code === "unlogged_revision"));
});

test("unlogged coverage counts verified rows only when flagged rows contain revision text", async () => {
  const log = "line,before,after,rule\n" +
    "2,,clearly ,insertion\n" +
    "2,very much \n";
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: simpleBody() }), logText: log });
  assert.equal(result.status, "fail");
  assert.equal(result.log.verifiedRows.length, 1);
  assert.equal(result.log.flaggedRows.length, 1);
  assert.equal(result.log.flaggedRows[0].status, "malformed_row");
  assert.equal(result.revisions[0].logged, true);
  assert.equal(result.revisions[1].logged, false);
  assert.equal(result.unloggedRevisions.length, 1);
  assert.equal(result.unloggedRevisions[0].id, "2");
  assert.ok(result.issues.some((issue) => issue.code === "unlogged_revision"));
  const markdown = A.buildMarkdownSummary(result);
  assert.match(markdown, /Revision #2 \(deletion, id 2, author Maya Editor\)/);
  const passMarkdown = A.buildMarkdownSummary(await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    logText: simpleLog()
  }));
  assert.match(passMarkdown, /covered by a verified change-log row/);
});

test("matching clean copy and complete log return PASS", async () => {
  const result = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    cleanBytes: buildDocx({ bodyXml: simpleCleanBody(), deflate: false }),
    revisedName: "revised.docx",
    cleanName: "clean.docx",
    logText: simpleLog()
  });
  assert.equal(result.status, "pass");
  assert.equal(result.statusTitle, "PASS");
  assert.equal(result.log.verifiedRows.length, 2);
  assert.equal(result.log.flaggedRows.length, 0);
  assert.equal(result.unloggedRevisions.length, 0);
  assert.equal(result.cleanComparison.provided, true);
  assert.equal(result.cleanComparison.match, true);
  assert.equal(result.cleanComparison.mismatchCount, 0);
  assert.equal(result.cleanComparison.firstDifference, null);
  assert.equal(result.revisions[0].logged, true);
  assert.equal(result.revisions[1].logged, true);
  assert.match(result.summary, /Clean copy matches|clean copy matches/i);
});

test("clean copy mismatch reports count and first difference", async () => {
  const cleanBody = '<w:p><w:r><w:t>The report clearly supports the launch plan today.</w:t></w:r></w:p>';
  const result = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    cleanBytes: buildDocx({ bodyXml: cleanBody }),
    revisedName: "revised.docx",
    cleanName: "clean.docx",
    logText: simpleLog()
  });
  assert.equal(result.status, "fail");
  assert.equal(result.statusTitle, "FAIL");
  assert.equal(result.cleanComparison.match, false);
  assert.equal(result.cleanComparison.mismatchUnit, "tokens");
  assert.equal(result.cleanComparison.mismatchCount, 4);
  const diff = result.cleanComparison.firstDifference;
  assert.equal(diff.index, 43);
  assert.equal(diff.line, 1);
  assert.equal(diff.column, 44);
  assert.match(diff.revisedSnippet, /plan\.\n$/);
  assert.match(diff.cleanSnippet, /plan today\.\n$/);
  assert.ok(result.issues.some((issue) => issue.code === "clean_copy_mismatch"));
  assert.match(result.summary, /Clean copy mismatch: 4 differing word or whitespace tokens/);
});

test("clean copy with tracked markers is REVIEW LIMITED when text agrees", async () => {
  const cleanBody = '<w:p><w:r><w:t xml:space="preserve">The report </w:t></w:r>' +
    insRunXml("50", "clearly ") +
    '<w:r><w:t>supports the launch plan.</w:t></w:r></w:p>';
  const result = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    cleanBytes: buildDocx({ bodyXml: cleanBody }),
    cleanName: "not-clean.docx",
    logText: simpleLog()
  });
  assert.equal(result.status, "limited");
  assert.equal(result.statusTitle, "REVIEW LIMITED");
  assert.equal(result.cleanComparison.match, true);
  assert.ok(result.limitations.some((item) => item.code === "clean_copy_has_revisions"));
  assert.equal(result.clean.revisions.length, 1);
});

test("clean copy with formatting change markers is REVIEW LIMITED when text agrees", async () => {
  const cleanBody = '<w:p><w:r><w:rPr><w:b/>' +
    '<w:rPrChange w:id="91" w:author="Ed" w:date="2026-12-18T10:00:00Z"><w:rPr/></w:rPrChange>' +
    '</w:rPr><w:t>The report clearly supports the launch plan.</w:t></w:r></w:p>';
  const result = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    cleanBytes: buildDocx({ bodyXml: cleanBody }),
    cleanName: "not-clean.docx",
    logText: simpleLog()
  });
  assert.equal(result.clean.revisions.length, 0);
  assert.equal(result.clean.limitations.formattingChanges, 1);
  assert.equal(result.cleanComparison.match, true);
  assert.equal(result.status, "limited");
  assert.equal(result.statusTitle, "REVIEW LIMITED");
  assert.ok(result.limitations.some((item) => item.code === "clean_copy_has_revisions"));
});

test("revision and log tables include revision ids and linked revision counts", async () => {
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: simpleBody() }), logText: simpleLog() });
  const markdown = A.buildMarkdownSummary(result);
  assert.match(markdown, /\| # \| Id \| Type \| Author \| Date \| Logged \| Text \|/);
  assert.match(markdown, /\| 1 \| 1 \| insertion \| Maya Editor \|/);
  assert.match(markdown, /\| 2 \| 2 \| deletion \| Maya Editor \|/);
  assert.match(markdown, /\| Linked insertions \| Linked deletions \|/);
  assert.match(markdown, /1 \(#1\) \| 0 \|/);
  assert.match(markdown, /0 \| 1 \(#2\) \|/);
});

test("optional log and clean copy are skipped and reported", async () => {
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: simpleBody() }) });
  assert.equal(result.status, "pass");
  assert.equal(result.log.provided, false);
  assert.equal(result.log.usable, false);
  assert.equal(result.unloggedComputed, false);
  assert.equal(result.revisions[0].logged, null);
  assert.equal(result.cleanComparison.provided, false);
  assert.deepEqual(result.skippedChecks.map((item) => item.code).sort(), ["clean_not_provided", "log_not_provided"]);
  assert.match(result.summary, /Change-log checks were skipped/);
  assert.match(result.summary, /clean-copy comparison was skipped/);
});

test("missing revised file and corrupt clean copy return INPUT NEEDED", async () => {
  const missing = await A.auditDocx({});
  assert.equal(missing.status, "input_needed");
  assert.equal(missing.statusTitle, "INPUT NEEDED");
  assert.equal(missing.errors[0].code, "missing_revised");

  const emptyRevised = await A.auditDocx({ revisedBytes: new Uint8Array(0), revisedName: "empty.docx" });
  assert.equal(emptyRevised.status, "input_needed");
  assert.equal(emptyRevised.errors[0].code, "corrupt_archive");
  assert.match(emptyRevised.errors[0].message, /empty/i);

  const emptyClean = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    revisedName: "revised.docx",
    cleanBytes: new Uint8Array(0),
    cleanName: "empty-clean.docx"
  });
  assert.equal(emptyClean.status, "input_needed");
  assert.equal(emptyClean.errors[0].file, "empty-clean.docx");
  assert.match(emptyClean.errors[0].message, /empty/i);

  const badClean = await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    revisedName: "revised.docx",
    cleanBytes: Buffer.from("broken file"),
    cleanName: "clean.docx"
  });
  assert.equal(badClean.status, "input_needed");
  assert.equal(badClean.errors[0].code, "corrupt_archive");
  assert.equal(badClean.errors[0].file, "clean.docx");
});

test("verified CSV export includes only verified rows and escapes fields", async () => {
  const body = '<w:p><w:r><w:t xml:space="preserve">Say </w:t></w:r>' +
    delRunXml("1", 'old, "quoted" ') +
    insRunXml("2", "new text.") +
    '</w:p>';
  const log = 'line,before,after,rule\n' +
    '1,"old, ""quoted"" ","new text.",edit\n' +
    '2,bad,bad,edit\n';
  const result = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: body }), logText: log });
  assert.equal(result.log.verifiedRows.length, 1);
  assert.equal(result.log.flaggedRows.length, 1);
  const csv = A.buildVerifiedCsv(result);
  assert.equal(csv, 'line,before,after,rule\n1,"old, ""quoted"" ",new text.,edit\n');
  const parsed = A.parseChangeLog(csv);
  assert.equal(parsed.rows[0].before, 'old, "quoted" ');
  assert.equal(parsed.rows[0].after, "new text.");

  const passResult = await A.auditDocx({ revisedBytes: buildDocx({ bodyXml: simpleBody() }), logText: simpleLog() });
  const lines = A.buildVerifiedCsv(passResult).trimEnd().split("\n");
  assert.equal(lines.length, 3);
  assert.equal(lines[0], "line,before,after,rule");
  assert.equal(lines[1], "2,,clearly ,insertion");
  assert.equal(lines[2], "2,very much ,,deletion");
});

test("Markdown summary reports revision counts and comments. It includes unlogged items and details of the clean copy mismatch. The applied limits are listed too", async () => {
  const body = '<w:p>' +
    '<w:commentRangeStart w:id="0"/>' +
    '<w:r><w:t xml:space="preserve">The report </w:t></w:r>' +
    insRunXml("1", "clearly ") +
    delRunXml("2", "very much ") +
    '<w:r><w:t>supports the launch plan.</w:t></w:r>' +
    '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' +
    '</w:p>';
  const result = await A.auditDocx({
    revisedBytes: buildDocx({
      bodyXml: body,
      comments: [{ id: 0, author: "Maya Editor", date: "2026-12-18T10:00:00Z", text: "Confirm launch." }]
    }),
    revisedName: "revised.docx",
    cleanBytes: buildDocx({ bodyXml: '<w:p><w:r><w:t>The report clearly supports the launch plan today.</w:t></w:r></w:p>' }),
    cleanName: "clean.docx",
    logText: "line,before,after,rule\n1,,clearly ,insertion\n"
  });
  assert.equal(result.status, "fail");
  const markdown = A.buildMarkdownSummary(result);
  assert.match(markdown, /^# DOCX Tracked-Changes Delivery Audit/);
  assert.match(markdown, /\*\*Status:\*\* FAIL/);
  assert.match(markdown, /- Insertions: 1/);
  assert.match(markdown, /- Deletions: 1/);
  assert.match(markdown, /## Comments/);
  assert.match(markdown, /- Unresolved comments: 1/);
  assert.match(markdown, /## Issues/);
  assert.match(markdown, /\[clean_copy_mismatch\]/);
  assert.match(markdown, /\[unlogged_revision\]/);
  assert.match(markdown, /## Unlogged revisions/);
  assert.match(markdown, /Revision #2 \(deletion, id 2, author Maya Editor\)/);
  assert.match(markdown, /## Clean copy comparison/);
  assert.match(markdown, /FAIL: accepted revised text differs from the clean copy\./);
  assert.match(markdown, /First difference: character/);
  assert.match(markdown, /## Limits/);
  assert.match(markdown, /Maximum file size: 20971520 bytes/);
  assert.match(markdown, /## Archive checks/);
  assert.match(markdown, /Revised DOCX: \d+ bytes/);
  const passMarkdown = A.buildMarkdownSummary(await A.auditDocx({
    revisedBytes: buildDocx({ bodyXml: simpleBody() }),
    cleanBytes: buildDocx({ bodyXml: simpleCleanBody() }),
    logText: simpleLog()
  }));
  assert.match(passMarkdown, /\*\*Status:\*\* PASS/);
  assert.match(passMarkdown, /No blocking issues were found\./);
  assert.match(passMarkdown, /accepted revised text matches the clean copy exactly/);
});

test("shipped sample data decodes and matches local sample files on a passing audit", async () => {
  const sampleCode = fs.readFileSync(path.join(projectRoot, "sample-data.js"), "utf8");
  const context = {};
  context.globalThis = context;
  vm.runInNewContext(sampleCode, context);
  const sample = context.CLEARBRIEF_DOCX_SAMPLE;
  assert.ok(sample);
  for (const key of ["revisedBase64", "cleanBase64"]) {
    assert.ok(typeof sample[key] === "string" && sample[key].length > 100);
  }
  const decode = (b64) => new Uint8Array(Buffer.from(b64, "base64"));
  const revisedBytes = decode(sample.revisedBase64);
  const cleanBytes = decode(sample.cleanBase64);
  assert.deepEqual(Buffer.from(revisedBytes), fs.readFileSync(path.join(projectRoot, "samples", "revised.docx")));
  assert.deepEqual(Buffer.from(cleanBytes), fs.readFileSync(path.join(projectRoot, "samples", "clean.docx")));
  assert.equal(sample.changeLogCsv, fs.readFileSync(path.join(projectRoot, "samples", "change-log.csv"), "utf8"));
  const result = await A.auditDocx({
    revisedBytes,
    cleanBytes,
    revisedName: sample.revisedName,
    cleanName: sample.cleanName,
    logText: sample.changeLogCsv
  });
  assert.equal(result.status, "pass");
  assert.equal(result.statusTitle, "PASS");
  assert.equal(result.revisionSummary.insertions, 2);
  assert.equal(result.revisionSummary.deletions, 1);
  assert.equal(result.revisionSummary.total, 3);
  assert.equal(result.commentSummary.total, 2);
  assert.equal(result.commentSummary.resolved, 1);
  assert.equal(result.commentSummary.unresolved, 1);
  assert.equal(result.log.verifiedRows.length, 3);
  assert.equal(result.log.flaggedRows.length, 0);
  assert.equal(result.cleanComparison.match, true);
  assert.equal(result.archive.compression.deflate > 0, true);
  assert.equal(result.archive.compression.stored > 0, true);
});
