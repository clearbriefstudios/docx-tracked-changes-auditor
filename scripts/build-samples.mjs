import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { buildDocx, insRunXml, delRunXml } from "../tests/helpers/fixture-builder.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const samplesDir = path.join(root, "samples");
fs.mkdirSync(samplesDir, { recursive: true });

const revisedBody =
  '<w:p><w:r><w:t>Editorial handover note</w:t></w:r></w:p>' +
  '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t xml:space="preserve">The report </w:t></w:r>' +
  insRunXml("1", "clearly ", "Maya Editor", "2026-12-18T10:00:00Z") +
  delRunXml("2", "very much ", "Maya Editor", "2026-12-18T10:01:00Z") +
  '<w:r><w:t>supports the launch plan.</w:t></w:r><w:commentRangeEnd w:id="0"/>' +
  '<w:r><w:commentReference w:id="0"/></w:r></w:p>' +
  '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>First line of the note.</w:t></w:r>' +
  '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>' +
  '<w:p><w:r><w:t>Second line of the note.</w:t></w:r></w:p>' +
  '<w:tbl><w:tr>' +
  '<w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>Status</w:t></w:r></w:p></w:tc>' +
  '</w:tr><w:tr>' +
  '<w:tc><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t xml:space="preserve">Ready </w:t></w:r>' +
  insRunXml("3", "for review", "Maya Editor", "2026-12-18T10:03:00Z") +
  '</w:p></w:tc></w:tr></w:tbl>';

const comments = [
  {
    id: 0,
    author: "Maya Editor",
    date: "2026-12-18T10:02:00Z",
    text: "Confirm the launch date with the client."
  },
  {
    id: 1,
    author: "Maya Editor",
    date: "2026-12-18T10:04:00Z",
    done: "1",
    text: "Check that the region labels match the approved list."
  }
];

const cleanBody =
  '<w:p><w:r><w:t>Editorial handover note</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>The report clearly supports the launch plan.</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>First line of the note.</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>Second line of the note.</w:t></w:r></w:p>' +
  '<w:tbl><w:tr>' +
  '<w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>Status</w:t></w:r></w:p></w:tc>' +
  '</w:tr><w:tr>' +
  '<w:tc><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>Ready for review</w:t></w:r></w:p></w:tc>' +
  '</w:tr></w:tbl>';

const revised = buildDocx({ bodyXml: revisedBody, comments });
const clean = buildDocx({ bodyXml: cleanBody });
const changeLogCsv = "line,before,after,rule\n" +
  "2,,clearly ,insertion\n" +
  "2,very much ,,deletion\n" +
  "8,,for review,insertion\n";

fs.writeFileSync(path.join(samplesDir, "revised.docx"), revised);
fs.writeFileSync(path.join(samplesDir, "clean.docx"), clean);
fs.writeFileSync(path.join(samplesDir, "change-log.csv"), changeLogCsv);

const sampleData = "(function (root) {\n" +
  "  \"use strict\";\n" +
  "  root.CLEARBRIEF_DOCX_SAMPLE = {\n" +
  "    revisedName: \"samples/revised.docx\",\n" +
  "    cleanName: \"samples/clean.docx\",\n" +
  "    revisedBase64: " + JSON.stringify(revised.toString("base64")) + ",\n" +
  "    cleanBase64: " + JSON.stringify(clean.toString("base64")) + ",\n" +
  "    changeLogCsv: " + JSON.stringify(changeLogCsv) + "\n" +
  "  };\n" +
  "})(typeof globalThis !== \"undefined\" ? globalThis : this);\n";
fs.writeFileSync(path.join(root, "sample-data.js"), sampleData);
console.log("Built samples/revised.docx, samples/clean.docx, samples/change-log.csv and sample-data.js");
