import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "..");
const read = (name) => fs.readFileSync(path.join(root, name), "utf8");

class FakeElement {
  constructor(tagName, id) {
    this.tagName = String(tagName).toUpperCase();
    this.id = id || "";
    this.children = [];
    this.parent = null;
    this.attrs = {};
    this.listeners = {};
    this.className = "";
    this.style = {};
    this.hidden = false;
    this.disabled = false;
    this.value = "";
    this.files = [];
    this.nodeType = 1;
    this._text = "";
  }
  appendChild(child) {
    child.parent = this;
    this.children.push(child);
    return child;
  }
  removeChild(child) {
    const index = this.children.indexOf(child);
    if (index !== -1) this.children.splice(index, 1);
    child.parent = null;
    return child;
  }
  get firstChild() {
    return this.children[0] || null;
  }
  set textContent(value) {
    this._text = String(value == null ? "" : value);
    this.children = [];
  }
  get textContent() {
    if (this.children.length > 0) return this.children.map((child) => child.textContent).join("");
    return this._text;
  }
  setAttribute(name, value) {
    this.attrs[name] = String(value);
  }
  addEventListener(type, handler) {
    this.listeners[type] = handler;
  }
  remove() {
    if (this.parent) this.parent.removeChild(this);
  }
  select() {}
  click() {
    if (this.listeners.click) this.listeners.click({});
  }
}

function buildDom(html) {
  const elements = new Map();
  for (const match of html.matchAll(/<([a-z0-9]+)\b[^>]*\bid="([^"]+)"[^>]*>/gi)) {
    elements.set(match[2], new FakeElement(match[1], match[2]));
  }
  const body = new FakeElement("body");
  const document = {
    body,
    getElementById(id) {
      if (!elements.has(id)) throw new Error("Missing element id " + id);
      return elements.get(id);
    },
    createElement(tag) {
      return new FakeElement(tag);
    },
    execCommand() {
      return false;
    }
  };
  return { document, elements };
}

function flush() {
  return new Promise((resolve) => setImmediate(resolve));
}

async function settle() {
  for (let i = 0; i < 12; i++) await flush();
}

test("app.js wires sample loading and export buttons. It also checks clear and stale-input behavior in a minimal DOM", async () => {
  const html = read("index.html");
  const { document, elements } = buildDom(html);
  const createdBlobs = [];
  const context = {
    document,
    navigator: { clipboard: { writeText: async (text) => { context.clipboardText = text; } } },
    URL: {
      createObjectURL: (blob) => { createdBlobs.push(blob); return "blob:local"; },
      revokeObjectURL: () => {}
    },
    Blob,
    setTimeout: (fn) => { fn(); return 1; },
    clearTimeout: () => {},
    FileReader: function FileReader() {},
    Uint8Array,
    ArrayBuffer,
    Uint32Array,
    DataView,
    TextDecoder,
    atob,
    console
  };
  context.globalThis = context;
  vm.createContext(context);
  vm.runInContext(read("sample-data.js"), context);
  context.ClearBriefDocxAudit = require("../docx-audit.js");
  vm.runInContext(read("app.js"), context);

  const banner = elements.get("status-banner");
  assert.match(banner.textContent, /^INPUT NEEDED:/);
  assert.equal(elements.get("result-body").hidden, true);
  assert.equal(elements.get("csv-btn").disabled, true);
  assert.equal(elements.get("md-btn").disabled, true);

  elements.get("sample-btn").click();
  await settle();
  assert.match(banner.textContent, /^PASS: tracked changes and supplied delivery checks agree\./);
  assert.match(banner.textContent, /3 tracked revisions parsed: 2 insertions and 1 deletion\./);
  assert.match(banner.textContent, /3 logged rows verified/);
  assert.match(banner.textContent, /1 unresolved comment noted/);
  assert.equal(elements.get("result-body").hidden, false);
  assert.equal(elements.get("metrics").children.length, 5);
  assert.equal(elements.get("csv-btn").disabled, false);
  assert.equal(elements.get("md-btn").disabled, false);
  assert.equal(elements.get("copy-btn").disabled, false);
  assert.match(elements.get("export-note").textContent, /3 verified rows/);
  const revisionsTable = elements.get("revisions-table").children[0];
  assert.equal(revisionsTable.children[1].children.length, 3);
  assert.match(revisionsTable.children[0].textContent, /Id/);
  const logTable = elements.get("log-panel").children[1];
  assert.match(logTable.children[0].textContent, /Linked insertions/);
  assert.match(logTable.children[0].textContent, /Linked deletions/);
  assert.equal(logTable.children[1].children[0].children.length, 10);
  assert.match(logTable.children[1].children[0].textContent, /1 \(#1\)/);
  assert.equal(elements.get("accepted-preview").textContent,
    "Editorial handover note\nThe report clearly supports the launch plan.\nFirst line of the note.\nSecond line of the note.\nRegion\n\tStatus\nNorth\n\tReady for review\n");

  elements.get("md-btn").click();
  assert.equal(createdBlobs.length, 1);
  assert.match(elements.get("export-note").textContent, /Downloaded clearbrief-docx-audit-summary\.md/);

  elements.get("csv-btn").click();
  assert.equal(createdBlobs.length, 2);
  assert.match(elements.get("export-note").textContent, /Downloaded clearbrief-verified-change-log\.csv/);

  elements.get("copy-btn").click();
  await settle();
  assert.match(elements.get("export-note").textContent, /Markdown audit copied to the clipboard/);
  assert.match(context.clipboardText, /^# DOCX Tracked-Changes Delivery Audit/);
  assert.match(context.clipboardText, /\*\*Status:\*\* PASS/);

  elements.get("clear-btn").click();
  assert.match(banner.textContent, /^INPUT NEEDED:/);
  assert.equal(elements.get("result-body").hidden, true);
  assert.equal(elements.get("csv-btn").disabled, true);

  elements.get("sample-btn").click();
  await settle();
  const csvInput = elements.get("csv-input");
  csvInput.value = "line,before,after,rule\n2,,clearly ,insertion\n";
  csvInput.listeners.input();
  assert.match(banner.textContent, /^INPUT NEEDED:/);
  assert.match(banner.textContent, /Inputs changed\. Run the audit to refresh the result\./);
  assert.equal(elements.get("result-body").hidden, true);

  elements.get("run-btn").click();
  await settle();
  assert.match(banner.textContent, /^FAIL:/);
  assert.match(banner.textContent, /Unlogged tracked revisions: 2\./);
  assert.equal(elements.get("issues-wrap").hidden, false);
  assert.equal(elements.get("unlogged-panel").children.length, 2);
  assert.equal(elements.get("csv-btn").disabled, false);

  csvInput.value = "line,rule\n2,edit\n";
  csvInput.listeners.input();
  elements.get("run-btn").click();
  await settle();
  assert.match(banner.textContent, /^FAIL:/);
  assert.match(banner.textContent, /change-log header is invalid/);
  assert.equal(elements.get("unlogged-panel").children[0].textContent.includes("could not be parsed"), true);
  assert.equal(elements.get("csv-btn").disabled, true);
  assert.equal(elements.get("md-btn").disabled, false);
});
