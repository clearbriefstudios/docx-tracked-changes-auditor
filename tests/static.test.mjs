import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "..");
const read = (name) => fs.readFileSync(path.join(root, name), "utf8");
const exists = (name) => fs.existsSync(path.join(root, name));

test("project files exist and the local logo matches the ClearBrief source", () => {
  for (const file of [
    "index.html", "style.css", "app.js", "docx-audit.js", "sample-data.js",
    "README.md", "clearbrief-logo.png", "samples/revised.docx", "samples/clean.docx",
    "samples/change-log.csv", "scripts/build-samples.mjs"
  ]) {
    assert.equal(exists(file), true, "missing " + file);
  }
  const logo = fs.readFileSync(path.join(root, "clearbrief-logo.png"));
  assert.deepEqual([...logo.subarray(0, 8)], [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
  const sourceLogo = path.resolve(root, "../../../data/clearbrief_logo.png");
  if (fs.existsSync(sourceLogo)) {
    assert.deepEqual(logo, fs.readFileSync(sourceLogo));
  }
});

test("index.html loads only local scripts and styles, with a local image asset", () => {
  const html = read("index.html");
  assert.equal(/<(?:script|img|link|iframe|object|embed)[^>]+(?:src|href)\s*=\s*["'](?:https?:)?\/\//i.test(html), false);
  assert.equal(/@import/i.test(html), false);
  assert.equal(/(?:https?:)?\/\//i.test(html), false);
  const scriptSources = [...html.matchAll(/<script\s+src="([^"]+)"/g)].map((match) => match[1]);
  assert.deepEqual(scriptSources, ["docx-audit.js", "sample-data.js", "app.js"]);
  for (const source of scriptSources) assert.equal(exists(source), true, "missing local script " + source);
  const styles = [...html.matchAll(/<link[^>]+href="([^"]+)"/g)].map((match) => match[1]);
  assert.deepEqual(styles, ["style.css"]);
  const images = [...html.matchAll(/<img[^>]+src="([^"]+)"/g)].map((match) => match[1]);
  assert.deepEqual(images, ["clearbrief-logo.png"]);
});

test("stylesheets and site scripts contain no remote loads or network APIs", () => {
  const css = read("style.css");
  assert.equal(/@import|@font-face|url\s*\(/i.test(css), false);
  assert.equal(/https?:/i.test(css), false);

  for (const file of ["app.js", "sample-data.js"]) {
    const source = read(file);
    assert.equal(/https?:\/\//i.test(source), false, file + " contains a URL");
    assert.equal(/\b(?:fetch|XMLHttpRequest|WebSocket|EventSource|sendBeacon|importScripts)\b/.test(source), false, file + " uses a network API");
    assert.equal(/new\s+(?:Image|Worker)\b/.test(source), false, file + " creates a remote-capable object");
    assert.equal(/\bimport\s*\(/.test(source), false, file + " uses dynamic import");
  }

  const core = read("docx-audit.js");
  const withoutSchemaUris = core
    .replace(/http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main/g, "SCHEMA")
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/wordprocessingml\/main/g, "SCHEMA")
    .replace(/http:\/\/schemas\.microsoft\.com\/office\/word\/2012\/wordml/g, "SCHEMA")
    .replace(/http:\/\/www\.w3\.org\/XML\/1998\/namespace/g, "SCHEMA")
    .replace(/http:\/\/www\.w3\.org\/2000\/xmlns/g, "SCHEMA");
  assert.equal(/https?:\/\//i.test(withoutSchemaUris), false, "docx-audit.js contains an unexpected URL");
  assert.equal(/\b(?:fetch|XMLHttpRequest|WebSocket|EventSource|sendBeacon|importScripts)\b/.test(core), false);
  assert.equal(/\bimport\s*\(/.test(core), false);
});

test("all JavaScript files pass node --check", () => {
  for (const file of ["docx-audit.js", "sample-data.js", "app.js", "tests/helpers/fixture-builder.mjs", "tests/docx-audit.test.mjs", "tests/static.test.mjs", "tests/app-smoke.test.mjs", "scripts/build-samples.mjs"]) {
    execFileSync(process.execPath, ["--check", path.join(root, file)], { stdio: "pipe" });
  }
});

test("HTML ids are unique, labels are wired and every app.js id exists in the page", () => {
  const html = read("index.html");
  const ids = [...html.matchAll(/\sid="([^"]+)"/g)].map((match) => match[1]);
  assert.equal(new Set(ids).size, ids.length, "duplicate HTML ids found");
  const controls = [...html.matchAll(/<(input|textarea|select)\b[^>]*\bid="([^"]+)"/g)].map((match) => match[2]);
  assert.ok(controls.length >= 4);
  for (const controlId of controls) {
    assert.match(html, new RegExp('for="' + controlId.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + '"'), "control " + controlId + " has no label");
  }
  for (const match of html.matchAll(/<button\b[^>]*>/g)) {
    assert.match(match[0], /type="button"/);
  }
  const app = read("app.js");
  const usedIds = [...new Set([...app.matchAll(/byId\("([^"]+)"\)/g)].map((match) => match[1]))];
  assert.ok(usedIds.length > 20);
  for (const usedId of usedIds) {
    assert.ok(ids.includes(usedId), "app.js references missing id " + usedId);
  }
});

test("visible HTML and README copy follow the ClearBrief house style", () => {
  const html = read("index.html");
  const visible = html
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<!--[\s\S]*?-->/g, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&middot;|·/g, " ")
    .replace(/&[a-z]+;/gi, " ");
  const sources = {
    "index.html": visible,
    "README.md": read("README.md")
  };
  const triplet = /\b\w+(?:[ -]\w+)?,\s+\w+(?:[ -]\w+)?\s+and\s+\w+(?:[ -]\w+)?/i;
  const notJust = /\bnot just\b[^.]{0,80}\bbut\b/i;
  for (const [name, text] of Object.entries(sources)) {
    assert.equal(/[\u2013\u2014]/.test(text), false, name + " contains an en dash or em dash");
    assert.equal(triplet.test(text), false, name + " contains three-item list phrasing: " + (text.match(triplet) || [""])[0]);
    assert.equal(notJust.test(text), false, name + " contains a not-just phrasing");
    assert.equal(/\b(?:lorem ipsum|TODO|TBD)\b/i.test(text), false, name + " contains placeholder wording");
  }
  for (const match of visible.matchAll(/\b(I|my|mine)\b/g)) {
    assert.fail("first-person visible copy found: " + match[0] + " in " + visible.slice(Math.max(0, match.index - 30), match.index + 30));
  }
  assert.equal(/\bplaceholder\b/i.test(visible), false);
  assert.equal(/\splaceholder=/.test(html), false);
});

test("project text files contain no em dash or en dash", () => {
  const files = [
    "index.html", "style.css", "app.js", "docx-audit.js", "sample-data.js", "README.md",
    "scripts/build-samples.mjs", "tests/docx-audit.test.mjs", "tests/static.test.mjs",
    "tests/app-smoke.test.mjs", "tests/helpers/fixture-builder.mjs"
  ];
  for (const file of files) {
    const text = read(file);
    assert.equal(/[\u2013\u2014]/.test(text), false, file + " contains an en or em dash");
  }
});

test("README documents required sections for purpose and inputs. It also covers outputs and privacy, run instructions, the test command and limits", () => {
  const readme = read("README.md");
  for (const section of ["Purpose", "Inputs", "Outputs", "Privacy", "Run", "Tests", "Limits"]) {
    assert.match(readme, new RegExp("^## " + section + "$", "m"), "missing README section " + section);
  }
  assert.match(readme, /no network request/i);
  assert.match(readme, /node --test tests\/\*\.mjs/);
  assert.match(readme, /never rewrites/i);
});
