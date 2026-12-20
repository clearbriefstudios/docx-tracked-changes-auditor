(function () {
  "use strict";

  var A = globalThis.ClearBriefDocxAudit;
  var SAMPLE = globalThis.CLEARBRIEF_DOCX_SAMPLE;
  var state = {
    revisedBytes: null,
    revisedName: "",
    cleanBytes: null,
    cleanName: "",
    currentResult: null,
    markdown: "",
    csv: ""
  };
  var busy = false;

  function byId(id) { return document.getElementById(id); }

  function make(tag, className, text) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (text != null) node.textContent = text;
    return node;
  }

  function clear(node) {
    while (node.firstChild) node.removeChild(node.firstChild);
  }

  function plural(count, singular) {
    return count === 1 ? singular : singular + "s";
  }

  function truncatePreview(text, limit) {
    var value = String(text == null ? "" : text);
    if (value.length <= limit) return value;
    return value.slice(0, limit) + "\n... [preview truncated at " + limit + " characters]";
  }

  function statusLead(status) {
    if (status === "pass") return "tracked changes and supplied delivery checks agree.";
    if (status === "fail") return "delivery evidence needs correction before delivery.";
    if (status === "limited") return "part of the tracked-change record is outside this audit.";
    return "the supplied input cannot be audited safely.";
  }

  function statusClass(status) {
    if (status === "pass") return "pass";
    if (status === "fail") return "fail";
    if (status === "limited") return "limited";
    return "neutral";
  }

  function renderBanner(result) {
    var banner = byId("status-banner");
    banner.className = "status-banner " + statusClass(result.status);
    clear(banner);
    banner.appendChild(make("span", "title", result.statusTitle + ": " + statusLead(result.status)));
    banner.appendChild(make("span", "detail", result.summary || ""));
  }

  function renderErrors(result) {
    var panel = byId("error-panel");
    var list = byId("error-list");
    clear(list);
    var errors = result.errors || [];
    if (errors.length === 0) {
      panel.hidden = true;
      return;
    }
    errors.forEach(function (error) {
      var prefix = (error.file ? error.file + ": " : "") + "[" + error.code + "] ";
      list.appendChild(make("li", "", prefix + error.message));
    });
    panel.hidden = false;
  }

  function updateExportButtons() {
    var result = state.currentResult;
    var completed = !!(result && result.status !== "input_needed");
    var csvReady = completed && result.log.usable;
    var mdReady = completed && state.markdown !== "";
    byId("csv-btn").disabled = !csvReady;
    byId("md-btn").disabled = !mdReady;
    byId("copy-btn").disabled = !mdReady;
    var note = byId("export-note");
    if (!completed) {
      note.textContent = result ? "Exports unlock after a revised DOCX parses." : "";
      return;
    }
    if (csvReady) {
      var verifiedCount = result.log.verifiedRows.length;
      note.textContent = verifiedCount > 0
        ? "Verified CSV contains " + verifiedCount + " verified " + plural(verifiedCount, "row") + "."
        : "Verified CSV has the header only because no log rows passed verification.";
    } else if (result.log.provided && !result.log.usable) {
      note.textContent = "Verified CSV is unavailable because the change-log CSV has errors.";
    } else {
      note.textContent = "No change-log CSV was supplied. The Markdown audit export is still available.";
    }
  }

  function showPrompt(summary) {
    state.currentResult = null;
    state.markdown = "";
    state.csv = "";
    var result = {
      status: "input_needed",
      statusTitle: "INPUT NEEDED",
      summary: summary,
      errors: [],
      issues: [],
      log: { usable: false, provided: false, verifiedRows: [] }
    };
    renderBanner(result);
    renderErrors(result);
    byId("result-body").hidden = true;
    clear(byId("metrics"));
    updateExportButtons();
  }

  function showResult(result) {
    state.currentResult = result;
    if (result.status === "input_needed") {
      state.markdown = "";
      state.csv = "";
    } else {
      state.markdown = A.buildMarkdownSummary(result);
      state.csv = A.buildVerifiedCsv(result);
    }
    renderBanner(result);
    renderErrors(result);
    byId("result-body").hidden = result.status === "input_needed";
    updateExportButtons();
    if (result.status !== "input_needed") {
      renderMetrics(result);
      renderIssues(result);
      renderRevisionSummary(result);
      renderCommentSummary(result);
      renderRevisionsTable(result);
      renderLogPanel(result);
      renderUnloggedPanel(result);
      renderCleanPanel(result);
      renderLimitsPanel(result);
      byId("accepted-preview").textContent = truncatePreview(result.revised.acceptedText, 12000);
      byId("rejected-preview").textContent = truncatePreview(result.revised.rejectedText, 12000);
    } else {
      clear(byId("metrics"));
      byId("issues-wrap").hidden = true;
    }
  }

  function addMetric(label, value, sub, tone) {
    var card = make("div", "metric" + (tone ? " " + tone : ""));
    card.appendChild(make("span", "label", label));
    card.appendChild(make("span", "value", value));
    if (sub) card.appendChild(make("span", "sub", sub));
    byId("metrics").appendChild(card);
  }

  function renderMetrics(result) {
    var host = byId("metrics");
    clear(host);
    var rev = result.revisionSummary;
    addMetric(
      "Tracked revisions",
      String(rev.total),
      rev.insertions + " " + plural(rev.insertions, "insertion") + ", " +
        rev.deletions + " " + plural(rev.deletions, "deletion"),
      ""
    );
    var log = result.log;
    var logValue = "n/a";
    var logSub = "optional check skipped";
    var logTone = "";
    if (log.usable) {
      logValue = log.verifiedRows.length + " / " + log.totalRows;
      logSub = log.flaggedRows.length > 0
        ? log.flaggedRows.length + " flagged"
        : "all rows pass";
      logTone = log.flaggedRows.length > 0 ? "bad" : "good";
    } else if (log.provided) {
      logValue = "invalid CSV";
      logSub = "fix CSV errors";
      logTone = "bad";
    }
    addMetric("Log rows verified", logValue, logSub, logTone);

    var unloggedValue = result.unloggedComputed ? String(result.unloggedRevisions.length) : "n/a";
    var unloggedSub = !result.unloggedComputed
      ? (log.provided ? "log unusable" : "no log supplied")
      : (result.unloggedRevisions.length > 0 ? "missing from log" : "all covered by verified rows");
    var unloggedTone = result.unloggedComputed
      ? (result.unloggedRevisions.length > 0 ? "bad" : "good")
      : "";
    addMetric("Unlogged revisions", unloggedValue, unloggedSub, unloggedTone);

    var cs = result.commentSummary;
    addMetric(
      "Unresolved comments",
      String(cs.unresolved),
      cs.total + " total, " + cs.resolved + " resolved",
      ""
    );

    var comparison = result.cleanComparison;
    var cleanValue = comparison.provided ? (comparison.match ? "PASS" : "FAIL") : "n/a";
    var cleanSub = "not supplied";
    var cleanTone = "";
    if (comparison.provided) {
      if (comparison.match) {
        cleanSub = "text agrees";
        cleanTone = "good";
      } else {
        cleanSub = comparison.mismatchCount +
          (comparison.approximate ? " approximate chars differ" : " tokens differ");
        cleanTone = "bad";
      }
    }
    addMetric("Clean copy", cleanValue, cleanSub, cleanTone);
  }

  function renderIssues(result) {
    var wrap = byId("issues-wrap");
    var list = byId("issue-list");
    clear(list);
    var failures = (result.issues || []).filter(function (issue) {
      return issue.severity === "fail";
    });
    if (failures.length === 0) {
      wrap.hidden = true;
      return;
    }
    failures.forEach(function (issue) {
      list.appendChild(make("li", "", "[" + issue.code + "] " + issue.message));
    });
    wrap.hidden = false;
  }

  function addSummaryRow(host, label, value) {
    var row = make("div", "summary-row");
    row.appendChild(make("span", "summary-label", label));
    row.appendChild(make("span", "summary-value", value));
    host.appendChild(row);
  }

  function renderRevisionSummary(result) {
    var host = byId("revision-summary");
    clear(host);
    var rev = result.revisionSummary;
    addSummaryRow(host, "Insertions", String(rev.insertions));
    addSummaryRow(host, "Deletions", String(rev.deletions));
    addSummaryRow(host, "Total revisions", String(rev.total));
    addSummaryRow(host, "Nested revisions", String(rev.nested));
    var authors = rev.authors.length > 0
      ? rev.authors.map(function (entry) { return entry.author + " (" + entry.count + ")"; }).join("; ")
      : "None";
    addSummaryRow(host, "Authors", authors);
  }

  function createTable(headers) {
    var table = document.createElement("table");
    var head = document.createElement("thead");
    var headRow = document.createElement("tr");
    headers.forEach(function (label) {
      headRow.appendChild(make("th", "", label));
    });
    head.appendChild(headRow);
    table.appendChild(head);
    var body = document.createElement("tbody");
    table.appendChild(body);
    return { table: table, body: body };
  }

  function addTableRow(tbody, cells) {
    var row = document.createElement("tr");
    cells.forEach(function (cell) {
      var td = document.createElement("td");
      if (cell && cell.nodeType) {
        td.appendChild(cell);
      } else if (cell && typeof cell === "object") {
        if (cell.className) td.className = cell.className;
        td.textContent = cell.text == null ? "" : String(cell.text);
      } else {
        td.textContent = cell == null ? "" : String(cell);
      }
      row.appendChild(td);
    });
    tbody.appendChild(row);
  }

  function tag(text, tone) {
    return make("span", "status-tag" + (tone ? " " + tone : ""), text);
  }

  function renderCommentSummary(result) {
    var host = byId("comment-summary");
    clear(host);
    var cs = result.commentSummary;
    addSummaryRow(host, "Total comments", String(cs.total));
    addSummaryRow(host, "Unresolved", String(cs.unresolved));
    addSummaryRow(host, "Resolved", String(cs.resolved));
    addSummaryRow(host, "Referenced in body", String(cs.referenced));
    addSummaryRow(host, "Without body marker", String(cs.orphan));

    if (!result.commentsPartPresent) {
      host.appendChild(make("p", "empty-state", "No word/comments.xml part is present in the revised DOCX."));
      return;
    }
    if (result.comments.length === 0) {
      host.appendChild(make("p", "empty-state", "The comments part is present and contains no comments."));
      return;
    }
    var table = createTable(["Id", "Author", "Date", "State", "Referenced", "Text"]);
    result.comments.forEach(function (comment) {
      addTableRow(table.body, [
        comment.id,
        comment.author || "Unspecified",
        comment.date || "Not stated",
        tag(comment.resolved ? "Resolved" : "Unresolved", comment.resolved ? "good" : "warn"),
        tag(comment.referenced ? "Yes" : "No marker", comment.referenced ? "good" : "muted"),
        { className: "text-cell", text: JSON.stringify(comment.text) }
      ]);
    });
    host.appendChild(table.table);
  }

  function renderRevisionsTable(result) {
    var host = byId("revisions-table");
    clear(host);
    if (result.revisions.length === 0) {
      host.appendChild(make("p", "empty-state", "No tracked insertions or deletions were found in word/document.xml."));
      return;
    }
    var table = createTable(["#", "Id", "Type", "Author", "Date", "Text", "Logged"]);
    result.revisions.forEach(function (revision) {
      var typeText = revision.type + (revision.depth > 1 ? " (nested depth " + revision.depth + ")" : "");
      var revisionId = revision.id !== null && revision.id !== undefined && String(revision.id) !== "" ? String(revision.id) : "none";
      var loggedNode = revision.logged === true
        ? tag("Logged", "good")
        : (revision.logged === false ? tag("Unlogged", "bad") : tag("Not checked", "muted"));
      addTableRow(table.body, [
        String(revision.index),
        revisionId,
        typeText,
        revision.author || "Unspecified",
        revision.date || "Not stated",
        { className: "text-cell", text: JSON.stringify(revision.text) },
        loggedNode
      ]);
    });
    host.appendChild(table.table);
  }

  function formatLinked(indices) {
    var list = indices || [];
    if (list.length === 0) return "0";
    return String(list.length) + " (#" + list.join(", #") + ")";
  }

  function renderLogPanel(result) {
    var host = byId("log-panel");
    clear(host);
    var log = result.log;
    if (!log.provided) {
      host.appendChild(make("p", "empty-state", "No change-log CSV was supplied, so log rows and unlogged revisions were skipped."));
      return;
    }
    if (log.headerError || log.errors.length > 0) {
      var box = make("div", "note-box");
      if (log.headerError) box.appendChild(make("p", "", log.headerError));
      log.errors.forEach(function (error) {
        box.appendChild(make("p", "", "CSV line " + error.line + ": " + error.message));
      });
      host.appendChild(box);
      return;
    }
    if (log.rows.length === 0) {
      host.appendChild(make("p", "empty-state", "The change-log CSV has a header but no data rows."));
      return;
    }
    host.appendChild(make(
      "p",
      "hint",
      "Before text is checked in rejected text and after text is checked in accepted text. Only verified rows count toward revision coverage. " +
        log.verifiedRows.length + " of " + log.totalRows + " " + plural(log.totalRows, "row") + " verified."
    ));
    var table = createTable(["Row", "CSV line", "Line", "Before", "After", "Rule", "Status", "Issues", "Linked insertions", "Linked deletions"]);
    log.rows.forEach(function (row) {
      var notes = row.issues.concat(row.warnings || []);
      var statusNode = row.status === "verified"
        ? tag("verified", "good")
        : tag(row.status, "bad");
      addTableRow(table.body, [
        String(row.rowNumber),
        String(row.csvLine),
        row.line === "" ? "Not given" : row.line,
        { className: "text-cell", text: JSON.stringify(row.before) },
        { className: "text-cell", text: JSON.stringify(row.after) },
        row.rule === "" ? "Not given" : row.rule,
        statusNode,
        { className: "issues-cell", text: notes.length > 0 ? notes.join(" ") : "No issues" },
        formatLinked(row.linkedInsertions),
        formatLinked(row.linkedDeletions)
      ]);
    });
    host.appendChild(table.table);
  }

  function renderUnloggedPanel(result) {
    var host = byId("unlogged-panel");
    clear(host);
    if (!result.log.provided) {
      host.appendChild(make("p", "empty-state", "Unlogged revisions are not computed because no CSV was supplied."));
      return;
    }
    if (!result.unloggedComputed) {
      host.appendChild(make("p", "empty-state", "Unlogged revisions are not computed because the change-log CSV could not be parsed. Fix the CSV errors and run the audit again."));
      return;
    }
    if (result.unloggedRevisions.length === 0) {
      host.appendChild(make("p", "empty-state", "Every tracked insertion and deletion is covered by a verified change-log row."));
      return;
    }
    result.unloggedRevisions.forEach(function (revision) {
      var card = make("div", "unlogged-card");
      var meta = "Revision " + revision.index + " · " + revision.type +
        " · id " + (revision.id !== null ? revision.id : "none") +
        " · " + (revision.author || "Unspecified") +
        " · " + (revision.date || "No date");
      card.appendChild(make("div", "unlogged-meta", meta));
      card.appendChild(make("span", "unlogged-text", JSON.stringify(revision.text)));
      card.appendChild(make("div", "unlogged-reason", revision.reason + "."));
      host.appendChild(card);
    });
  }

  function renderCleanPanel(result) {
    var host = byId("clean-panel");
    clear(host);
    var comparison = result.cleanComparison;
    if (!comparison.provided) {
      host.appendChild(make("p", "empty-state", "No clean copy DOCX was supplied, so the text comparison was skipped."));
      return;
    }
    if (comparison.match) {
      host.appendChild(make(
        "p",
        "comparison-result good",
        "PASS: accepted revised text matches the clean copy exactly (" + comparison.revisedLength + " characters)."
      ));
      return;
    }
    host.appendChild(make("p", "comparison-result bad", "FAIL: accepted revised text differs from the clean copy."));
    addSummaryRow(host, "Mismatch count", comparison.mismatchCount +
      (comparison.approximate ? " approximate differing characters" : " differing word or whitespace tokens"));
    var diff = comparison.firstDifference;
    addSummaryRow(host, "First difference", "character " + diff.index + ", line " + diff.line + ", column " + diff.column);
    addSummaryRow(host, "Text lengths", "accepted " + comparison.revisedLength + " characters; clean " + comparison.cleanLength + " characters");

    var pair = make("div", "diff-pair");
    var left = make("div", "diff-box");
    left.appendChild(make("h4", "", "Accepted revised text around the first difference"));
    left.appendChild(make("p", "diff-snippet", diff.revisedSnippet));
    var right = make("div", "diff-box");
    right.appendChild(make("h4", "", "Clean copy around the first difference"));
    right.appendChild(make("p", "diff-snippet", diff.cleanSnippet));
    pair.appendChild(left);
    pair.appendChild(right);
    host.appendChild(pair);
  }

  function archiveFact(archive) {
    return (archive.fileName || "Supplied DOCX") + ": " + archive.fileBytes + " bytes, " +
      archive.entryCount + " archive " + plural(archive.entryCount, "entry") +
      " (" + archive.compression.stored + " stored, " + archive.compression.deflate + " deflate).";
  }

  function extractedFact(archive) {
    var names = Object.keys(archive.extractedParts);
    if (names.length === 0) return "No XML parts were extracted.";
    return "Extracted XML parts: " + names.map(function (name) {
      return name + " (" + archive.extractedParts[name] + " bytes)";
    }).join("; ") + ".";
  }

  function renderLimitsPanel(result) {
    var host = byId("limits-panel");
    clear(host);

    host.appendChild(make("h4", "sub-heading", "Limitations"));
    if (result.limitations.length === 0) {
      host.appendChild(make("p", "empty-state", "No unsupported revision features or comparison limits were reported."));
    } else {
      var limitList = make("ul", "fact-list");
      result.limitations.forEach(function (limitation) {
        limitList.appendChild(make("li", "", "[" + limitation.code + "] " + limitation.message));
      });
      host.appendChild(limitList);
    }

    if (result.skippedChecks.length > 0) {
      host.appendChild(make("h4", "sub-heading", "Skipped optional checks"));
      var skipList = make("ul", "fact-list");
      result.skippedChecks.forEach(function (check) {
        skipList.appendChild(make("li", "", "[" + check.code + "] " + check.message));
      });
      host.appendChild(skipList);
    }

    host.appendChild(make("h4", "sub-heading", "Archive checks"));
    var archiveList = make("ul", "fact-list");
    archiveList.appendChild(make("li", "", "Revised DOCX " + archiveFact(result.archive)));
    if (result.cleanArchive) {
      archiveList.appendChild(make("li", "", "Clean DOCX " + archiveFact(result.cleanArchive)));
    } else {
      archiveList.appendChild(make("li", "", "Clean DOCX archive: not supplied."));
    }
    archiveList.appendChild(make("li", "", "Revised extraction. " + extractedFact(result.archive)));
    if (result.cleanArchive) {
      archiveList.appendChild(make("li", "", "Clean extraction. " + extractedFact(result.cleanArchive)));
    }
    host.appendChild(archiveList);

    host.appendChild(make("h4", "sub-heading", "Limits applied"));
    var limits = result.limits;
    var limitRows = [
      "File size limit: " + limits.maxFileBytes + " bytes.",
      "Archive entry limit: " + limits.maxZipEntries + ".",
      "Uncompressed entry limit: " + limits.maxEntryBytes + " bytes.",
      "Total XML extraction limit: " + limits.maxTotalXmlBytes + " bytes.",
      "XML depth limit: " + limits.maxXmlDepth + ".",
      "XML node limit: " + limits.maxXmlNodes + ".",
      "Tracked revision limit: " + limits.maxRevisions + ".",
      "Comment limit: " + limits.maxComments + ".",
      "Diff token limit: " + limits.maxDiffTokensPerSide + " tokens per side.",
      "Diff comparison limit: " + limits.maxDiffCells + " cells."
    ];
    var limitsList = make("ul", "fact-list");
    limitRows.forEach(function (line) {
      limitsList.appendChild(make("li", "", line));
    });
    host.appendChild(limitsList);
  }

  function decodeBase64(base64) {
    var binary = atob(base64);
    var bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes;
  }

  function readFileBytes(file) {
    if (file.arrayBuffer) {
      return file.arrayBuffer().then(function (buffer) { return new Uint8Array(buffer); });
    }
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () { resolve(new Uint8Array(reader.result)); };
      reader.onerror = function () { reject(new Error("The file could not be read.")); };
      reader.readAsArrayBuffer(file);
    });
  }

  function markStale() {
    if (!state.currentResult) return;
    showPrompt("Inputs changed. Run the audit to refresh the result.");
  }

  function makeBrowserFailure(fileName, message) {
    return {
      status: "input_needed",
      statusTitle: "INPUT NEEDED",
      summary: (fileName ? fileName + ": " : "") + message + " No pass or fail result is shown.",
      errors: [{ code: "file_read_failed", file: fileName || "", message: message }],
      issues: [],
      log: { usable: false, provided: false, verifiedRows: [] }
    };
  }

  function setBusy(value) {
    busy = value;
    var run = byId("run-btn");
    run.disabled = value;
    run.textContent = value ? "Running audit" : "Run audit";
  }

  async function runAudit() {
    if (busy) return;
    if (!A) {
      showResult(makeBrowserFailure("", "The local auditor script did not load."));
      return;
    }
    setBusy(true);
    try {
      var result = await A.auditDocx({
        revisedBytes: state.revisedBytes,
        revisedName: state.revisedName || "revised.docx",
        cleanBytes: state.cleanBytes,
        cleanName: state.cleanName || "clean.docx",
        logText: byId("csv-input").value
      });
      showResult(result);
    } catch (err) {
      var detail = err && err.message ? err.message : "Unexpected browser error.";
      showResult(makeBrowserFailure(state.revisedName || "", "The audit could not complete in this browser. " + detail));
    } finally {
      setBusy(false);
    }
  }

  function downloadText(filename, text, mime) {
    var blob = new Blob([text], { type: mime });
    var url = URL.createObjectURL(blob);
    var link = document.createElement("a");
    link.href = url;
    link.download = filename;
    link.style.display = "none";
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
  }

  function fallbackCopy(text) {
    var area = document.createElement("textarea");
    area.value = text;
    area.setAttribute("readonly", "");
    area.style.position = "fixed";
    area.style.opacity = "0";
    document.body.appendChild(area);
    area.select();
    var ok = false;
    try { ok = document.execCommand("copy"); } catch (err) { ok = false; }
    document.body.removeChild(area);
    return ok;
  }

  function copyMarkdown() {
    if (!state.markdown) return;
    var text = state.markdown;
    var note = byId("export-note");
    var done = function () { note.textContent = "Markdown audit copied to the clipboard."; };
    var failed = function () { note.textContent = "Clipboard access was refused. Use Download Markdown audit instead."; };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done, function () {
        if (fallbackCopy(text)) done(); else failed();
      });
    } else if (fallbackCopy(text)) {
      done();
    } else {
      failed();
    }
  }

  function clearAll() {
    state.revisedBytes = null;
    state.revisedName = "";
    state.cleanBytes = null;
    state.cleanName = "";
    byId("revised-file").value = "";
    byId("clean-file").value = "";
    byId("csv-file").value = "";
    byId("csv-input").value = "";
    byId("revised-name").textContent = "No file selected";
    byId("clean-name").textContent = "No file selected";
    byId("csv-name").textContent = "No file selected";
    showPrompt("Load a revised DOCX file with tracked changes and run the audit.");
  }

  function loadSample() {
    if (!SAMPLE) {
      showResult(makeBrowserFailure("", "The bundled sample data is missing."));
      return;
    }
    try {
      state.revisedBytes = decodeBase64(SAMPLE.revisedBase64);
      state.revisedName = SAMPLE.revisedName || "samples/revised.docx";
      state.cleanBytes = decodeBase64(SAMPLE.cleanBase64);
      state.cleanName = SAMPLE.cleanName || "samples/clean.docx";
      byId("revised-file").value = "";
      byId("clean-file").value = "";
      byId("csv-file").value = "";
      byId("revised-name").textContent = state.revisedName;
      byId("clean-name").textContent = state.cleanName;
      byId("csv-name").textContent = "Pasted sample CSV";
      byId("csv-input").value = SAMPLE.changeLogCsv || "";
      runAudit();
    } catch (err) {
      showResult(makeBrowserFailure("sample-data.js", "The bundled sample data could not be decoded."));
    }
  }

  function wireEvents() {
    byId("run-btn").addEventListener("click", function () { runAudit(); });
    byId("clear-btn").addEventListener("click", function () { if (!busy) clearAll(); });
    byId("sample-btn").addEventListener("click", function () { if (!busy) loadSample(); });
    byId("csv-btn").addEventListener("click", function () {
      if (!state.csv || !state.currentResult || state.currentResult.status === "input_needed") return;
      downloadText("clearbrief-verified-change-log.csv", state.csv, "text/csv;charset=utf-8");
      byId("export-note").textContent = "Downloaded clearbrief-verified-change-log.csv.";
    });
    byId("md-btn").addEventListener("click", function () {
      if (!state.markdown || !state.currentResult || state.currentResult.status === "input_needed") return;
      downloadText("clearbrief-docx-audit-summary.md", state.markdown, "text/markdown;charset=utf-8");
      byId("export-note").textContent = "Downloaded clearbrief-docx-audit-summary.md.";
    });
    byId("copy-btn").addEventListener("click", function () { copyMarkdown(); });

    byId("revised-file").addEventListener("change", async function () {
      var file = byId("revised-file").files[0];
      if (!file) {
        state.revisedBytes = null;
        state.revisedName = "";
        byId("revised-name").textContent = "No file selected";
        markStale();
        return;
      }
      try {
        state.revisedBytes = await readFileBytes(file);
        state.revisedName = file.name;
        byId("revised-name").textContent = file.name;
        runAudit();
      } catch (err) {
        showResult(makeBrowserFailure(file.name, "The file could not be read in this browser."));
      }
    });

    byId("clean-file").addEventListener("change", async function () {
      var file = byId("clean-file").files[0];
      if (!file) {
        state.cleanBytes = null;
        state.cleanName = "";
        byId("clean-name").textContent = "No file selected";
        runAudit();
        return;
      }
      try {
        state.cleanBytes = await readFileBytes(file);
        state.cleanName = file.name;
        byId("clean-name").textContent = file.name;
        runAudit();
      } catch (err) {
        showResult(makeBrowserFailure(file.name, "The file could not be read in this browser."));
      }
    });

    byId("csv-file").addEventListener("change", async function () {
      var file = byId("csv-file").files[0];
      if (!file) {
        markStale();
        return;
      }
      try {
        var text = file.text ? await file.text() : "";
        byId("csv-input").value = text;
        byId("csv-name").textContent = file.name;
        runAudit();
      } catch (err) {
        showResult(makeBrowserFailure(file.name, "The change-log CSV could not be read in this browser."));
      }
    });

    byId("csv-input").addEventListener("input", function () {
      byId("csv-name").textContent = byId("csv-input").value.trim() === "" ? "No file selected" : "Pasted CSV";
      markStale();
    });
  }

  if (A) {
    showPrompt("Load a revised DOCX file with tracked changes and run the audit.");
  } else {
    renderBanner({
      status: "input_needed",
      statusTitle: "INPUT NEEDED",
      summary: "The local auditor script did not load. Check that docx-audit.js is beside index.html."
    });
    byId("result-body").hidden = true;
  }
  wireEvents();
})();
