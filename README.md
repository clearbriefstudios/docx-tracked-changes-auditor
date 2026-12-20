# DOCX Tracked-Changes Delivery Auditor

A static local browser tool from ClearBrief Studios for proofreaders and publishing teams that deliver Word documents with Track Changes.

## Purpose

A revised DOCX, its clean copy and its change log should agree before delivery. This tool reads OOXML inside the browser tab. It extracts every tracked insertion and deletion, with the author and date of each revision. It builds accepted and rejected text projections. It lists reviewer comments and then cross-checks an optional change-log CSV. When a clean DOCX is supplied, it compares the accepted revised text with the clean copy and reports the first character difference.

The accepted projection keeps inserted runs and drops deleted runs. The rejected projection keeps deleted runs and drops inserted runs. Nested revisions are recorded at each nesting level with a parent link. Text inside both an insertion and a deletion appears in neither projection, which keeps nested conflicts deterministic. Paragraph ends become newline characters. Table cells are separated by tabs.

This project raises the scope beyond the Proofreading Change-Log Verifier because it parses real DOCX ZIP archives and OOXML parts, handles nested revisions and comments, and checks the clean delivery copy itself.

## Inputs

- **Revised DOCX (required):** a Word `.docx` file containing `word/document.xml`. Tracked changes are read from `w:ins` and `w:del` elements, including `w:delText` runs. Comments are read from `word/comments.xml`, with resolution state from `w:done` or `w15:done` and from `word/commentsExtended.xml` when present.
- **Clean copy DOCX (optional):** a Word `.docx` file with the accepted final text. Its text projection is compared with the accepted projection of the revised file.
- **Change-log CSV (optional):** open a local `.csv` file or paste text into the CSV box. The header needs `before` and `after` columns. `line` and `rule` columns are optional. Column order is free and names are case-insensitive. Recognized header names are `line,before,after,rule`, `line_number`, `ln`, `paragraph`, `old`, `original`, `from`, `find`, `new`, `replacement`, `to`, `replace`, `category`, `type`, `note` and `reason`. Quoted fields, doubled quotes, commas inside quotes and line breaks inside quotes are supported. Blank lines are skipped.

The **Load ClearBrief sample** button loads a bundled passing example from `sample-data.js`. The same files are in `samples/revised.docx`, `samples/clean.docx` and `samples/change-log.csv`. Rebuild them with `node scripts/build-samples.mjs`.

## Outputs

- Status banner with `PASS`, `FAIL`, `REVIEW LIMITED` or `INPUT NEEDED`. A failed archive read always shows `INPUT NEEDED` and the blocking error code.
- Revision counts by type and nested revision count. Author totals are paired with a revision table. Columns show id and author. Date and text appear next to log coverage.
- Comment table with id and author. Each comment also shows date and resolved state. The comment text and body reference marker are listed. Unresolved comment count and orphan count are reported. Comments do not fail the delivery check by themselves.
- Change-log check with row status and containment results for before and after. Linked insertion and deletion counts are shown for each row. Line warnings appear on the row.
- Unlogged revision list. Each item shows revision type and id. It also lists the author and date. The uncovered revision text is quoted.
- Clean copy comparison with `PASS` or `FAIL`, mismatch count and the first differing character with context snippets.
- Limitation list and skipped optional checks. Archive statistics and the applied limits are shown as well.
- Verified change-log CSV download with header `line,before,after,rule`. Only verified rows are exported. CSV fields are quoted when needed. When no row passes verification, the download contains the header only.
- Markdown audit summary download and copy. The summary includes status and revision counts. Blocking issues are listed with rule codes. It lists comments and log rows. Unlogged revisions appear too. The clean copy comparison and limitations are included. Archive checks and the applied limits close the file.

The auditor never rewrites a Word file. Exports are generated from the current in-memory audit result.

## Privacy

Files stay in the browser tab. File inputs are read with `FileReader` or `arrayBuffer()` and CSV text with `File.text()`. ZIP parsing runs in `docx-audit.js`, compressed entries use `DecompressionStream("deflate-raw")` where available, and XML is parsed by a bounded pure JavaScript tokenizer. Exports use `Blob` and `URL.createObjectURL`. The page makes no network request, has no backend, loads no remote script or font, sets no cookie and uses no browser storage.

## Run

Open `index.html` directly in a modern browser, or serve the folder locally:

```bash
cd outputs/docx-tracked-changes-auditor
python3 -m http.server 8080
```

Then visit `http://localhost:8080`.

## Tests

Node v22 or newer is required. There are no external dependencies.

```bash
cd outputs/docx-tracked-changes-auditor
node --check docx-audit.js
node --check sample-data.js
node --check app.js
node --test tests/*.mjs
```

The suite builds minimal DOCX ZIP fixtures in memory with stored and deflated entries. It covers tracked insertions and deletions, plus nested revisions. Comments are tested with resolved and unresolved state. Projection tests cover table text and XML entities. Parser limits are tested as well. The suite also covers encrypted archives and ZIP64 rejection. Unsupported compression and malformed archives fail closed. CSV parsing tests cover quoting and aliases. Log tests cover unlogged revisions and flagged rows. Clean copy tests cover a mismatch and a matching copy. Exports are tested for CSV and Markdown output. The bundled sample is audited end to end. Static checks cover remote requests and house style.

## Limits

- Only OOXML `.docx` archives with stored or deflate entries are read. Legacy `.doc`, macro-enabled `.docm`, `.odt`, PDF and rich text files are not parsed.
- Password-protected DOCX files, OLE containers, ZIP64 archives, multi-volume archives, duplicate entry names, unsafe paths, unsupported compression methods, corrupt headers, CRC mismatches, bad deflate streams and malformed XML fail closed as `INPUT NEEDED`.
- File size limit: 20 MB (20971520 bytes). Archive entry limit: 2000. Uncompressed entry limit: 10 MB. Total extracted XML limit: 30 MB. XML depth limit: 120. XML node limit: 300000. Tracked revision limit: 10000. Comment limit: 5000.
- Text projection reads `w:body` in `word/document.xml`. Content in headers and footers is skipped. The same applies to footnotes or endnotes. Drawings and text boxes are skipped too. Comments come from `word/comments.xml`. Alternate content branches are not deduplicated.
- Paragraph ends emit a newline. Table cells emit a tab before the next cell in the same row. Tabs emit a tab character and line breaks emit a newline. No whitespace normalization is applied, so run boundaries and spacing must match exactly.
- Formatting change records, paragraph mark revisions, table mark revisions and move revisions (`w:moveFrom` and `w:moveTo`) are not audited as normal text revisions. They produce `REVIEW LIMITED`. Move text does feed the accepted and rejected projections, but moves are not matched against the change log.
- A clean copy that still contains tracked markers, including text revisions, move revisions, formatting change records or property mark revisions, produces `REVIEW LIMITED` even when its accepted text matches.
- Change-log matching is exact and case-sensitive. Log coverage is computed from verified rows only. A deletion revision is covered when a verified row's `before` field contains the trimmed revision text. An insertion revision is covered when a verified row's `after` field contains the trimmed revision text. A revision split into several XML revision elements needs coverage for each element.
- Each log row needs `before` or `after` text. A non-empty `before` value must appear in the rejected text. A non-empty `after` value must appear in the accepted text. A row must also link to at least one tracked revision or it is flagged as `no_matching_revision`.
- A missing `line` or `rule` value is accepted. A supplied `line` value must be a positive whole number. A logged line that differs from the extracted text line is reported as a warning on a verified row and does not fail the audit. Duplicate rows and missing fields are flagged. So are identical before and after text. Wrong column counts are flagged too.
- Unresolved comments and comments without a body marker are reported for information. They do not change the status by themselves.
- Clean copy comparison is exact string comparison of the two accepted projections. For a mismatching document, the token mismatch count uses a longest common subsequence diff on the trimmed differing section, bounded to 1500 tokens per side and 1500000 cells. Larger sections fall back to an approximate differing character count.
- If no change-log CSV is supplied, log checks are skipped and listed under skipped optional checks. If no clean DOCX is supplied, the copy comparison is skipped and listed in the same way.
- Browsers without `DecompressionStream("deflate-raw")` can still read stored DOCX entries. Compressed entries fail closed as `INPUT NEEDED`.
