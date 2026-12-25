// Offline checks (no Microsoft sign-in needed): HTML conversion for export, and guardrail rule matching.
process.env.ONENOTE_BLOCKED_SECTIONS = "Credentials,0-ABC!123,My Notebook/Private/**";
process.env.ONENOTE_BLOCKED_PAGES = "Passwords*,0-PAGE!9";
process.env.ONENOTE_PROTECTED_SECTIONS = "Archive";
process.env.ONENOTE_PROTECTED_PAGES = "_Global,Work/*/Runbook";

const { toMarkdown, toText, unposition, safeName, decode } = await import("../lib/export.js");
const g = await import("../lib/guardrail.js");

let failed = 0;
function check(label, ok, detail = "") {
  if (!ok) failed++;
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${ok ? "" : `\n      ${detail}`}`);
}
const throws = (fn, needle) => {
  try {
    fn();
    return false;
  } catch (e) {
    return e.message.includes(needle);
  }
};

// ---- Conversion ----
const page = `<html><head><title>T &amp; x</title></head><body data-absolute-enabled="true" style="font-family:Calibri">
  <div style="position:absolute;left:48px;top:120px;width:576px">
    <h2 style="color:#2e75b5">Overview</h2>
    <p data-tag="to-do">Open task</p>
    <p data-tag="to-do:completed">Done task</p>
    <ul><li>Item with <a href="https://example.com">link</a></li><li>Run <span style="font-family:consolas">npm test</span></li></ul>
    <table><tr><td>A</td><td>B | C</td></tr><tr><td>1</td><td>2</td></tr></table>
    <img src="assets/x.png" alt="pic" />
    <object data-attachment="notes.txt" type="text/plain" data="assets/notes.txt"></object>
    <p>Q&#39;s &lt;tag&gt;</p>
  </div></body></html>`;

const md = toMarkdown(page);
check("md heading", md.includes("## Overview"), md);
check("md open to-do", md.includes("- [ ] Open task"), md);
check("md done to-do", md.includes("- [x] Done task"), md);
check("md link", md.includes("[link](https://example.com)"), md);
check("md inline code", md.includes("`npm test`"), md);
check("md table header", /\| A \| B \\\| C \|\n\| --- \| --- \|\n\| 1 \| 2 \|/.test(md), md);
check("md image", md.includes("![pic](assets/x.png)"), md);
check("md attachment", md.includes("[Attachment: notes.txt](assets/notes.txt)"), md);
check("md keeps content after a self-closing attachment", toMarkdown('<p>a</p><object data-attachment="f.txt" data="x/f.txt" type="text/plain" /><p>after</p>').includes("after"));
check("md entities", md.includes("Q's <tag>") || md.includes("Q's \\<tag\\>"), md);

const txt = toText(page);
check("text to-dos", txt.includes("[ ] Open task") && txt.includes("[x] Done task"), txt);
check("text list", txt.includes("- Item with link"), txt);
check("text table", txt.includes("A\tB | C"), txt);
check("text attachment", txt.includes("[attachment: notes.txt]"), txt);
check("text entities", txt.includes("Q's <tag>"), txt);
check("text no stray indentation", !/\n[ \t]+\S/.test(txt), JSON.stringify(txt));

check("unposition", unposition('<div style="position:absolute;left:48px;top:120px;width:576px">') === '<div style="width:576px">');
check("safeName", safeName('a/b:c*?"<>|  d') === "a-b-c------ d" && safeName("") === "Untitled");
check("decode", decode("&#x1F600;&amp;&nbsp;") === "😀& ");

// ---- Guardrail rules ----
const sec = (name, path, id = "s1") => ({ id, name, path });
check("blocked section by name (any case)", g.isSectionBlocked(sec("CREDENTIALS", null)));
check("blocked section by id", g.isSectionBlocked(sec("Renamed", null, "0-abc!123")));
check("blocked section by path **", g.isSectionBlocked(sec("Bank", "My Notebook/Private/Deep/Bank")));
check("other section allowed", !g.isSectionBlocked(sec("Work", "My Notebook/Work")));
check("path rule needs a path", !g.isSectionBlocked(sec("Bank", null)));

const work = sec("Claude", "My Notebook/Claude");
check("blocked page by title wildcard", g.isPageBlocked({ id: "p1", title: "passwords 2026" }, work));
check("blocked page by id", g.isPageBlocked({ id: "0-PAGE!9", title: "x" }, work));
check("page in blocked section blocked", g.isPageBlocked({ id: "p1", title: "x" }, sec("Credentials", null)));
check("normal page allowed", !g.isPageBlocked({ id: "p1", title: "Notes" }, work));

check("protected section: read ok", (g.checkSection(sec("Archive", null)), true));
check("protected section: write refused", throws(() => g.checkSection(sec("Archive", null), { write: true }), "read-only"));
check("protected page: read ok", (g.checkPage({ id: "p", title: "_Global" }, work), true));
check("protected page: write refused", throws(() => g.checkPage({ id: "p", title: "_global" }, work, { write: true }), "read-only"));
check(
  "protected page by path (* = one level)",
  throws(() => g.checkPage({ id: "p", title: "Runbook" }, sec("Ops", "Work/Ops"), { write: true }), "read-only") &&
    !throws(() => g.checkPage({ id: "p", title: "Runbook" }, sec("Ops", "Work/Team/Ops"), { write: true }), "read-only")
);
check("new page with blocked title refused", throws(() => g.checkNewPageTitle("Passwords", work), "guardrail"));
check("new section with blocked name refused", throws(() => g.checkNewSection("credentials", "My Notebook"), "guardrail"));
check("new section inside blocked group refused", throws(() => g.checkNewSection("New", "My Notebook/Private"), "guardrail"));
check("stored version without path refused when path rules exist", throws(() => g.checkStored({ id: "p", title: "x" }, sec("Work", null)), "guardrail"));

// ---- Platform paths and file names ----
const { platformPaths, safeFileName } = await import("../lib/paths.js");
const win = platformPaths("win32", { APPDATA: "C:\\Users\\a\\AppData\\Roaming", LOCALAPPDATA: "C:\\Users\\a\\AppData\\Local" }, "C:\\Users\\a");
check("windows config dir", win.configDir === "C:\\Users\\a\\AppData\\Roaming\\onenote-mcp", win.configDir);
check("windows data dir", win.dataDir === "C:\\Users\\a\\AppData\\Local\\onenote-mcp", win.dataDir);
check("windows falls back to the profile", platformPaths("win32", {}, "C:\\Users\\a").dataDir === "C:\\Users\\a\\AppData\\Local\\onenote-mcp");
const lin = platformPaths("linux", { XDG_DATA_HOME: "/data", XDG_CONFIG_HOME: "/cfg" }, "/home/a");
check("linux honours XDG", lin.dataDir === "/data/onenote-mcp" && lin.configDir === "/cfg/onenote-mcp", JSON.stringify(lin));
const mac = platformPaths("darwin", {}, "/Users/a");
check("macOS keeps the existing layout", mac.dataDir === "/Users/a/.local/share/onenote-mcp" && mac.downloads === "/Users/a/Downloads", JSON.stringify(mac));
check("safeFileName: illegal characters", safeFileName('a<b>:c"d/e\\f|g?h*') === "a-b--c-d-e-f-g-h-");
check("safeFileName: reserved Windows names", safeFileName("CON") === "_CON" && safeFileName("nul.txt") === "_nul.txt" && safeFileName("com1") === "_com1");
check("safeFileName: trailing dots and spaces", safeFileName("Notes. . ") === "Notes");
check("safeFileName: empty falls back", safeFileName("...") === "Untitled" && safeFileName("") === "Untitled");

// ---- Markdown / text input ----
const { markdownToHtml, textToHtml, toBodyHtml } = await import("../lib/markdown.js");
const mdHtml = markdownToHtml("# Title\n\nSome **bold** text\n\n- [ ] open\n- [x] done\n\n| a | b |\n|---|---|\n| 1 | 2 |\n\n```js\nx<1\n```");
check("markdown: heading and bold", mdHtml.includes("<h1>Title</h1>") && mdHtml.includes("<strong>bold</strong>"), mdHtml);
check("markdown: to-do tags", mdHtml.includes('<p data-tag="to-do">open</p>') && mdHtml.includes('<p data-tag="to-do:completed">done</p>'), mdHtml);
check("markdown: table and code", mdHtml.includes("<table>") && mdHtml.includes("<pre><code") && mdHtml.includes("x&lt;1"), mdHtml);
const voids = markdownToHtml("a  \nb\n\n---\n\n![alt](https://example.com/x.png)");
check("markdown: void tags are self-closed (XHTML)", voids.includes("<br />") && voids.includes("<hr />") && /<img [^>]*\/>/.test(voids) && !/<(br|hr)>/.test(voids), voids);
check("text: paragraphs escaped", textToHtml("a < b\nline2\n\nsecond") === "<p>a &lt; b<br />line2</p>\n<p>second</p>", textToHtml("a < b\nline2\n\nsecond"));
check("html passes through", toBodyHtml("<p>x</p>", "html") === "<p>x</p>" && toBodyHtml("<p>x</p>") === "<p>x</p>");

const { sectionUnderHeading } = await import("../lib/export.js");
const doc = "# Top\n\nintro\n\n## A\n\nalpha\n\n### A1\n\ndeep\n\n## B\n\nbeta\n";
check("heading: includes sub-headings, stops at the next sibling", sectionUnderHeading(doc, "a") === "## A\n\nalpha\n\n### A1\n\ndeep\n", JSON.stringify(sectionUnderHeading(doc, "a")));
check("heading: last section runs to the end", sectionUnderHeading(doc, "B") === "## B\n\nbeta\n");
check("heading: missing heading refused", throws(() => sectionUnderHeading(doc, "Nope"), "not found"));

// ---- Tables ----
const { readTables, setCell } = await import("../lib/tables.js");
const tbl = '<p>x</p><table id="table:{A}{1}"><tr id="tr:{B}"><td id="td:{C}"><p>H1</p></td><td id="td:{D}"><p>H2 &amp; more</p></td></tr><tr><td><p>1</p></td><td><p>2</p></td></tr></table>';
const [t0] = readTables(tbl);
check("table: reads rows, ids and text", t0.rows.length === 2 && t0.rows[0][1].text === "H2 & more" && t0.id === "table:{A}{1}" && t0.rows[0][0].id === "td:{C}", JSON.stringify(t0.rows));
check("table: sets one cell", readTables(setCell(t0.html, 1, 0, "<p>9</p>"))[0].rows.map((r) => r.map((c) => c.text).join("|")).join(";") === "H1|H2 & more;9|2");

// ---- Full-text index (SQLite FTS5) and guardrail filtering ----
const { mkdtemp, rm } = await import("node:fs/promises");
const { tmpdir } = await import("node:os");
const { join } = await import("node:path");
const idxDir = await mkdtemp(join(tmpdir(), "onenote-index-test-"));
const idxFile = join(idxDir, "index.sqlite");
const si = await import("../lib/searchindex.js");
const d = await si.openIndex(idxFile);
const put = (id, title, section, path, body) => si.upsertPage(d, { id, title, notebook: "My Notebook", section, sectionId: `s-${section}`, sectionPath: path, modified: "2026-01-01", body });
put("p1", "Quarterly plan", "Work", "My Notebook/Work", "Budget review and hiring plan for the quarter");
put("p2", "Bank", "Credentials", "My Notebook/Credentials", "budget password hunter2");
put("p3", "Passwords 2026", "Work", "My Notebook/Work", "budget passwords");
put("p4", "Roadmap", "Private stuff", "My Notebook/Private/Stuff", "budget secret roadmap");
const hits = await si.searchIndex("budget", { file: idxFile });
check("index: finds matches, hides blocked sections and pages", hits.map((h) => h.id).join() === "p1", JSON.stringify(hits.map((h) => h.id)));
check("index: snippet marks the match", hits[0].snippet.includes("[Budget]") || hits[0].snippet.toLowerCase().includes("[budget]"), hits[0].snippet);
check("index: prefix and multi-word", (await si.searchIndex("hir pla", { file: idxFile })).length === 1);
check("index: operators are neutralised", (await si.searchIndex('"; DROP TABLE pages; -- OR NEAR(', { file: idxFile })).length === 0);
put("p1", "Quarterly plan", "Work", "My Notebook/Work", "Completely different words");
check("index: re-indexing replaces the old text", (await si.searchIndex("hiring", { file: idxFile })).length === 0 && (await si.searchIndex("different", { file: idxFile })).length === 1);
check("index: status counts pages", (await si.indexStatus(idxFile)).pages === 4);
si.closeIndex(idxFile);
await rm(idxDir, { recursive: true, force: true });

console.log(failed ? `\n${failed} check(s) failed` : "\nAll conversion and guardrail checks passed");
process.exit(failed ? 1 : 0);
