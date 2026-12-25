// Live test of the v2.2 tools against ONENOTE_TEST_NOTEBOOK / ONENOTE_TEST_SECTION (needs `npm run login`).
// Creates pages tagged "onenote-mcp v2.2 test"; they are deleted at the end when ONENOTE_ALLOW_DELETE=true.
import { mkdtemp } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { NOTEBOOK, SECTION, connect, requireTarget } from "./config.mjs";

requireTarget();
const dir = await mkdtemp(join(tmpdir(), "onenote-mcp-v22-"));
process.env.ONENOTE_VERSION_DIR = join(dir, "versions");
process.env.ONENOTE_EXPORT_DIR = join(dir, "export");
process.env.ONENOTE_INDEX_FILE = join(dir, "index.sqlite");
const c = await connect("new-features-test");
let failed = 0;
const check = (label, ok, detail = "") => {
  if (!ok) failed++;
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${ok ? "" : `\n      ${String(detail).slice(0, 300)}`}`);
};
async function call(name, args = {}) {
  const r = await c.callTool({ name, arguments: args });
  const out = r.content[0].text;
  check(name, !r.isError, out);
  return r.isError ? null : out;
}
const json = (s) => (s ? JSON.parse(s) : null);
const target = { notebook: NOTEBOOK, section: SECTION };
const word = `zebrafish${Date.now()}`;
const title = `onenote-mcp v2.2 test ${word}`;

const created = json(await call("create_page", { title, format: "markdown", ...target, content: `# Heading\n\nSecret word ${word}\n\n- [ ] first task\n- [x] done task\n\n## Table\n\n| a | b |\n|---|---|\n| 1 | 2 |\n\nline  \nbreak\n\n---\n` }));
const pageId = created?.id;
check("markdown page has to-dos", (await call("read_page", { pageId, format: "markdown" }))?.includes("- [x]"));
check("read_page heading", (await call("read_page", { pageId, heading: "Table" }))?.startsWith("## Table"));
await call("append_to_page", { pageId, format: "text", html: "Appended paragraph one\n\nparagraph two" });
await call("update_page", { pageId, format: "markdown", changes: [{ target: "body", action: "append", content: "**bold** appended" }] });

const toc = json(await call("get_notebook_toc", { notebook: NOTEBOOK }));
check("toc lists the new page", JSON.stringify(toc).includes(pageId));
check("recent_pages lists it", (await call("recent_pages", { notebook: NOTEBOOK, limit: 10 }))?.includes(pageId));

const tables = json(await call("read_table", { pageId }));
check("read_table finds the table", tables?.[0]?.rows?.[1]?.[1]?.text === "2", JSON.stringify(tables));
await call("update_table_cell", { pageId, table: 0, row: 1, column: 1, content: "42" });
check("table cell changed", json(await call("read_table", { pageId }))?.[0]?.rows?.[1]?.[1]?.text === "42");

await call("index_pages", target);
const hits = json(await call("search_content", { query: word, notebook: NOTEBOOK }));
check("search_content finds the secret word", hits?.results?.some((h) => h.id === pageId), JSON.stringify(hits));

await call("export_notebook", { notebook: NOTEBOOK, format: "markdown", outputDir: join(dir, "nb") });

if ((await c.listTools()).tools.some((t) => t.name === "move_page")) {
  const to = process.env.ONENOTE_TEST_SECTION_2;
  if (to) {
    const moved = json(await call("move_page", { pageId, toNotebook: NOTEBOOK, toSection: to }));
    if (moved) await call("delete_page", { pageId: moved.newPageId });
  } else {
    console.log("SKIP  move_page (set ONENOTE_TEST_SECTION_2 to a second section you own)");
    await call("delete_page", { pageId });
  }
} else {
  console.log(`\nNOTE  delete is disabled; remove the test page manually: "${title}"`);
}
await c.close();
console.log(failed ? `\n${failed} check(s) failed` : "\nAll new-feature checks passed");
process.exit(failed ? 1 : 0);
