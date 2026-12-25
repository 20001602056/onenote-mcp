// Local full-text index of page bodies (Graph can't search inside pages), using Node's built-in SQLite with FTS5.
// Built incrementally: a page is downloaded again only when its lastModifiedDateTime changed.
// The index holds page text, so it is stored with the same private permissions as the versions folder.
import { chmod, mkdir } from "node:fs/promises";
import { dirname } from "node:path";
import { INDEX_FILE } from "./config.js";
import { toText } from "./export.js";
import { getAll, graph } from "./graph.js";
import { NEED_PATHS, isPageBlocked } from "./guardrail.js";
import { stripFullres } from "./onenote.js";

const handles = new Map();
export async function openIndex(file = INDEX_FILE) {
  if (handles.has(file)) return handles.get(file);
  const { DatabaseSync } = await import("node:sqlite");
  await mkdir(dirname(file), { recursive: true, mode: 0o700 });
  const d = new DatabaseSync(file);
  // The server and a scheduled `npm run index` may write at the same time.
  d.exec("PRAGMA journal_mode = WAL; PRAGMA busy_timeout = 5000;");
  d.exec(`
    CREATE TABLE IF NOT EXISTS pages (id TEXT PRIMARY KEY, title TEXT, notebook TEXT, section TEXT, section_id TEXT, section_path TEXT, modified TEXT, seen INTEGER);
    CREATE VIRTUAL TABLE IF NOT EXISTS pages_fts USING fts5(title, body, page_id UNINDEXED, tokenize = 'unicode61 remove_diacritics 2');
  `);
  await chmod(file, 0o600).catch(() => {});
  handles.set(file, d);
  return d;
}

export function closeIndex(file = INDEX_FILE) {
  handles.get(file)?.close();
  handles.delete(file);
}

// FTS5 query from free text: every word must appear (prefix match on each), quotes and operators are neutralised.
export const ftsQuery = (s) =>
  (s.match(/[\p{L}\p{N}_]+/gu) || []).map((w) => `"${w}"*`).join(" ");

// One transaction per page, so a failure never leaves a new modified time without its text.
export function upsertPage(d, p) {
  d.exec("BEGIN IMMEDIATE");
  try {
    upsertPageRows(d, p);
    d.exec("COMMIT");
  } catch (e) {
    d.exec("ROLLBACK");
    throw e;
  }
}

function upsertPageRows(d, p) {
  d.prepare("DELETE FROM pages_fts WHERE page_id = ?").run(p.id);
  d.prepare(
    "INSERT INTO pages (id, title, notebook, section, section_id, section_path, modified, seen) VALUES (?,?,?,?,?,?,?,1) " +
      "ON CONFLICT(id) DO UPDATE SET title=excluded.title, notebook=excluded.notebook, section=excluded.section, section_id=excluded.section_id, " +
      "section_path=excluded.section_path, modified=excluded.modified, seen=1"
  ).run(p.id, p.title ?? "", p.notebook ?? "", p.section ?? "", p.sectionId ?? "", p.sectionPath ?? null, p.modified ?? "");
  d.prepare("INSERT INTO pages_fts (title, body, page_id) VALUES (?,?,?)").run(p.title ?? "", p.body ?? "", p.id);
}

// Index every changed page in the given sections (from visibleSections). complete=true also drops pages that no longer exist.
export async function indexSections(sections, { force = false, complete = false, file } = {}) {
  const d = await openIndex(file);
  const result = { sections: sections.length, pagesChecked: 0, indexed: 0, unchanged: 0, removed: 0, failed: [] };
  const known = new Map(d.prepare("SELECT id, modified FROM pages").all().map((r) => [r.id, r.modified]));
  const seen = new Set();
  let listedAll = true;
  for (const s of sections) {
    let pages;
    try {
      pages = await getAll(`/sections/${s.info.id}/pages?$select=id,title,lastModifiedDateTime&$top=100`);
    } catch (e) {
      listedAll = false;
      result.failed.push({ section: s.info.name, error: e.message.slice(0, 200) });
      continue;
    }
    for (const p of pages) {
      if (isPageBlocked(p, s.info)) continue;
      seen.add(p.id);
      result.pagesChecked++;
      if (!force && known.get(p.id) === p.lastModifiedDateTime) {
        result.unchanged++;
        continue;
      }
      try {
        const html = stripFullres(await graph(`/pages/${p.id}/content`, { raw: true }));
        upsertPage(d, {
          id: p.id, title: p.title, notebook: s.info.notebook, section: s.info.name, sectionId: s.info.id,
          sectionPath: s.info.path, modified: p.lastModifiedDateTime, body: toText(html),
        });
        result.indexed++;
      } catch (e) {
        result.failed.push({ page: p.title, pageId: p.id, error: e.message.slice(0, 200) });
      }
    }
  }
  if (complete && listedAll) {
    for (const id of known.keys()) {
      if (seen.has(id)) continue;
      d.prepare("DELETE FROM pages_fts WHERE page_id = ?").run(id);
      d.prepare("DELETE FROM pages WHERE id = ?").run(id);
      result.removed++;
    }
  }
  result.total = d.prepare("SELECT count(*) AS n FROM pages").get().n;
  return result;
}

// Matches for a free-text query. The guardrail is applied now, not when the page was indexed, so rule changes take effect at once.
export async function searchIndex(query, { limit = 20, notebook, file } = {}) {
  const match = ftsQuery(query);
  if (!match) return [];
  const d = await openIndex(file);
  const rows = d
    .prepare(
      "SELECT p.id, p.title, p.notebook, p.section, p.section_id, p.section_path, p.modified, " +
        "snippet(pages_fts, 1, '[', ']', ' … ', 24) AS snippet FROM pages_fts JOIN pages p ON p.id = pages_fts.page_id " +
        "WHERE pages_fts MATCH ? ORDER BY bm25(pages_fts, 4.0, 1.0) LIMIT ?"
    )
    .all(match, limit * 5 + 50);
  const out = [];
  for (const r of rows) {
    if (notebook && r.notebook.toLowerCase() !== notebook.toLowerCase()) continue;
    const section = { id: r.section_id, name: r.section, notebook: r.notebook, path: r.section_path };
    if (NEED_PATHS && section.path == null) continue; // path rules can't be checked, so don't show it
    if (isPageBlocked({ id: r.id, title: r.title }, section)) continue;
    out.push({ title: r.title, id: r.id, notebook: r.notebook, section: r.section, sectionId: r.section_id, modified: r.modified, snippet: r.snippet });
    if (out.length >= limit) break;
  }
  return out;
}

export async function indexStatus(file) {
  const d = await openIndex(file);
  const r = d.prepare("SELECT count(*) AS pages, max(modified) AS newestPage FROM pages").get();
  return { pages: r.pages, newestPageModified: r.newestPage, file: file ?? INDEX_FILE };
}
