// Read OneNote tables from page HTML (fetched with includeIDs=true) and rebuild one with a changed cell.
import { decode } from "./export.js";

const attr = (tag, name) => tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];
const plain = (html) => decode(html.replace(/<br\s*\/?>/gi, "\n").replace(/<[^>]+>/g, "")).trim();

// [{ index, id, dataId, html, rows: [[{ id, text, html }]] }]
export function readTables(pageHtml) {
  const tables = [];
  for (const m of pageHtml.matchAll(/<table\b[^>]*>[\s\S]*?<\/table>/gi)) {
    const html = m[0];
    const rows = [...html.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)].map((r) =>
      [...r[1].matchAll(/<(td|th)\b([^>]*)>([\s\S]*?)<\/\1>/gi)].map((c) => ({ id: attr(c[2], "id") ?? attr(c[2], "data-id"), text: plain(c[3]), html: c[3] }))
    );
    const open = html.match(/^<table\b[^>]*>/i)[0];
    tables.push({ index: tables.length, id: attr(open, "id"), dataId: attr(open, "data-id"), html, rows });
  }
  return tables;
}

// Table HTML with one cell's content replaced (row/column are 0-based). Content is HTML.
export function setCell(tableHtml, row, column, content) {
  let r = -1;
  return tableHtml.replace(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi, (rowHtml) => {
    if (++r !== row) return rowHtml;
    let c = -1;
    return rowHtml.replace(/(<(td|th)\b[^>]*>)([\s\S]*?)(<\/\2>)/gi, (cell, open, _t, _inner, close) => (++c === column ? `${open}${content}${close}` : cell));
  });
}
