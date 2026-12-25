#!/usr/bin/env node
// Save a version of every changed page (all sections, or --notebook / --section), then prune old versions.
// Meant to run on a schedule (cron, launchd, systemd, Task Scheduler); see README "Versioning".
//   node snapshot.js [--notebook "My Notebook"] [--section "Quick Notes"] [--force]
// With --index it refreshes the full-text search index instead (`npm run index`).
import { parseArgs } from "node:util";
import { VERSIONING } from "./lib/config.js";
import { resolveSection, visibleSections } from "./lib/onenote.js";
import { indexSections } from "./lib/searchindex.js";
import { snapshotSections } from "./lib/versions.js";

const { values } = parseArgs({
  options: { notebook: { type: "string" }, section: { type: "string" }, force: { type: "boolean", default: false }, index: { type: "boolean", default: false } },
});

if (!VERSIONING && !values.index) {
  console.error("Versioning is turned off (ONENOTE_VERSIONING=false).");
  process.exit(1);
}

try {
  const sections = values.section
    ? [{ info: await resolveSection({ notebook: values.notebook, section: values.section }) }]
    : await visibleSections(values.notebook);
  const complete = !values.section && !values.notebook;
  if (values.index) {
    const r = await indexSections(sections, { force: values.force, complete });
    console.log(`${new Date().toISOString()} sections=${r.sections} pages=${r.pagesChecked} indexed=${r.indexed} unchanged=${r.unchanged} removed=${r.removed} failed=${r.failed.length}`);
    for (const f of r.failed) console.log(`  failed: ${f.page ?? f.section}: ${f.error}`);
    process.exit(r.failed.length ? 2 : 0);
  }
  const r = await snapshotSections(sections, { force: values.force, complete, reason: "scheduled" });
  console.log(
    `${new Date().toISOString()} sections=${r.sections} pages=${r.pagesChecked} saved=${r.saved} unchanged=${r.unchanged} ` +
      `pruned=${r.pruned} failed=${r.failed.length}`
  );
  for (const f of r.failed) console.log(`  failed: ${f.page ?? f.section}: ${f.error}`);
  process.exit(r.failed.length ? 2 : 0);
} catch (e) {
  console.error(e.message);
  process.exit(1);
}
