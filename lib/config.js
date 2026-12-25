// Settings, all from environment variables (see README "Configuration").
import { homedir } from "node:os";
import { join, resolve } from "node:path";
import { platformPaths } from "./paths.js";

export const PATHS = platformPaths();

export const env = (name, fallback = "") => (process.env[name] ?? "").trim() || fallback;
export const flag = (name, fallback = false) => {
  const v = env(name).toLowerCase();
  return v ? ["1", "true", "yes"].includes(v) : fallback;
};
export const list = (name) =>
  env(name)
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);
export const expandHome = (p) => resolve(p.replace(/^~(?=$|[\\/])/, homedir()));

export const READ_ONLY = flag("ONENOTE_READ_ONLY");
export const ALLOW_DELETE = flag("ONENOTE_ALLOW_DELETE");
export const DEFAULT_NOTEBOOK = env("ONENOTE_DEFAULT_NOTEBOOK");
export const DEFAULT_SECTION = env("ONENOTE_DEFAULT_SECTION");
export const DOWNLOAD_DIR = expandHome(env("ONENOTE_DOWNLOAD_DIR", PATHS.downloads));
export const EXPORT_DIR = expandHome(env("ONENOTE_EXPORT_DIR", DOWNLOAD_DIR));
export const CHROME_PATH = env("ONENOTE_CHROME_PATH");

// Versioning: local snapshots of pages, kept for RETENTION_DAYS.
export const VERSIONING = flag("ONENOTE_VERSIONING", true);
export const VERSION_DIR = expandHome(
  env("ONENOTE_VERSION_DIR", join(PATHS.dataDir, "versions"))
);
export const RETENTION_DAYS = Math.max(1, Number(env("ONENOTE_VERSION_RETENTION_DAYS", "30")) || 30);

export const AUDIT_LOG = env("ONENOTE_AUDIT_LOG") && expandHome(env("ONENOTE_AUDIT_LOG"));

// Local full-text index of page bodies (SQLite FTS5), kept next to the versions.
export const INDEX_FILE = expandHome(env("ONENOTE_INDEX_FILE", join(PATHS.dataDir, "search-index.sqlite")));

// Where OneNote lives in Graph: "me/onenote" (default), or e.g. "groups/<id>/onenote" / "sites/<id>/onenote" for team notebooks.
export const BASE_PATH = env("ONENOTE_BASE_PATH", "me/onenote").replace(/^\/+|\/+$/g, "");

// Transport: stdio (default) or http (streamable HTTP, bound to localhost and protected by a bearer token).
export const TRANSPORT = env("ONENOTE_TRANSPORT", "stdio").toLowerCase();
export const HTTP_HOST = env("ONENOTE_HTTP_HOST", "127.0.0.1");
export const HTTP_PORT = Number(env("ONENOTE_HTTP_PORT", "3333")) || 3333;
export const HTTP_TOKEN = env("ONENOTE_HTTP_TOKEN");
