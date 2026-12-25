// Per-platform default folders. Pure (platform, env and home are parameters) so every platform can be tested anywhere.
import { homedir } from "node:os";
import path from "node:path";

export function platformPaths(platform = process.platform, env = process.env, home = homedir()) {
  const p = platform === "win32" ? path.win32 : path.posix;
  const win = platform === "win32";
  const configRoot = win ? env.APPDATA || p.join(home, "AppData", "Roaming") : env.XDG_CONFIG_HOME || p.join(home, ".config");
  // macOS keeps the XDG layout so existing versions folders stay where they were.
  const dataRoot = win ? env.LOCALAPPDATA || p.join(home, "AppData", "Local") : env.XDG_DATA_HOME || p.join(home, ".local", "share");
  return {
    configDir: p.join(configRoot, "onenote-mcp"),
    dataDir: p.join(dataRoot, "onenote-mcp"),
    downloads: p.join(home, "Downloads"),
    // Where Windows builds before 2.2.0 kept the token file (also used by Linux/macOS today).
    legacyConfigDir: p.join(env.XDG_CONFIG_HOME || p.join(home, ".config"), "onenote-mcp"),
  };
}

// File names that Windows refuses (any extension), plus characters it never allows.
const RESERVED = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])$/i;

// A file or folder name that is valid on Windows, macOS and Linux.
export function safeFileName(s, fallback = "Untitled") {
  let n = (s || "")
    .replace(/[/\\:*?"<>|\x00-\x1f]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^\.+/, "")
    .slice(0, 120)
    .replace(/[. ]+$/, "");
  if (RESERVED.test(n.split(".")[0])) n = `_${n}`;
  return n || fallback;
}
