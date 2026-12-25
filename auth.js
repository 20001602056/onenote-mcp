// Microsoft sign-in via device code flow.
// Tokens are kept in the macOS Keychain, or in a 0600 file on other platforms.
import { execFileSync } from "node:child_process";
import { chmodSync, existsSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from "node:fs";
import { delimiter, dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { platformPaths } from "./lib/paths.js";

// Microsoft's public "Microsoft Graph Command Line Tools" client — no app registration needed.
const CLIENT_ID = process.env.ONENOTE_CLIENT_ID || "14d82eec-204b-4c2f-b7e8-296a70dab67e";
// "consumers" = personal Microsoft accounts. Use "organizations", "common" or a tenant id for work/school accounts.
const TENANT = process.env.ONENOTE_TENANT || "consumers";
const AUTHORITY = `https://login.microsoftonline.com/${TENANT}/oauth2/v2.0`;
const SCOPE = process.env.ONENOTE_SCOPES?.trim() || "Notes.ReadWrite User.Read offline_access";
const KC_SERVICE = "onenote-mcp";
const KC_ACCOUNT = "graph-token";
const PATHS = platformPaths();
const USE_KEYCHAIN = process.platform === "darwin" && !process.env.ONENOTE_TOKEN_FILE;
const TOKEN_FILE = process.env.ONENOTE_TOKEN_FILE || join(PATHS.configDir, "tokens.json");
const LEGACY_TOKEN_FILE = join(PATHS.legacyConfigDir, "tokens.json");
// Linux: the desktop keyring through `secret-tool` (libsecret), only when ONENOTE_TOKEN_STORE=keyring. Off by default because cron and
// systemd jobs (e.g. scheduled snapshots) usually can't reach an unlocked keyring.
const onPath = (cmd) => (process.env.PATH || "").split(delimiter).some((d) => d && existsSync(join(d, cmd)));
const USE_SECRET_TOOL =
  process.platform === "linux" && !process.env.ONENOTE_TOKEN_FILE && process.env.ONENOTE_TOKEN_STORE === "keyring" && onPath("secret-tool");
const STORE_NAME = USE_KEYCHAIN ? `macOS Keychain (service: ${KC_SERVICE})` : USE_SECRET_TOOL ? "the system keyring (secret-tool)" : TOKEN_FILE;

function readTokenFile() {
  for (const f of [TOKEN_FILE, ...(TOKEN_FILE === LEGACY_TOKEN_FILE || process.env.ONENOTE_TOKEN_FILE ? [] : [LEGACY_TOKEN_FILE])]) {
    try {
      return JSON.parse(readFileSync(f).toString());
    } catch {
      // try the next location
    }
  }
  return null;
}

function loadTokens() {
  try {
    if (USE_KEYCHAIN) {
      return JSON.parse(execFileSync("security", ["find-generic-password", "-s", KC_SERVICE, "-a", KC_ACCOUNT, "-w"], { stdio: ["ignore", "pipe", "ignore"] }).toString());
    }
    if (USE_SECRET_TOOL) {
      try {
        return JSON.parse(execFileSync("secret-tool", ["lookup", "service", KC_SERVICE, "account", KC_ACCOUNT], { stdio: ["ignore", "pipe", "ignore"], timeout: 10_000 }).toString());
      } catch {
        // nothing in the keyring (or no keyring session): fall back to the file
      }
    }
  } catch {
    return null;
  }
  return readTokenFile();
}

function saveTokens(t) {
  const data = JSON.stringify({
    access_token: t.access_token,
    refresh_token: t.refresh_token,
    expires_at: Date.now() + (t.expires_in - 60) * 1000,
  });
  if (USE_KEYCHAIN) {
    execFileSync("security", ["add-generic-password", "-U", "-s", KC_SERVICE, "-a", KC_ACCOUNT, "-w", data]);
    return;
  }
  if (USE_SECRET_TOOL) {
    try {
      execFileSync("secret-tool", ["store", "--label=onenote-mcp", "service", KC_SERVICE, "account", KC_ACCOUNT], { input: data, stdio: ["pipe", "ignore", "ignore"], timeout: 10_000 });
      return;
    } catch {
      // headless machine without a keyring: use the file
    }
  }
  mkdirSync(dirname(TOKEN_FILE), { recursive: true, mode: 0o700 });
  writeFileSync(TOKEN_FILE, data, { mode: 0o600 });
  chmodSync(TOKEN_FILE, 0o600);
  if (process.platform === "win32") {
    // chmod does nothing on Windows: drop inherited permissions and keep only the current user.
    try {
      execFileSync("icacls", [TOKEN_FILE, "/inheritance:r", "/grant:r", `${process.env.USERNAME}:F`], { stdio: "ignore" });
    } catch {
      // %APPDATA% is already private to the user profile
    }
  }
}

async function tokenRequest(params) {
  const res = await fetch(`${AUTHORITY}/token`, {
    method: "POST",
    body: new URLSearchParams({ client_id: CLIENT_ID, scope: SCOPE, ...params }),
  });
  return res.json();
}

export async function getAccessToken() {
  const t = loadTokens();
  if (!t) throw new Error("Not signed in to OneNote. Run `npm run login` in the onenote-mcp folder.");
  if (Date.now() < t.expires_at) return t.access_token;
  const r = await tokenRequest({ grant_type: "refresh_token", refresh_token: t.refresh_token });
  if (!r.access_token) throw new Error(`Token refresh failed (${r.error}). Run \`npm run login\` in the onenote-mcp folder.`);
  saveTokens(r);
  return r.access_token;
}

async function login() {
  const res = await fetch(`${AUTHORITY}/devicecode`, {
    method: "POST",
    body: new URLSearchParams({ client_id: CLIENT_ID, scope: SCOPE }),
  });
  const dc = await res.json();
  if (!dc.device_code) throw new Error(dc.error_description || dc.error || "Could not start sign-in");
  console.log(dc.message);
  const deadline = Date.now() + dc.expires_in * 1000;
  while (Date.now() < deadline) {
    await new Promise((r) => setTimeout(r, dc.interval * 1000));
    const r = await tokenRequest({ grant_type: "urn:ietf:params:oauth:grant-type:device_code", device_code: dc.device_code });
    if (r.access_token) {
      saveTokens(r);
      console.log(`Signed in. Tokens saved to ${STORE_NAME}.`);
      return;
    }
    if (r.error !== "authorization_pending" && r.error !== "slow_down") throw new Error(r.error_description || r.error);
  }
  throw new Error("Sign-in code expired. Run login again.");
}

const isMain = (() => {
  try {
    return !!process.argv[1] && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url));
  } catch {
    return false;
  }
})();

if (isMain && process.argv[2] === "login") {
  login().catch((e) => {
    console.error(e.message);
    process.exit(1);
  });
}
