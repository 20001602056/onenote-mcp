// Offline smoke test: starts the server over stdio and over HTTP and lists its tools. No Microsoft sign-in needed.
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { spawn } from "node:child_process";
import { request as httpRequest } from "node:http";
import { fileURLToPath } from "node:url";

const server = fileURLToPath(new URL("../server.js", import.meta.url));
let failed = 0;
const check = (label, ok, detail = "") => {
  if (!ok) failed++;
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${ok ? "" : `\n      ${detail}`}`);
};
const NEW = ["search_content", "index_pages", "get_notebook_toc", "recent_pages", "read_table", "update_table_cell", "export_notebook"];

// stdio
const stdio = new Client({ name: "smoke", version: "1" });
await stdio.connect(new StdioClientTransport({ command: process.execPath, args: [server], env: { ...process.env, ONENOTE_ALLOW_DELETE: "true" } }));
const names = (await stdio.listTools()).tools.map((t) => t.name);
check("stdio: lists tools", names.length > 30, names.join());
check("stdio: new tools present", NEW.every((n) => names.includes(n)) && names.includes("move_page"), names.join());
const settings = JSON.parse((await stdio.callTool({ name: "server_settings", arguments: {} })).content[0].text);
check("stdio: settings report version and platform", settings.version === "2.2.0" && settings.platform === process.platform, JSON.stringify(settings));
await stdio.close();

// read-only hides writers
const ro = new Client({ name: "smoke", version: "1" });
await ro.connect(new StdioClientTransport({ command: process.execPath, args: [server], env: { ...process.env, ONENOTE_READ_ONLY: "true" } }));
const roNames = (await ro.listTools()).tools.map((t) => t.name);
check("read-only: no writers, search stays", !["update_table_cell", "index_pages", "export_notebook", "move_page"].some((n) => roNames.includes(n)) && roNames.includes("search_content"), roNames.join());
await ro.close();

// http
const port = 39000 + Math.floor(Math.random() * 500);
const token = "t".repeat(32);
const child = spawn(process.execPath, [server], { env: { ...process.env, ONENOTE_TRANSPORT: "http", ONENOTE_HTTP_PORT: String(port), ONENOTE_HTTP_TOKEN: token }, stdio: ["ignore", "ignore", "pipe"] });
await new Promise((res, rej) => {
  child.stderr.on("data", (d) => String(d).includes("listening") && res());
  child.on("exit", () => rej(new Error("http server exited")));
  setTimeout(() => rej(new Error("http server did not start")), 15000);
});
const url = `http://127.0.0.1:${port}/mcp`;
const init = { jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-03-26", capabilities: {}, clientInfo: { name: "x", version: "1" } } };
const post = (headers) => fetch(url, { method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json, text/event-stream", ...headers }, body: JSON.stringify(init) });
check("http: no token -> 401", (await post({})).status === 401);
check("http: wrong token -> 401", (await post({ Authorization: "Bearer nope" })).status === 401);
// fetch() won't let a script set Host, so use a raw request.
const foreign = await new Promise((res, rej) => {
  const r = httpRequest(url, { method: "POST", headers: { Host: "evil.example", Authorization: `Bearer ${token}`, "Content-Type": "application/json" } }, (resp) => (resp.resume(), res(resp.statusCode)));
  r.on("error", rej);
  r.end(JSON.stringify(init));
});
check("http: foreign Host header -> 403", foreign === 403, String(foreign));
const http = new Client({ name: "smoke", version: "1" });
await http.connect(new StreamableHTTPClientTransport(new URL(url), { requestInit: { headers: { Authorization: `Bearer ${token}` } } }));
const httpNames = (await http.listTools()).tools.map((t) => t.name);
check("http: lists tools with a token", NEW.every((n) => httpNames.includes(n)), httpNames.join());
await http.close();
child.kill();
console.log(failed ? `\n${failed} check(s) failed` : "\nSmoke test passed");
process.exit(failed ? 1 : 0);
