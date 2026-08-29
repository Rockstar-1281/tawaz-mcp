// Minimal JSON-RPC client for talking to the Tawaz MCP server over
// stdio, for use by the test suite. Not a general-purpose MCP client.
import { spawn } from "child_process";
import { join, dirname } from "path";
import { fileURLToPath } from "url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const SERVER_PATH = join(__dirname, "..", "index.js");

export function startServer(cwd) {
  const proc = spawn("node", [SERVER_PATH], {
    cwd,
    stdio: ["pipe", "pipe", "pipe"],
  });

  let buffer = "";
  const pending = [];

  proc.stdout.on("data", (chunk) => {
    buffer += chunk.toString();
    let idx;
    while ((idx = buffer.indexOf("\n")) !== -1) {
      const line = buffer.slice(0, idx).trim();
      buffer = buffer.slice(idx + 1);
      if (!line) continue;
      const msg = JSON.parse(line);
      const resolver = pending.shift();
      if (resolver) resolver(msg);
    }
  });

  let nextId = 1;

  function send(method, params) {
    const id = nextId++;
    const msg = { jsonrpc: "2.0", id, method, params };
    proc.stdin.write(JSON.stringify(msg) + "\n");
    return new Promise((resolve) => pending.push(resolve));
  }

  function notify(method, params) {
    proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", method, params }) + "\n");
  }

  async function init() {
    await send("initialize", {
      protocolVersion: "2024-11-05",
      capabilities: {},
      clientInfo: { name: "tawaz-test", version: "1.0" },
    });
    notify("notifications/initialized");
  }

  async function callTool(name, args) {
    const result = await send("tools/call", { name, arguments: args });
    return result;
  }

  async function stop() {
    proc.stdin.end();
    proc.kill();
  }

  return { init, callTool, stop, proc };
}
