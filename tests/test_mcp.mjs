import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pluginRoot = path.resolve(__dirname, "..");
const serverEntry = path.join(pluginRoot, "dist", "server.cjs");
const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "thesis-diff-mcp-"));
const dataDir = path.join(tmpDir, "data");
const sampleDocx = path.join(tmpDir, "sample.docx");

// Build a minimal valid DOCX using the helper in test_engine.py
execFileSync(
  "python",
  [
    "-c",
    `import sys; sys.path.insert(0, ${JSON.stringify(path.join(pluginRoot, "tests"))}); from test_engine import build_sample_docx; from pathlib import Path; build_sample_docx(Path(${JSON.stringify(sampleDocx)}))`,
  ],
  { stdio: "inherit" }
);

const proc = spawn(process.execPath, [serverEntry, `--data-dir=${dataDir}`, `--plugin-root=${pluginRoot}`], {
  stdio: ["pipe", "pipe", "pipe"],
});

let buf = "";
const pending = new Map();
proc.stdout.on("data", (chunk) => {
  buf += chunk.toString("utf-8");
  const lines = buf.split("\n");
  buf = lines.pop() || "";
  for (const line of lines) {
    if (!line.trim()) continue;
    const msg = JSON.parse(line);
    if (msg.id && pending.has(msg.id)) {
      pending.get(msg.id)(msg);
      pending.delete(msg.id);
    }
  }
});

let nextId = 1;
function rpc(method, params = {}) {
  const id = nextId++;
  return new Promise((resolve) => {
    pending.set(id, resolve);
    proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
  });
}

try {
  const initRes = await rpc("initialize", {
    protocolVersion: "2025-03-26",
    capabilities: {},
    clientInfo: { name: "mcp-test", version: "1.0.0" },
  });
  assert.ok(initRes.result?.serverInfo?.name === "thesis-diff-review");
  proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) + "\n");

  const listRes = await rpc("tools/list");
  const tools = listRes.result?.tools ?? [];
  assert.equal(tools.length, 10, `Expected 10 tools, got ${tools.length}`);

  const openTool = tools.find((t) => t.name === "open_diff_review");
  assert.ok(openTool);
  assert.equal(openTool._meta?.ui?.resourceUri, "ui://thesis-diff/app-v3.html");
  const ep = openTool._meta?.["com.google.antigravity/ui"]?.entrypoints?.[0];
  assert.equal(ep?.type, "aux_pane");
  assert.equal(ep?.hideFloatingComposer, true);

  const readRes = await rpc("resources/read", { uri: "ui://thesis-diff/app-v3.html" });
  const content = readRes.result?.contents?.[0];
  assert.equal(content?.mimeType, "text/html;profile=mcp-app");
  assert.ok(content.text.includes("renderToString"), "Expected bundled KaTeX");
  assert.ok(content.text.includes("data:font/woff2;base64,"), "Expected inlined woff2 fonts");
  assert.ok(!/<(?:script|link)[^>]+(?:src|href)=["']https?:\/\//i.test(content.text), "No external script/link tags");

  const emptyOpen = await rpc("tools/call", { name: "open_diff_review", arguments: {} });
  assert.ok(!emptyOpen.result?.isError);
  assert.equal(emptyOpen.result?.structuredContent?.empty, true);

  const prepRes = await rpc("tools/call", {
    name: "prepare_review_session",
    arguments: { docx_path: sampleDocx, title: "MCP Smoke Test" },
  });
  assert.ok(!prepRes.result?.isError);
  const sessionDir = prepRes.result?.structuredContent?.session_dir;
  assert.ok(sessionDir);

  const openRes = await rpc("tools/call", { name: "open_diff_review", arguments: { session_dir: sessionDir } });
  assert.ok(!openRes.result?.isError);
  assert.equal(openRes.result?.structuredContent?.round, 1);

  const getRes = await rpc("tools/call", { name: "app_get_session", arguments: { session_dir: sessionDir } });
  assert.ok(!getRes.result?.isError);
  assert.equal(getRes.result?.structuredContent?.ok, true);

  const badDec = await rpc("tools/call", {
    name: "app_save_decision",
    arguments: { session_dir: sessionDir, hunk_id: "H-99", status: "approved" },
  });
  assert.equal(badDec.result?.isError, true);

  const mediaRes = await rpc("tools/call", {
    name: "app_get_media",
    arguments: { session_dir: sessionDir, side: "base", target: "word/media/image1.png" },
  });
  assert.ok(!mediaRes.result?.isError);
  assert.ok(mediaRes.result?.structuredContent?.data_uri?.startsWith("data:image/png;base64,"));

  console.log("ALL MCP SMOKE TESTS PASSED");
} finally {
  proc.kill();
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
