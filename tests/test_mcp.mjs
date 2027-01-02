import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pluginRoot = path.resolve(__dirname, "..");
const codex = process.argv.includes("--codex");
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

const args = codex ? [serverEntry, "--codex"] : [serverEntry, `--data-dir=${dataDir}`, `--plugin-root=${pluginRoot}`];
const proc = spawn(process.execPath, args, {
  env: { ...process.env, CODEX_HOME: tmpDir },
  stdio: ["pipe", "pipe", "pipe"],
});

let buf = "";
const pending = new Map();
proc.stdout.setEncoding("utf8").on("data", (chunk) => {
  buf += chunk;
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
  assert.equal(tools.length, 11, `Expected 11 tools, got ${tools.length}`);

  const openTool = tools.find((t) => t.name === "open_diff_review");
  assert.ok(openTool);
  const uri = openTool._meta?.ui?.resourceUri;
  assert.equal(uri, "ui://thesis-diff/app-v7.html");
  assert.equal(openTool._meta?.["openai/ui"]?.entrypoints[0].type, "thread");
  const ep = openTool._meta?.["com.google.antigravity/ui"]?.entrypoints?.[0];
  assert.equal(ep?.type, "aux_pane");
  assert.equal(ep?.hideFloatingComposer, true);

  const readRes = await rpc("resources/read", { uri });
  const content = readRes.result?.contents?.[0];
  assert.equal(content?.mimeType, "text/html;profile=mcp-app");
  assert.equal(content._meta?.["openai/ui"]?.preferredDisplayMode, "fullscreen");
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

  const call = async (name, params = {}) =>
    (await rpc("tools/call", { name, arguments: { session_dir: sessionDir, ...params } })).result.structuredContent;
  const candidate = prepRes.result.structuredContent.candidate_path;
  execFileSync("python", ["-c", `import sys
sys.path.insert(0, sys.argv[1])
from test_engine import modify_docx, make_run, W, Path, etree
def edit(body):
    first = body[2].find(W + 'r/' + W + 't')
    suffix = make_run(first.text[7:])
    link = etree.SubElement(body[2], W + 'hyperlink', {W + 'anchor': 'training'})
    link.append(make_run(first.text[1:7]))
    first.text = first.text[:1]
    props = etree.Element(W + 'rPr')
    etree.SubElement(props, W + 'b')
    suffix.insert(0, props)
    body[2].append(suffix)
    next(t for t in body.iter(W + 't') if t.text == '25%').text = '20%'
modify_docx(Path(sys.argv[2]), edit)`,
    path.join(pluginRoot, "tests"), candidate]);
  const review = await call("open_diff_review", { sync: true });
  assert.equal(review.counts.pending, 2);
  const [para, table] = (await call("app_get_session")).hunks;
  assert.equal(para.old_text, para.new_text);
  assert.deepEqual(para.rewrite_spans, [{ marker: "【超链接1】", start: 1, end: 7 }]);
  assert.equal(para.inline_ops[1].after.b, "1");
  assert.equal(para.inline_ops[1].text, para.new_text.slice(7));
  assert.equal(table.editable, false);
  const expected = para.new_text + "作者补写。";
  const edit = { hunk_id: para.id, round: review.round, expected_hash: para.cand_xml_hash,
    text: expected.slice(0, 1) + "【超链接1】" + expected.slice(7) };
  if (codex) {
    const url = new URL(review.review_url);
    assert.equal(url.hostname, "127.0.0.1");
    assert.equal(await (await fetch(url)).text(), content.text);
    const panel = (name, params = {}, token = url.hash.slice(1)) => fetch(url.origin + "/panel", {
      method: "POST",
      headers: { origin: url.origin, "content-type": "application/json", "x-review-token": token },
      body: JSON.stringify({ name, arguments: params }),
    });
    assert.equal((await panel("app_get_session", {}, "invalid")).status, 403);
    assert.equal((await panel("finalize_review_session")).status, 403);
    assert.equal((await panel("app_get_session", { session_dir: tmpDir })).status, 403);
    const data = (await (await panel("app_get_session")).json()).structuredContent;
    assert.equal(data.recent_sessions, undefined);
    await panel("app_save_decision", { hunk_id: table.id, status: "rejected", comment: "核对表格" });
    assert.equal((await call("get_review_feedback")).rejected[0].comment, "核对表格");
    const snapshot = fs.readFileSync(candidate);
    fs.appendFileSync(candidate, "unreviewed");
    assert.equal((await (await panel("app_rewrite_paragraph", edit)).json()).structuredContent.error, "CANDIDATE_CHANGED");
    fs.writeFileSync(candidate, snapshot);
    assert.ok((await (await panel("app_rewrite_paragraph", edit)).json()).structuredContent.ok);
    const [author, other] = (await (await panel("app_get_session")).json()).structuredContent.hunks;
    assert.equal(author.new_text, expected);
    assert.equal(author.status, "approved");
    assert.equal(author.inline_ops.at(-1).after.b, "1");
    assert.equal(other.comment, "核对表格");
    await panel("app_save_decision", { hunk_id: table.id, status: "approved" });
    const approved = fs.readFileSync(candidate);
    fs.appendFileSync(candidate, "unreviewed");
    assert.equal((await call("finalize_review_session")).error, "CANDIDATE_CHANGED");
    fs.writeFileSync(candidate, approved);
    const original = fs.readFileSync(sampleDocx);
    const final = await call("finalize_review_session");
    assert.deepEqual(fs.readFileSync(final.backup_path), original);
    assert.deepEqual(fs.readFileSync(sampleDocx), approved);
    assert.equal((await panel("app_get_session")).status, 403);
    assert.equal((await call("open_diff_review", { sync: true })).error, "SESSION_FINALIZED");
  } else {
    assert.equal(openRes.result.structuredContent.review_url, undefined);
    assert.ok((await call("app_rewrite_paragraph", edit)).ok);
    assert.equal((await call("open_diff_review", { sync: true })).counts.approved, 1);
    assert.equal((await call("app_get_session")).hunks[0].new_text, expected);
  }
  console.log(codex ? "ALL CODEX REVIEW TESTS PASSED" : "ALL MCP SMOKE TESTS PASSED");
} finally {
  proc.kill();
  fs.rmSync(tmpDir, { recursive: true, force: true });
}
