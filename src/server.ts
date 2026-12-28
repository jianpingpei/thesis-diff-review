import { execFile } from "node:child_process";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { promisify } from "node:util";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { z } from "zod";
import { createLocalReview } from "./local-review";

const execFileAsync = promisify(execFile);

const UI_RESOURCE_URI = "ui://thesis-diff/app-v5.html";
const UI_MIME_TYPE = "text/html;profile=mcp-app";
const MAX_RECENT_SESSIONS = 20;
const MAX_PAYLOAD_BYTES = 900 * 1024; // stay safely under 1 MiB
const codex = process.argv.slice(2).includes("--codex");

function parseArgs(argv: string[]): { dataDir: string; pluginRoot: string } {
  let dataDir = codex
    ? path.join(process.env.CODEX_HOME || path.join(os.homedir(), ".codex"), "thesis-diff-review")
    : path.join(os.homedir(), ".gemini", "antigravity", "thesis-diff-review");
  let pluginRoot = path.resolve(__dirname, "..");

  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith("--data-dir=")) {
      dataDir = arg.slice("--data-dir=".length);
    } else if (arg === "--data-dir" && argv[i + 1]) {
      dataDir = argv[++i];
    } else if (arg.startsWith("--plugin-root=")) {
      pluginRoot = arg.slice("--plugin-root=".length);
    } else if (arg === "--plugin-root" && argv[i + 1]) {
      pluginRoot = argv[++i];
    }
  }
  return {
    dataDir: path.resolve(dataDir),
    pluginRoot: path.resolve(pluginRoot),
  };
}

const { dataDir, pluginRoot } = parseArgs(process.argv.slice(2));
const pythonScript = path.join(pluginRoot, "python", "docx_diff_engine.py");
const htmlPath = process.env.THESIS_DIFF_APP_HTML || path.join(pluginRoot, "dist", "app.html");
const panelActions = new Map<string, (args: Record<string, unknown>) => Promise<CallToolResult>>();
const localReview = codex ? createLocalReview(htmlPath, panelActions, inOrder) : undefined;
const latestSessionFile = path.join(dataDir, "latest_session.json");
const recentSessionsFile = path.join(dataDir, "recent_sessions.json");

// session.json uses read/modify/write. Run decisions and round changes in arrival order.
let tail: Promise<unknown> = Promise.resolve();
function inOrder<T>(action: () => Promise<T>) {
  const result = tail.then(action);
  tail = result.catch(() => {});
  return result;
}

interface SessionIndexEntry {
  session_id: string;
  session_dir: string;
  title: string;
  docx_path: string;
  status: string;
  round: number;
  updated_at: string;
  counts?: { total: number; pending: number; approved: number; rejected: number; reverted: number };
}

interface PythonResult {
  ok: boolean;
  error?: string;
  message?: string;
  [key: string]: unknown;
}

function computeCounts(hunks: Array<{ status?: string }> | undefined) {
  const counts = { total: 0, pending: 0, approved: 0, rejected: 0, reverted: 0 };
  if (!Array.isArray(hunks)) return counts;
  counts.total = hunks.length;
  for (const h of hunks) {
    const s = h.status ?? "pending";
    if (s === "pending" || s === "approved" || s === "rejected" || s === "reverted") {
      counts[s]++;
    }
  }
  return counts;
}

async function runPython(args: string[]): Promise<PythonResult> {
  const env = {
    ...process.env,
    PYTHONIOENCODING: "utf-8",
    PYTHONUTF8: "1",
  };
  try {
    const { stdout } = await execFileAsync("python", [pythonScript, ...args], {
      env,
      maxBuffer: 50 * 1024 * 1024,
      windowsHide: true,
    });
    return JSON.parse(stdout.trim()) as PythonResult;
  } catch (err: unknown) {
    const e = err as { stdout?: string; stderr?: string; message?: string; code?: number };
    if (e.stdout && e.stdout.trim().startsWith("{")) {
      try {
        return JSON.parse(e.stdout.trim()) as PythonResult;
      } catch {
        // fall through
      }
    }
    return {
      ok: false,
      error: "PYTHON_EXEC_FAILED",
      message: e.stderr?.trim() || e.message || "执行 docx_diff_engine.py 失败",
    };
  }
}

async function atomicWriteJson(filePath: string, data: unknown): Promise<void> {
  await fs.mkdir(path.dirname(filePath), { recursive: true });
  const tmp = `${filePath}.tmp`;
  await fs.writeFile(tmp, JSON.stringify(data, null, 2), "utf-8");
  await fs.rename(tmp, filePath);
}

async function readJsonSafe<T>(filePath: string, fallback: T): Promise<T> {
  try {
    const raw = await fs.readFile(filePath, "utf-8");
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

async function recordRecentSession(entry: SessionIndexEntry): Promise<void> {
  await atomicWriteJson(latestSessionFile, entry);
  const existing = await readJsonSafe<SessionIndexEntry[]>(recentSessionsFile, []);
  const filtered = existing.filter((x) => x.session_dir !== entry.session_dir);
  filtered.unshift(entry);
  await atomicWriteJson(recentSessionsFile, filtered.slice(0, MAX_RECENT_SESSIONS));
}

async function listRecentSessions(): Promise<SessionIndexEntry[]> {
  return readJsonSafe<SessionIndexEntry[]>(recentSessionsFile, []);
}

async function resolveSessionDir(explicit?: string): Promise<string | null> {
  const dir = explicit?.trim() || (await readJsonSafe<SessionIndexEntry | null>(latestSessionFile, null))?.session_dir;
  if (!dir) return null;
  return fs.realpath(dir).catch(() => path.resolve(dir));
}

function compactSessionPayload(session: Record<string, unknown>, counts: ReturnType<typeof computeCounts>, full = false) {
  const payload = {
    ok: true,
    empty: false,
    session_id: session.session_id,
    session_dir: session.session_dir,
    title: session.title,
    docx_path: session.docx_path,
    status: session.status,
    round: session.round,
    round_summary: session.round_summary,
    created_at: session.created_at,
    updated_at: session.updated_at,
    backup_path: session.backup_path ?? null,
    finalized_at: session.finalized_at ?? null,
    counts,
    reverted_archive_count: Array.isArray(session.reverted_archive) ? session.reverted_archive.length : 0,
    hunks: session.hunks ?? [],
    rounds: Array.isArray(session.rounds)
      ? session.rounds.map((r: Record<string, unknown>) => ({
          round: r.round,
          summary: r.summary,
          created_at: r.created_at,
          counts: r.counts,
        }))
      : [],
  };

  if (full) return payload;
  let serialized = JSON.stringify(payload);
  if (Buffer.byteLength(serialized, "utf-8") <= MAX_PAYLOAD_BYTES) {
    return payload;
  }
  // Trim inline history/context fields if unusually large
  const trimmedHunks = (Array.isArray(session.hunks) ? session.hunks : []).map((h: Record<string, unknown>) => ({
    ...h,
    context_before: typeof h.context_before === "string" ? h.context_before.slice(0, 120) : "",
    context_after: typeof h.context_after === "string" ? h.context_after.slice(0, 120) : "",
    history: Array.isArray(h.history) ? h.history.slice(-3) : [],
  }));
  const trimmed = { ...payload, hunks: trimmedHunks, truncated_context: true };
  serialized = JSON.stringify(trimmed);
  if (Buffer.byteLength(serialized, "utf-8") <= MAX_PAYLOAD_BYTES) {
    return trimmed;
  }
  return {
    ...trimmed,
    hunks: trimmedHunks.map((h: Record<string, unknown>) => ({
      ...h,
      editable: h.editable && typeof h.new_text === "string" && h.new_text.length <= 600
        && Array.isArray(h.inline_ops) && h.inline_ops.length <= 120,
      old_text: typeof h.old_text === "string" ? h.old_text.slice(0, 600) : "",
      new_text: typeof h.new_text === "string" ? h.new_text.slice(0, 600) : "",
      inline_ops: Array.isArray(h.inline_ops) ? h.inline_ops.slice(0, 120) : [],
    })),
    truncated_body: true,
  };
}

function textResult(obj: unknown, isError = false) {
  return {
    content: [{ type: "text" as const, text: JSON.stringify(obj, null, 2) }],
    structuredContent: typeof obj === "object" && obj !== null ? (obj as Record<string, unknown>) : undefined,
    isError,
  };
}

const server = new McpServer({
  name: "thesis-diff-review",
  version: "1.4.0",
});

// UI Resource
server.registerResource(
  "thesis-diff-app",
  UI_RESOURCE_URI,
  {
    description: "Interactive DOCX thesis diff review sidebar UI",
    mimeType: UI_MIME_TYPE,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = await fs.readFile(htmlPath, "utf-8");
    return {
      contents: [
        {
          uri: UI_RESOURCE_URI,
          mimeType: UI_MIME_TYPE,
          text: html,
          _meta: {
            "openai/ui": {
              availableDisplayModes: ["inline", "fullscreen"],
              preferredDisplayMode: "fullscreen",
            },
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  }
);

// Tool 1: prepare_review_session
server.registerTool(
  "prepare_review_session",
  {
    title: "创建论文 Diff 审阅会话",
    description: "在修改论文前创建独立审阅会话，备份 base.docx 并复制可编辑的 candidate.docx。",
    inputSchema: {
      docx_path: z.string().describe("目标正式论文 DOCX 的绝对路径"),
      title: z.string().optional().describe("审阅会话标题"),
      session_root: z.string().optional().describe("自定义会话根目录（默认位于文档同级 .review_sessions，若存在 修订稿/ 则放其下）"),
      session_id: z.string().optional().describe("可选的固定会话 ID"),
    },
  },
  async ({ docx_path, title, session_root, session_id }) => {
    const args = ["prepare", "--docx", docx_path];
    if (title) args.push(`--title=${title}`);
    if (session_root) args.push("--session-root", session_root);
    if (session_id) args.push("--session-id", session_id);
    const res = await runPython(args);
    if (!res.ok) return textResult(res, true);

    const session = res.session as Record<string, unknown>;
    await recordRecentSession({
      session_id: String(session.session_id),
      session_dir: String(session.session_dir),
      title: String(session.title),
      docx_path: String(session.docx_path),
      status: String(session.status),
      round: Number(session.round ?? 0),
      updated_at: String(session.updated_at),
      counts: { total: 0, pending: 0, approved: 0, rejected: 0, reverted: 0 },
    });

    return textResult({
      ok: true,
      session_id: session.session_id,
      session_dir: session.session_dir,
      base_path: session.base_path,
      candidate_path: session.candidate_path,
      base_sha256: session.base_sha256,
      title: session.title,
    });
  }
);

// Tool 2: open_diff_review
server.registerTool(
  "open_diff_review",
  {
    title: "打开论文 Diff 审阅面板",
    description: codex
      ? "同步候选稿差异，返回本机审阅链接 review_url。在 Codex 内置浏览器中展示给作者。查看历史时用 sync:false。"
      : "同步 candidate.docx 与 base.docx 的差异并在侧边栏打开交互式 Diff 审阅面板。全部参数可选；不传参数时打开最近一次审阅会话。",
    inputSchema: {
      session_dir: z.string().optional().describe("审阅会话目录路径，缺省时读取最近一次会话"),
      sync: z.boolean().optional().describe("是否在打开前执行一次 diff 同步（传入 round_summary 或 reasons 时默认 true）"),
      round_summary: z.string().optional().describe("本轮修改摘要"),
      reasons: z
        .array(
          z.object({
            hunk_id: z.string().optional(),
            match: z.string().optional(),
            reason: z.string(),
          })
        )
        .optional()
        .describe("为特定修改项附加的 AI 修改理由"),
      allow_approved_override: z.boolean().optional().describe("允许覆盖已通过的修改项（仅在用户明确要求时设为 true）"),
    },
    _meta: {
      ui: {
        resourceUri: UI_RESOURCE_URI,
      },
      "openai/ui": { entrypoints: [{ type: "thread" }] },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "aux_pane",
            title: "论文 Diff 审阅",
            hideFloatingComposer: true,
          },
        ],
      },
    },
  },
  async ({ session_dir, sync, round_summary, reasons, allow_approved_override }) => inOrder(async () => {
    const resolvedDir = await resolveSessionDir(session_dir);
    if (!resolvedDir) {
      return textResult({
        ok: true,
        empty: true,
        message: "当前没有可用的审阅会话。请先调用 prepare_review_session 创建会话并修改 candidate.docx。",
        recent_sessions: await listRecentSessions(),
      });
    }

    let shouldSync = sync;
    if (shouldSync === undefined) {
      if (round_summary !== undefined || (reasons && reasons.length > 0)) {
        shouldSync = true;
      } else {
        const preCheck = await runPython(["get-session", "--session-dir", resolvedDir]);
        const preSession = preCheck.ok ? (preCheck.session as Record<string, unknown> | undefined) : undefined;
        shouldSync = Boolean(preSession && Number(preSession.round ?? 0) === 0);
      }
    }
    if (shouldSync) {
      if (localReview) {
        const current = await readJsonSafe<{ status: string } | null>(path.join(resolvedDir, "session.json"), null);
        if (current?.status === "finalized") return textResult({ ok: false, error: "SESSION_FINALIZED" }, true);
      }
      let tempReasonsPath: string | null = null;
      try {
        const args = ["sync", "--session-dir", resolvedDir];
        if (round_summary !== undefined) args.push(`--round-summary=${round_summary}`);
        if (allow_approved_override) args.push("--allow-approved-override");
        if (reasons && reasons.length > 0) {
          tempReasonsPath = path.join(os.tmpdir(), `thesis_reasons_${Date.now()}_${Math.random().toString(36).slice(2, 8)}.json`);
          await fs.writeFile(tempReasonsPath, JSON.stringify(reasons, null, 2), "utf-8");
          args.push("--reasons-json", tempReasonsPath);
        }
        const syncRes = await runPython(args);
        if (!syncRes.ok) {
          return textResult(syncRes, true);
        }
      } finally {
        if (tempReasonsPath) {
          await fs.unlink(tempReasonsPath).catch(() => {});
        }
      }
    }

    const getRes = await runPython(["get-session", "--session-dir", resolvedDir]);
    if (!getRes.ok) {
      return textResult(getRes, true);
    }
    const session = getRes.session as Record<string, unknown>;
    const counts = (getRes.counts as ReturnType<typeof computeCounts>) ?? computeCounts(session.hunks as Array<{ status?: string }>);

    await recordRecentSession({
      session_id: String(session.session_id),
      session_dir: String(session.session_dir),
      title: String(session.title),
      docx_path: String(session.docx_path),
      status: String(session.status),
      round: Number(session.round ?? 0),
      updated_at: String(session.updated_at),
      counts,
    });

    if (localReview) {
      const review_url = await localReview.open(resolvedDir, Number(session.round));
      return textResult({
        ok: true, review_url, session_id: session.session_id, session_dir: resolvedDir,
        title: session.title, round: session.round, status: session.status, counts,
      });
    }
    const compact = compactSessionPayload(session, counts);
    return textResult({
      ...compact,
      recent_sessions: await listRecentSessions(),
    });
  })
);

// Tool 3: get_review_feedback
server.registerTool(
  "get_review_feedback",
  {
    title: "读取论文审阅反馈",
    description: "读取指定或最近一次审阅会话中用户的审阅结论（未通过意见、放弃项、已通过项）。",
    inputSchema: {
      session_dir: z.string().optional().describe("审阅会话目录路径，缺省时读取最近一次会话"),
    },
  },
  async ({ session_dir }) => {
    const resolvedDir = await resolveSessionDir(session_dir);
    if (!resolvedDir) {
      return textResult({ ok: false, error: "NO_ACTIVE_SESSION", message: "当前没有可用的审阅会话。" }, true);
    }
    const getRes = await runPython(["get-session", "--session-dir", resolvedDir]);
    if (!getRes.ok) return textResult(getRes, true);

    const session = getRes.session as Record<string, unknown>;
    const hunks = (Array.isArray(session.hunks) ? session.hunks : []) as Array<Record<string, unknown>>;
    const counts = computeCounts(hunks as Array<{ status?: string }>);
    const rejected = hunks
      .filter((h) => h.status === "rejected")
      .map((h) => ({
        id: h.id,
        kind: h.kind,
        section: h.section,
        comment: h.comment,
        old_text: h.old_text,
        new_text: h.new_text,
      }));
    const reverted = hunks
      .filter((h) => h.status === "reverted")
      .map((h) => ({
        id: h.id,
        kind: h.kind,
        section: h.section,
        comment: h.comment,
        old_text: h.old_text,
        new_text: h.new_text,
      }));
    const approved_ids = hunks.filter((h) => h.status === "approved").map((h) => h.id);
    const pending_ids = hunks.filter((h) => h.status === "pending").map((h) => h.id);

    return textResult({
      ok: true,
      session_id: session.session_id,
      session_dir: session.session_dir,
      candidate_path: session.candidate_path,
      round: session.round,
      status: session.status,
      counts,
      rejected,
      reverted,
      approved_ids,
      pending_ids,
    });
  }
);

// Tool 4: apply_reverted_hunks
server.registerTool(
  "apply_reverted_hunks",
  {
    title: "执行放弃项回退",
    description: "将审阅会话中标记为 reverted（放弃修改）的修改项在 candidate.docx 中安全还原为 base.docx 内容。",
    inputSchema: {
      session_dir: z.string().optional().describe("审阅会话目录路径，缺省时读取最近一次会话"),
    },
  },
  async ({ session_dir }) => inOrder(async () => {
    const resolvedDir = await resolveSessionDir(session_dir);
    if (!resolvedDir) {
      return textResult({ ok: false, error: "NO_ACTIVE_SESSION", message: "当前没有可用的审阅会话。" }, true);
    }
    const res = await runPython(["apply-reverts", "--session-dir", resolvedDir]);
    if (res.ok && Array.isArray(res.applied) && res.applied.length) localReview?.revoke(resolvedDir);
    return textResult(res, !res.ok);
  })
);

// Tool 5: finalize_review_session
server.registerTool(
  "finalize_review_session",
  {
    title: "写入正式论文并备份",
    description: "在所有修改项均已通过（且放弃项完成回退）后，校验正式论文未被外部改动，先备份再覆盖写入。",
    inputSchema: {
      session_dir: z.string().optional().describe("审阅会话目录路径，缺省时读取最近一次会话"),
      backup_dir: z.string().optional().describe("可选备份目录"),
    },
  },
  async ({ session_dir, backup_dir }) => inOrder(async () => {
    const resolvedDir = await resolveSessionDir(session_dir);
    if (!resolvedDir) {
      return textResult({ ok: false, error: "NO_ACTIVE_SESSION", message: "当前没有可用的审阅会话。" }, true);
    }
    if (localReview) {
      const session = await readJsonSafe<{ status: string; round: number } | null>(path.join(resolvedDir, "session.json"), null);
      if (!session) return textResult({ ok: false, error: "SESSION_NOT_FOUND" }, true);
      if (session.status !== "approved" || session.round < 1) {
        return textResult({ ok: false, error: "UNRESOLVED_HUNKS", message: "请先同步差异并完成本轮审阅。" }, true);
      }
    }
    const args = ["finalize", "--session-dir", resolvedDir];
    if (localReview) args.push("--require-snapshot");
    if (backup_dir) args.push("--backup-dir", backup_dir);
    const res = await runPython(args);
    if (!res.ok) return textResult(res, true);
    localReview?.revoke(resolvedDir);

    const getRes = await runPython(["get-session", "--session-dir", resolvedDir]);
    if (getRes.ok) {
      const session = getRes.session as Record<string, unknown>;
      await recordRecentSession({
        session_id: String(session.session_id),
        session_dir: String(session.session_dir),
        title: String(session.title),
        docx_path: String(session.docx_path),
        status: String(session.status),
        round: Number(session.round ?? 0),
        updated_at: String(session.updated_at),
        counts: getRes.counts as ReturnType<typeof computeCounts>,
      });
    }
    return textResult(res);
  })
);

// Reuse the same schemas and handlers in MCP Apps and the local review page.
function registerPanelTool<S extends z.ZodRawShape>(
  name: string,
  config: { title: string; description: string; inputSchema: S },
  handler: (args: z.infer<z.ZodObject<S>>, local: boolean) => Promise<CallToolResult>
) {
  const schema = z.object(config.inputSchema);
  panelActions.set(name, (input) => handler(schema.parse(input), true));
  const invoke = async (input: unknown) => {
    const run = () => handler(schema.parse(input), false);
    return name === "app_get_media" ? run() : inOrder(run);
  };
  server.registerTool(name, { ...config, inputSchema: schema, _meta: { ui: { visibility: ["app"] } } }, invoke);
}

registerPanelTool(
  "app_get_session",
  {
    title: "获取会话详情（界面内部）",
    description: "供审阅面板读取会话完整数据。",
    inputSchema: {
      session_dir: z.string().optional(),
    },
  },
  async ({ session_dir }, local) => {
    const resolvedDir = await resolveSessionDir(session_dir);
    if (!resolvedDir) {
      return textResult({ ok: true, empty: true, recent_sessions: await listRecentSessions() });
    }
    const getRes = await runPython(["get-session", "--session-dir", resolvedDir]);
    if (!getRes.ok) return textResult(getRes, true);
    const session = getRes.session as Record<string, unknown>;
    const counts = (getRes.counts as ReturnType<typeof computeCounts>) ?? computeCounts(session.hunks as Array<{ status?: string }>);
    if (local) {
      const payload = compactSessionPayload(session, counts, true);
      return { content: [], structuredContent: { ...payload, session_dir: resolvedDir } };
    }
    return textResult({
      ...compactSessionPayload(session, counts),
      recent_sessions: await listRecentSessions(),
    });
  }
);

registerPanelTool(
  "app_save_decision",
  {
    title: "保存单条审阅结论（界面内部）",
    description: "供审阅面板保存单个修改项的通过/不通过/放弃状态与批注。",
    inputSchema: {
      session_dir: z.string(),
      hunk_id: z.string(),
      status: z.enum(["pending", "approved", "rejected", "reverted"]),
      comment: z.string().optional(),
    },
  },
  async ({ session_dir, hunk_id, status, comment }) => {
    const args = ["set-decision", "--session-dir", session_dir, "--hunk-id", hunk_id, "--status", status];
    if (comment !== undefined) args.push(`--comment=${comment}`);
    const res = await runPython(args);
    if (!res.ok) return textResult(res, true);
    return textResult(res);
  }
);

registerPanelTool(
  "app_rewrite_paragraph",
  {
    title: "替换段落并通过（界面内部）",
    description: "将作者输入的单段文字写入本轮候选稿并锁定该项。",
    inputSchema: {
      session_dir: z.string(),
      hunk_id: z.string(),
      round: z.number().int().positive(),
      expected_hash: z.string().regex(/^[a-f0-9]{64}$/),
      text: z.string().min(1).max(12000),
    },
  },
  async ({ session_dir, hunk_id, round, expected_hash, text }) => {
    const res = await runPython(["rewrite", "--session-dir", session_dir, "--hunk-id", hunk_id,
      "--round", String(round), "--expected-hash", expected_hash, `--text=${text}`]);
    return textResult(res, !res.ok);
  }
);

registerPanelTool(
  "app_batch_approve_remaining",
  {
    title: "其余全部通过（界面内部）",
    description: "将当前会话中所有待审修改项一键标记为已通过。",
    inputSchema: {
      session_dir: z.string(),
      only_pending: z.boolean().optional(),
    },
  },
  async ({ session_dir, only_pending }) => {
    const args = ["batch-approve", "--session-dir", session_dir];
    if (only_pending !== false) args.push("--only-pending");
    const res = await runPython(args);
    if (!res.ok) return textResult(res, true);
    return textResult(res);
  }
);

server.registerTool(
  "app_list_sessions",
  {
    title: "列出最近会话（界面内部）",
    description: "返回最近审阅会话列表。",
    inputSchema: {},
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async () => {
    const sessions = await listRecentSessions();
    return textResult({ ok: true, sessions });
  }
);

registerPanelTool(
  "app_get_media",
  {
    title: "按需读取文档图片（界面内部）",
    description: "从 base/candidate/prev DOCX 提取并按需缩放嵌入图片为 base64 data URI。",
    inputSchema: {
      session_dir: z.string(),
      side: z.enum(["base", "candidate", "prev"]),
      target: z.string(),
      max_width: z.number().int().min(120).max(2400).optional(),
    },
  },
  async ({ session_dir, side, target, max_width }) => {
    const args = ["get-media", "--session-dir", session_dir, "--side", side, "--target", target];
    if (max_width !== undefined) {
      args.push("--max-width", String(max_width));
    }
    const res = await runPython(args);
    return {
      content: [
        {
          type: "text" as const,
          text: res.ok ? `media:${target}` : JSON.stringify(res),
        },
      ],
      structuredContent: res as Record<string, unknown>,
      isError: !res.ok,
    };
  }
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  process.stderr.write(`thesis-diff-review fatal: ${err instanceof Error ? err.stack || err.message : String(err)}\n`);
  process.exit(1);
});
