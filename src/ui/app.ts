import { App, applyDocumentTheme, applyHostStyleVariables } from "@modelcontextprotocol/ext-apps";
import katex from "katex";

type HunkStatus = "pending" | "approved" | "rejected" | "reverted";

interface InlineOp {
  op: "equal" | "delete" | "insert";
  text: string;
}

interface TableCellDiff {
  col_idx: number;
  old_text: string;
  new_text: string;
  changed: boolean;
  inline_ops: InlineOp[];
}

interface TableRowDiff {
  row_idx: number;
  kind: "modify" | "delete" | "insert";
  cells: TableCellDiff[];
}

interface HistoryEntry {
  round: number;
  prev_text: string;
  new_text: string;
  comment: string;
  recorded_at?: string;
}

interface Hunk {
  id: string;
  kind: string;
  section: string;
  table_title?: string;
  old_text: string;
  new_text: string;
  inline_ops?: InlineOp[];
  table_diff?: { old_row_count: number; new_row_count: number; changed_rows: TableRowDiff[] } | null;
  context_before?: string;
  context_after?: string;
  status: HunkStatus;
  comment: string;
  last_comment?: string;
  ai_reason?: string;
  prev_round_text?: string | null;
  round_inline_ops?: InlineOp[] | null;
  history?: HistoryEntry[];
  unchanged_since_reject?: boolean;
  updated_in_round?: number | null;
  manual_revert_required?: boolean;
}

interface SessionSummary {
  session_id: string;
  session_dir: string;
  title: string;
  round: number;
  status: string;
}

interface SessionPayload {
  ok: boolean;
  empty?: boolean;
  message?: string;
  session_id?: string;
  session_dir?: string;
  title?: string;
  docx_path?: string;
  status?: string;
  round?: number;
  round_summary?: string;
  counts?: { total: number; pending: number; approved: number; rejected: number; reverted: number };
  hunks?: Hunk[];
  recent_sessions?: SessionSummary[];
}

const STATUS_LABELS: Record<HunkStatus, string> = {
  pending: "待审",
  approved: "已通过",
  rejected: "不通过",
  reverted: "已放弃",
};

const KIND_LABELS: Record<string, string> = {
  modify: "段落修改",
  insert: "新增段落",
  delete: "删除段落",
  table_modify: "表格修改",
  format_or_media: "格式/媒体",
};

const FILTER_OPTIONS: Array<{ key: "all" | HunkStatus; label: string }> = [
  { key: "all", label: "全部" },
  { key: "pending", label: "待审" },
  { key: "rejected", label: "不通过" },
  { key: "approved", label: "已通过" },
  { key: "reverted", label: "已放弃" },
];

const app = new App({ name: "thesis-diff-review", version: "1.1.0" });

let currentSession: SessionPayload | null = null;
let recentSessions: SessionSummary[] = [];
let activeFilter: "all" | HunkStatus = "all";
let viewMode: "unified" | "split" = "unified";
let baselineMode: "original" | "prev" = "original";
let focusedIndex = 0;
const saveTimers = new Map<string, number>();

// DOM refs
const sessionTitleEl = document.getElementById("session-title")!;
const roundBadgeEl = document.getElementById("round-badge")!;
const statusBadgeEl = document.getElementById("session-status-badge")!;
const sessionSelectEl = document.getElementById("session-select") as HTMLSelectElement;
const roundSummaryEl = document.getElementById("round-summary")!;
const filterPillsEl = document.getElementById("filter-pills")!;
const btnViewUnified = document.getElementById("btn-view-unified")!;
const btnViewSplit = document.getElementById("btn-view-split")!;
const baselineToggleEl = document.getElementById("baseline-toggle")!;
const btnBaseOriginal = document.getElementById("btn-base-original")!;
const btnBasePrev = document.getElementById("btn-base-prev")!;
const stateBannerEl = document.getElementById("state-banner")!;
const hunkListEl = document.getElementById("hunk-list")!;
const progressTextEl = document.getElementById("progress-text")!;
const btnBatchApprove = document.getElementById("btn-batch-approve") as HTMLButtonElement;
const saveIndicatorEl = document.getElementById("save-indicator")!;
const btnPrimarySubmit = document.getElementById("btn-primary-submit") as HTMLButtonElement;
const toastEl = document.getElementById("toast")!;

let toastTimer: number | null = null;

function showToast(msg: string) {
  toastEl.textContent = msg;
  toastEl.classList.remove("hidden");
  if (toastTimer !== null) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => toastEl.classList.add("hidden"), 3200);
}

function setSaveStatus(text: string) {
  saveIndicatorEl.textContent = text;
}

function computeCounts(hunks: Hunk[]) {
  const counts = { total: hunks.length, pending: 0, approved: 0, rejected: 0, reverted: 0 };
  for (const h of hunks) {
    if (h.status in counts) {
      counts[h.status]++;
    }
  }
  return counts;
}

function getVisibleHunks(): Hunk[] {
  const hunks = currentSession?.hunks ?? [];
  if (activeFilter === "all") return hunks;
  return hunks.filter((h) => h.status === activeFilter);
}

const LEGACY_MATH_REPLACEMENTS: Array<[string, string]> = [
  ["α", "\\alpha "], ["β", "\\beta "], ["γ", "\\gamma "], ["δ", "\\delta "],
  ["ε", "\\varepsilon "], ["ζ", "\\zeta "], ["η", "\\eta "], ["θ", "\\theta "],
  ["ι", "\\iota "], ["κ", "\\kappa "], ["λ", "\\lambda "], ["μ", "\\mu "],
  ["ν", "\\nu "], ["ξ", "\\xi "], ["π", "\\pi "], ["ρ", "\\rho "],
  ["σ", "\\sigma "], ["τ", "\\tau "], ["υ", "\\upsilon "], ["φ", "\\phi "],
  ["χ", "\\chi "], ["ψ", "\\psi "], ["ω", "\\omega "],
  ["Γ", "\\Gamma "], ["Δ", "\\Delta "], ["Θ", "\\Theta "], ["Λ", "\\Lambda "],
  ["Ξ", "\\Xi "], ["Π", "\\Pi "], ["Σ", "\\Sigma "], ["Φ", "\\Phi "],
  ["Ψ", "\\Psi "], ["Ω", "\\Omega "],
  ["·", "\\cdot "], ["×", "\\times "], ["−", "-"], ["≤", "\\le "],
  ["≥", "\\ge "], ["≠", "\\ne "], ["≈", "\\approx "], ["∈", "\\in "],
  ["⊆", "\\subseteq "], ["→", "\\to "], ["∞", "\\infty "], ["∑", "\\sum "],
  ["∏", "\\prod "], ["⌈", "\\lceil "], ["⌉", "\\rceil "],
  ["⌊", "\\lfloor "], ["⌋", "\\rfloor "], ["±", "\\pm "],
];

function legacyFormulaToLatex(raw: string): string {
  let out = raw.replace(/[{}%&#$_]/g, (ch) => `\\${ch}`);
  for (const [u, l] of LEGACY_MATH_REPLACEMENTS) {
    out = out.split(u).join(l);
  }
  return out.trim();
}

function createMathElement(tex: string, displayMode: boolean): HTMLElement {
  const el = document.createElement("span");
  el.className = displayMode ? "math-display" : "math-inline";
  el.dataset.tex = tex;
  try {
    el.innerHTML = katex.renderToString(tex, {
      displayMode,
      throwOnError: false,
      strict: "ignore",
      output: "html",
    });
  } catch {
    el.textContent = tex;
  }
  return el;
}

function appendRichText(container: HTMLElement, text: string) {
  const regex = /(⟨DM:[^⟩]*⟩|⟨M:[^⟩]*⟩|⟨公式:[^⟩]*⟩|⟨公式⟩|⟨图:[^⟩]*⟩)/g;
  let lastIdx = 0;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(text)) !== null) {
    if (match.index > lastIdx) {
      container.appendChild(document.createTextNode(text.slice(lastIdx, match.index)));
    }
    const token = match[1];
    if (token.startsWith("⟨DM:") && token.endsWith("⟩")) {
      container.appendChild(createMathElement(token.slice(4, -1).trim(), true));
    } else if (token.startsWith("⟨M:") && token.endsWith("⟩")) {
      container.appendChild(createMathElement(token.slice(3, -1).trim(), false));
    } else if (token.startsWith("⟨公式:") && token.endsWith("⟩")) {
      const raw = token.slice(4, -1).trim();
      container.appendChild(createMathElement(legacyFormulaToLatex(raw), false));
    } else if (token === "⟨公式⟩") {
      const pill = document.createElement("span");
      pill.className = "media-pill";
      pill.textContent = "公式";
      container.appendChild(pill);
    } else {
      const pill = document.createElement("span");
      pill.className = "media-pill";
      pill.textContent = token;
      container.appendChild(pill);
    }
    lastIdx = match.index + token.length;
  }
  if (lastIdx < text.length) {
    container.appendChild(document.createTextNode(text.slice(lastIdx)));
  }
}

function renderInlineOps(ops: InlineOp[], mode: "unified" | "old" | "new"): DocumentFragment {
  const frag = document.createDocumentFragment();
  for (const op of ops) {
    if (mode === "old" && op.op === "insert") continue;
    if (mode === "new" && op.op === "delete") continue;
    if (op.op === "equal") {
      const span = document.createElement("span");
      appendRichText(span, op.text);
      frag.appendChild(span);
    } else if (op.op === "delete") {
      const del = document.createElement("del");
      del.className = "op-del";
      appendRichText(del, op.text);
      frag.appendChild(del);
    } else if (op.op === "insert") {
      const ins = document.createElement("ins");
      ins.className = "op-ins";
      appendRichText(ins, op.text);
      frag.appendChild(ins);
    }
  }
  return frag;
}

function renderDiffBody(h: Hunk): HTMLElement {
  const wrap = document.createElement("div");
  wrap.className = "diff-body";

  if (h.table_diff && h.table_diff.changed_rows && h.table_diff.changed_rows.length > 0 && baselineMode === "original") {
    if (h.table_title) {
      const cap = document.createElement("div");
      cap.style.fontWeight = "600";
      cap.style.marginBottom = "6px";
      cap.textContent = h.table_title;
      wrap.appendChild(cap);
    }
    const tableWrap = document.createElement("div");
    tableWrap.className = "diff-table-wrap";
    const table = document.createElement("table");
    table.className = "diff-table";
    const thead = document.createElement("thead");
    const hr = document.createElement("tr");
    for (const label of ["行号", "变更类型", "单元格对比"]) {
      const th = document.createElement("th");
      th.textContent = label;
      hr.appendChild(th);
    }
    thead.appendChild(hr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    for (const row of h.table_diff.changed_rows) {
      const tr = document.createElement("tr");
      tr.className = `row-${row.kind}`;
      const tdIdx = document.createElement("td");
      tdIdx.textContent = String(row.row_idx + 1);
      tr.appendChild(tdIdx);

      const tdKind = document.createElement("td");
      tdKind.textContent = row.kind === "modify" ? "修改" : row.kind === "insert" ? "新增" : "删除";
      tr.appendChild(tdKind);

      const tdCells = document.createElement("td");
      for (const cell of row.cells) {
        if (!cell.changed && row.kind === "modify") continue;
        const line = document.createElement("div");
        const prefix = document.createElement("strong");
        prefix.textContent = `列 ${cell.col_idx + 1}：`;
        line.appendChild(prefix);
        line.appendChild(renderInlineOps(cell.inline_ops, "unified"));
        tdCells.appendChild(line);
      }
      tr.appendChild(tdCells);
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    tableWrap.appendChild(table);
    wrap.appendChild(tableWrap);
    return wrap;
  }

  const usePrev = baselineMode === "prev" && h.round_inline_ops && h.round_inline_ops.length > 0;
  const ops = usePrev
    ? h.round_inline_ops!
    : h.inline_ops && h.inline_ops.length > 0
      ? h.inline_ops
      : [
          ...(h.old_text ? [{ op: "delete" as const, text: h.old_text }] : []),
          ...(h.new_text ? [{ op: "insert" as const, text: h.new_text }] : []),
        ];

  if (viewMode === "split") {
    const grid = document.createElement("div");
    grid.className = "diff-split";

    const oldPane = document.createElement("div");
    oldPane.className = "split-pane split-old";
    const oldLabel = document.createElement("span");
    oldLabel.className = "split-label";
    oldLabel.textContent = usePrev ? "上一轮内容" : "原文（base.docx）";
    oldPane.appendChild(oldLabel);
    oldPane.appendChild(renderInlineOps(ops, "old"));

    const newPane = document.createElement("div");
    newPane.className = "split-pane split-new";
    const newLabel = document.createElement("span");
    newLabel.className = "split-label";
    newLabel.textContent = "候选稿（candidate.docx）";
    newPane.appendChild(newLabel);
    newPane.appendChild(renderInlineOps(ops, "new"));

    grid.appendChild(oldPane);
    grid.appendChild(newPane);
    wrap.appendChild(grid);
  } else {
    const div = document.createElement("div");
    div.className = "diff-unified";
    div.appendChild(renderInlineOps(ops, "unified"));
    wrap.appendChild(div);
  }
  return wrap;
}

async function saveDecision(
  hunkId: string,
  status: HunkStatus,
  comment?: string,
  opts?: { skipRender?: boolean }
) {
  if (!currentSession?.session_dir) return;
  if (currentSession.status === "finalized") return;
  const hunk = currentSession.hunks?.find((x) => x.id === hunkId);
  if (!hunk) return;

  hunk.status = status;
  if (comment !== undefined) hunk.comment = comment;
  currentSession.counts = computeCounts(currentSession.hunks ?? []);
  if (opts?.skipRender) {
    renderHeaderAndFooter();
  } else {
    render();
  }

  setSaveStatus("保存中…");
  try {
    const res = await app.callServerTool({
      name: "app_save_decision",
      arguments: {
        session_dir: currentSession.session_dir,
        hunk_id: hunkId,
        status,
        comment: hunk.comment,
      },
    });
    if (res.isError) {
      setSaveStatus("保存失败");
      showToast("保存失败，请重试");
      return;
    }
    const payload = res.structuredContent as { counts?: SessionPayload["counts"]; status?: string } | undefined;
    if (payload?.counts) currentSession.counts = payload.counts;
    if (payload?.status) currentSession.status = payload.status;
    setSaveStatus("已保存");
    renderHeaderAndFooter();
  } catch (err) {
    setSaveStatus("保存失败");
    showToast(`保存出错: ${err instanceof Error ? err.message : String(err)}`);
  }
}

function scheduleCommentSave(hunkId: string, value: string) {
  const hunk = currentSession?.hunks?.find((x) => x.id === hunkId);
  if (hunk) hunk.comment = value;
  const existing = saveTimers.get(hunkId);
  if (existing !== undefined) window.clearTimeout(existing);
  setSaveStatus("未保存…");
  const timer = window.setTimeout(() => {
    saveTimers.delete(hunkId);
    if (hunk) {
      void saveDecision(hunkId, hunk.status, hunk.comment, { skipRender: true });
    }
  }, 350);
  saveTimers.set(hunkId, timer);
}

function flushCommentSave(hunkId: string): Promise<void> | undefined {
  const existing = saveTimers.get(hunkId);
  if (existing !== undefined) {
    window.clearTimeout(existing);
    saveTimers.delete(hunkId);
    const hunk = currentSession?.hunks?.find((x) => x.id === hunkId);
    if (hunk) {
      return saveDecision(hunkId, hunk.status, hunk.comment, { skipRender: true });
    }
  }
  return undefined;
}

async function flushAllCommentSaves() {
  const pending: Promise<void>[] = [];
  for (const hunkId of Array.from(saveTimers.keys())) {
    const p = flushCommentSave(hunkId);
    if (p) pending.push(p);
  }
  if (pending.length > 0) {
    await Promise.all(pending);
  }
}

function renderFilterPills() {
  const hunks = currentSession?.hunks ?? [];
  const counts = computeCounts(hunks);
  filterPillsEl.innerHTML = "";
  for (const opt of FILTER_OPTIONS) {
    const count = opt.key === "all" ? counts.total : counts[opt.key];
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `filter-pill${activeFilter === opt.key ? " active" : ""}`;
    btn.textContent = `${opt.label} ${count}`;
    btn.addEventListener("click", () => {
      activeFilter = opt.key;
      focusedIndex = 0;
      render();
    });
    filterPillsEl.appendChild(btn);
  }
}

function renderSessionSelect() {
  if (recentSessions.length <= 1) {
    sessionSelectEl.classList.add("hidden");
    return;
  }
  sessionSelectEl.classList.remove("hidden");
  sessionSelectEl.innerHTML = "";
  for (const s of recentSessions) {
    const opt = document.createElement("option");
    opt.value = s.session_dir;
    opt.textContent = `${s.title}（R${s.round}）`;
    if (currentSession?.session_dir === s.session_dir) opt.selected = true;
    sessionSelectEl.appendChild(opt);
  }
}

function renderHeaderAndFooter() {
  if (!currentSession || currentSession.empty) {
    sessionTitleEl.textContent = "论文 Diff 审阅";
    roundBadgeEl.classList.add("hidden");
    statusBadgeEl.classList.add("hidden");
    roundSummaryEl.classList.add("hidden");
    baselineToggleEl.classList.add("hidden");
    progressTextEl.textContent = "暂无审阅会话";
    btnBatchApprove.classList.add("hidden");
    btnPrimarySubmit.disabled = true;
    btnPrimarySubmit.textContent = "等待打开会话";
    return;
  }

  sessionTitleEl.textContent = currentSession.title || "论文 Diff 审阅";
  const round = currentSession.round ?? 0;
  roundBadgeEl.textContent = `第 ${round} 轮`;
  roundBadgeEl.classList.remove("hidden");

  if (currentSession.status) {
    statusBadgeEl.textContent =
      currentSession.status === "finalized"
        ? "已写入正式稿"
        : currentSession.status === "approved"
          ? "全部通过"
          : "审阅中";
    statusBadgeEl.className = `badge badge-status-${currentSession.status}`;
  } else {
    statusBadgeEl.classList.add("hidden");
  }

  if (currentSession.round_summary) {
    roundSummaryEl.innerHTML = "";
    appendRichText(roundSummaryEl, currentSession.round_summary);
    roundSummaryEl.classList.remove("hidden");
  } else {
    roundSummaryEl.classList.add("hidden");
  }

  if (round >= 2) {
    baselineToggleEl.classList.remove("hidden");
  } else {
    baselineToggleEl.classList.add("hidden");
    baselineMode = "original";
  }

  renderSessionSelect();
  renderFilterPills();

  const hunks = currentSession.hunks ?? [];
  const counts = computeCounts(hunks);
  const done = counts.approved + counts.rejected + counts.reverted;
  progressTextEl.textContent = `已处理 ${done}/${counts.total}（通过 ${counts.approved} · 不通过 ${counts.rejected} · 放弃 ${counts.reverted} · 待审 ${counts.pending}）`;

  if (counts.pending > 0 && currentSession.status !== "finalized") {
    btnBatchApprove.classList.remove("hidden");
  } else {
    btnBatchApprove.classList.add("hidden");
  }

  if (currentSession.status === "finalized") {
    btnPrimarySubmit.disabled = true;
    btnPrimarySubmit.textContent = "已写入正式论文";
  } else if (counts.total === 0) {
    btnPrimarySubmit.disabled = true;
    btnPrimarySubmit.textContent = "当前无差异";
  } else if (counts.pending > 0) {
    btnPrimarySubmit.disabled = true;
    btnPrimarySubmit.textContent = `还有 ${counts.pending} 条待审`;
  } else if (counts.rejected > 0 || counts.reverted > 0) {
    btnPrimarySubmit.disabled = false;
    btnPrimarySubmit.textContent = `提交反馈，让 AI 修改（不通过 ${counts.rejected} / 放弃 ${counts.reverted}）`;
  } else {
    btnPrimarySubmit.disabled = false;
    btnPrimarySubmit.textContent = "全部通过，写入正式论文并验收";
  }
}

function render() {
  renderHeaderAndFooter();
  hunkListEl.innerHTML = "";

  if (!currentSession || currentSession.empty) {
    stateBannerEl.classList.remove("hidden");
    stateBannerEl.textContent = currentSession?.message || "暂无审阅会话，请让 AI 先创建会话并打开审阅面板。";
    return;
  }

  const visible = getVisibleHunks();
  if (visible.length === 0) {
    stateBannerEl.classList.remove("hidden");
    stateBannerEl.textContent = activeFilter === "all" ? "当前没有检测到差异。" : "当前筛选条件下没有修改项。";
    return;
  }
  stateBannerEl.classList.add("hidden");

  if (focusedIndex >= visible.length) focusedIndex = visible.length - 1;
  if (focusedIndex < 0) focusedIndex = 0;

  visible.forEach((h, idx) => {
    const card = document.createElement("article");
    card.className = `hunk-card status-${h.status}${idx === focusedIndex ? " focused" : ""}`;
    card.dataset.hunkId = h.id;

    // Header
    const header = document.createElement("div");
    header.className = "hunk-header";
    const meta = document.createElement("div");
    meta.className = "hunk-meta";

    const idSpan = document.createElement("span");
    idSpan.className = "hunk-id";
    idSpan.textContent = h.id;
    meta.appendChild(idSpan);

    const kindBadge = document.createElement("span");
    kindBadge.className = "badge badge-kind";
    kindBadge.textContent = KIND_LABELS[h.kind] || h.kind;
    meta.appendChild(kindBadge);

    if ((currentSession?.round ?? 0) >= 2 && h.updated_in_round === currentSession?.round) {
      const updBadge = document.createElement("span");
      updBadge.className = "badge badge-updated";
      updBadge.textContent = "本轮更新";
      meta.appendChild(updBadge);
    }

    if (h.unchanged_since_reject) {
      const uncBadge = document.createElement("span");
      uncBadge.className = "badge badge-updated";
      uncBadge.textContent = "上轮未改动";
      meta.appendChild(uncBadge);
    }

    if (h.manual_revert_required) {
      const manBadge = document.createElement("span");
      manBadge.className = "badge badge-status-rejected";
      manBadge.textContent = "需手工回退";
      meta.appendChild(manBadge);
    }

    const secSpan = document.createElement("span");
    secSpan.className = "section-path";
    secSpan.textContent = h.section || "文档开头";
    meta.appendChild(secSpan);

    const stBadge = document.createElement("span");
    stBadge.className = `badge badge-status-${h.status}`;
    stBadge.textContent = STATUS_LABELS[h.status] || h.status;

    header.appendChild(meta);
    header.appendChild(stBadge);
    header.addEventListener("click", () => {
      focusedIndex = idx;
      document.querySelectorAll(".hunk-card").forEach((el, i) => {
        el.classList.toggle("focused", i === focusedIndex);
      });
    });
    card.appendChild(header);

    // AI Reason banner
    if (h.ai_reason) {
      const reason = document.createElement("div");
      reason.className = "reason-banner";
      const lbl = document.createElement("span");
      lbl.className = "reason-label";
      lbl.textContent = "修改说明：";
      reason.appendChild(lbl);
      appendRichText(reason, h.ai_reason);
      card.appendChild(reason);
    }

    // Collapsible context
    if (h.context_before || h.context_after) {
      const details = document.createElement("details");
      details.className = "context-drawer";
      const summary = document.createElement("summary");
      summary.textContent = "查看上下文";
      details.appendChild(summary);
      if (h.context_before) {
        const cb = document.createElement("div");
        cb.className = "context-text";
        cb.appendChild(document.createTextNode("上文："));
        appendRichText(cb, h.context_before);
        details.appendChild(cb);
      }
      if (h.context_after) {
        const ca = document.createElement("div");
        ca.className = "context-text";
        ca.appendChild(document.createTextNode("下文："));
        appendRichText(ca, h.context_after);
        details.appendChild(ca);
      }
      card.appendChild(details);
    }

    // Diff body
    card.appendChild(renderDiffBody(h));

    // Multi-round history drawer
    if (h.history && h.history.length > 0) {
      const hDetails = document.createElement("details");
      hDetails.className = "history-drawer";
      const hSum = document.createElement("summary");
      hSum.textContent = `历史修订记录（${h.history.length} 轮）`;
      hDetails.appendChild(hSum);
      for (const entry of h.history) {
        const item = document.createElement("div");
        item.className = "history-item";
        const hm = document.createElement("div");
        hm.className = "history-meta";
        hm.textContent = `第 ${entry.round} 轮修改前意见：${entry.comment || "（无批注）"}`;
        item.appendChild(hm);
        const ht = document.createElement("div");
        ht.style.whiteSpace = "pre-wrap";
        appendRichText(ht, entry.prev_text || "");
        item.appendChild(ht);
        hDetails.appendChild(item);
      }
      card.appendChild(hDetails);
    }

    // Actions & comment
    const actions = document.createElement("div");
    actions.className = "hunk-actions";

    const isFinalized = currentSession?.status === "finalized";
    const row = document.createElement("div");
    row.className = "action-row";

    const btnApprove = document.createElement("button");
    btnApprove.type = "button";
    btnApprove.className = `action-btn${h.status === "approved" ? " active-approve" : ""}`;
    btnApprove.textContent = "通过 (a)";
    btnApprove.disabled = isFinalized;
    btnApprove.addEventListener("click", () => void saveDecision(h.id, "approved", h.comment));

    const btnReject = document.createElement("button");
    btnReject.type = "button";
    btnReject.className = `action-btn${h.status === "rejected" ? " active-reject" : ""}`;
    btnReject.textContent = "不通过 (r)";
    btnReject.disabled = isFinalized;
    btnReject.addEventListener("click", () => {
      void saveDecision(h.id, "rejected", h.comment);
      const newCard = document.querySelector(`.hunk-card[data-hunk-id="${h.id}"]`);
      newCard?.querySelector("textarea")?.focus();
    });

    const btnRevert = document.createElement("button");
    btnRevert.type = "button";
    btnRevert.className = `action-btn${h.status === "reverted" ? " active-revert" : ""}`;
    btnRevert.textContent = "放弃修改 (u)";
    btnRevert.disabled = isFinalized;
    btnRevert.addEventListener("click", () => void saveDecision(h.id, "reverted", h.comment));

    row.appendChild(btnApprove);
    row.appendChild(btnReject);
    row.appendChild(btnRevert);
    actions.appendChild(row);

    const textarea = document.createElement("textarea");
    textarea.className = "comment-box";
    textarea.disabled = isFinalized;
    textarea.placeholder = h.last_comment
      ? `上轮意见：${h.last_comment}（可在此补充本轮意见）`
      : "填写审阅批注或修改要求…";
    textarea.value = h.comment || "";
    textarea.addEventListener("input", () => scheduleCommentSave(h.id, textarea.value));
    textarea.addEventListener("blur", () => void flushCommentSave(h.id));
    actions.appendChild(textarea);

    card.appendChild(actions);
    hunkListEl.appendChild(card);
  });
}

function applyPayload(payload: SessionPayload | undefined) {
  if (!payload) return;
  currentSession = payload;
  if (Array.isArray(payload.recent_sessions)) {
    recentSessions = payload.recent_sessions;
  }
  render();
}

async function loadSession(sessionDir?: string) {
  try {
    const res = await app.callServerTool({
      name: "app_get_session",
      arguments: sessionDir ? { session_dir: sessionDir } : {},
    });
    if (!res.isError && res.structuredContent) {
      applyPayload(res.structuredContent as unknown as SessionPayload);
    }
  } catch (err) {
    showToast(`加载会话失败: ${err instanceof Error ? err.message : String(err)}`);
  }
}

async function handleBatchApprove() {
  if (!currentSession?.session_dir) return;
  await flushAllCommentSaves();
  try {
    const res = await app.callServerTool({
      name: "app_batch_approve_remaining",
      arguments: { session_dir: currentSession.session_dir, only_pending: true },
    });
    if (res.isError) {
      showToast("批量通过失败");
      return;
    }
    await loadSession(currentSession.session_dir);
    showToast("已将其余待审项全部标记为通过");
  } catch (err) {
    showToast(`操作失败: ${err instanceof Error ? err.message : String(err)}`);
  }
}

async function handlePrimarySubmit() {
  if (!currentSession?.session_dir) return;
  await flushAllCommentSaves();
  const hunks = currentSession.hunks ?? [];
  const counts = computeCounts(hunks);
  const allApproved = counts.pending === 0 && counts.rejected === 0 && counts.reverted === 0 && counts.total > 0;

  const messageText = allApproved
    ? `我在论文 Diff 审阅面板（会话 ${currentSession.session_id}，第 ${currentSession.round} 轮）已全部通过全部 ${counts.approved} 条修改。请调用 finalize_review_session 备份并写入正式论文，然后运行目录/PDF同步与验收脚本。`
    : `我在论文 Diff 审阅面板（会话 ${currentSession.session_id}，第 ${currentSession.round} 轮）已完成审阅：通过 ${counts.approved} 条，不通过 ${counts.rejected} 条，放弃修改 ${counts.reverted} 条。请调用 get_review_feedback 读取我的具体意见，先回退放弃项，再修订不通过项，完成后重新打开审阅面板。`;

  const caps = app.getHostCapabilities();
  if (caps?.message) {
    try {
      await app.sendMessage({
        role: "user",
        content: [{ type: "text", text: messageText }],
      });
      showToast("已提交至对话窗口");
      return;
    } catch {
      // Fallback below
    }
  }
  try {
    await navigator.clipboard.writeText(messageText);
    showToast("当前宿主不支持直发消息，已复制反馈指令到剪贴板");
  } catch {
    showToast(messageText);
  }
}

function applyHostContext(ctx: ReturnType<App["getHostContext"]> | undefined) {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

// Event bindings
btnViewUnified.addEventListener("click", () => {
  viewMode = "unified";
  btnViewUnified.classList.add("active");
  btnViewSplit.classList.remove("active");
  render();
});

btnViewSplit.addEventListener("click", () => {
  viewMode = "split";
  btnViewSplit.classList.add("active");
  btnViewUnified.classList.remove("active");
  render();
});

btnBaseOriginal.addEventListener("click", () => {
  baselineMode = "original";
  btnBaseOriginal.classList.add("active");
  btnBasePrev.classList.remove("active");
  render();
});

btnBasePrev.addEventListener("click", () => {
  baselineMode = "prev";
  btnBasePrev.classList.add("active");
  btnBaseOriginal.classList.remove("active");
  render();
});

sessionSelectEl.addEventListener("change", () => {
  if (sessionSelectEl.value) {
    void loadSession(sessionSelectEl.value);
  }
});

btnBatchApprove.addEventListener("click", () => void handleBatchApprove());
btnPrimarySubmit.addEventListener("click", () => void handlePrimarySubmit());

document.addEventListener("keydown", (e) => {
  const target = e.target as HTMLElement | null;
  if (target && ["INPUT", "TEXTAREA", "SELECT"].includes(target.tagName)) return;
  const visible = getVisibleHunks();
  if (visible.length === 0) return;

  if (e.key === "j") {
    focusedIndex = Math.min(visible.length - 1, focusedIndex + 1);
    render();
    document.querySelector(`.hunk-card[data-hunk-id="${visible[focusedIndex].id}"]`)?.scrollIntoView({ behavior: "smooth", block: "center" });
  } else if (e.key === "k") {
    focusedIndex = Math.max(0, focusedIndex - 1);
    render();
    document.querySelector(`.hunk-card[data-hunk-id="${visible[focusedIndex].id}"]`)?.scrollIntoView({ behavior: "smooth", block: "center" });
  } else if (e.key === "a" && currentSession?.status !== "finalized") {
    const h = visible[focusedIndex];
    void saveDecision(h.id, "approved", h.comment);
  } else if (e.key === "r" && currentSession?.status !== "finalized") {
    e.preventDefault();
    const h = visible[focusedIndex];
    void saveDecision(h.id, "rejected", h.comment);
    const card = document.querySelector(`.hunk-card[data-hunk-id="${h.id}"]`);
    card?.querySelector("textarea")?.focus();
  } else if (e.key === "u" && currentSession?.status !== "finalized") {
    const h = visible[focusedIndex];
    void saveDecision(h.id, "reverted", h.comment);
  }
});

// Register MCP App handlers BEFORE connect()
app.ontoolinput = () => {
  // No-op until tool result arrives
};

app.ontoolresult = (params) => {
  const sc = params.structuredContent as unknown as SessionPayload | undefined;
  if (sc) {
    applyPayload(sc);
  }
};

app.onhostcontextchanged = (params) => {
  applyHostContext(params);
};

async function init() {
  try {
    await app.connect();
    applyHostContext(app.getHostContext());
    if (!currentSession) {
      await loadSession();
    }
  } catch (err) {
    stateBannerEl.classList.remove("hidden");
    stateBannerEl.textContent = `连接宿主失败：${err instanceof Error ? err.message : String(err)}`;
  }
}

void init();
