import { App, applyDocumentTheme, applyHostStyleVariables } from "@modelcontextprotocol/ext-apps";
import katex from "katex";

type HunkStatus = "pending" | "approved" | "rejected" | "reverted";

interface InlineOp {
  op: "equal" | "delete" | "insert";
  text: string;
}

interface TableCellDiff {
  col_idx: number;
  colspan?: number;
  rowspan?: number;
  vmerge_continue?: boolean;
  old_text: string;
  new_text: string;
  changed: boolean;
  inline_ops: InlineOp[];
}

interface TableRowDiff {
  row_idx: number;
  old_row_idx?: number | null;
  new_row_idx?: number | null;
  kind: "equal" | "modify" | "delete" | "insert";
  is_header?: boolean;
  cells: TableCellDiff[];
}

interface TableDiff {
  schema?: string;
  is_layout_grid?: boolean;
  has_vmerge?: boolean;
  old_row_count: number;
  new_row_count: number;
  rows?: TableRowDiff[];
  changed_rows: TableRowDiff[];
}

interface MediaPayload {
  ok: boolean;
  target?: string;
  side?: "base" | "candidate" | "prev";
  mime_type?: string;
  width?: number | null;
  height?: number | null;
  orig_bytes?: number;
  data_uri?: string;
  error?: string;
  message?: string;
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
  table_diff?: TableDiff | null;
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
  table_insert: "新增表格",
  table_delete: "删除表格",
  format_or_media: "格式/媒体",
};

const FILTER_OPTIONS: Array<{ key: "all" | HunkStatus; label: string }> = [
  { key: "all", label: "全部" },
  { key: "pending", label: "待审" },
  { key: "rejected", label: "不通过" },
  { key: "approved", label: "已通过" },
  { key: "reverted", label: "已放弃" },
];

const app = new App({ name: "thesis-diff-review", version: "1.2.0" });
const localPanel = location.hostname === "127.0.0.1" && /^#[a-f0-9]{48}$/.test(location.hash);
const reviewToken = location.hash.slice(1);
if (localPanel) window.addEventListener("hashchange", () => location.reload());

const callPanel: App["callServerTool"] = async (params) => {
  if (!localPanel) return app.callServerTool(params);
  const response = await fetch("/panel", {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Review-Token": reviewToken },
    body: JSON.stringify(params),
  });
  if (!response.ok) throw new Error("请在 Codex 中重新打开本轮审阅面板");
  return response.json();
};

let currentSession: SessionPayload | null = null;
let recentSessions: SessionSummary[] = [];
let activeFilter: "all" | HunkStatus = "all";
let viewMode: "unified" | "split" = "unified";
let baselineMode: "original" | "prev" = "original";
let focusedIndex = 0;
const saveTimers = new Map<string, number>();
const saving = new Set<Promise<void>>();
const failedSaves = new Set<string>();
const expandedTables = new Set<string>();
const mediaCache = new Map<string, Promise<MediaPayload>>();
let activeMediaFetches = 0;
const mediaQueue: Array<() => void> = [];
const MAX_MEDIA_CONCURRENCY = 4;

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
const lightboxEl = document.getElementById("lightbox")!;
const lightboxImgEl = document.getElementById("lightbox-img") as HTMLImageElement;
const lightboxCaptionEl = document.getElementById("lightbox-caption")!;
const lightboxCloseBtn = document.getElementById("lightbox-close") as HTMLButtonElement;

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

function enqueueMediaFetch(
  sessionDir: string,
  side: "base" | "candidate" | "prev",
  target: string,
  maxWidth: number
): Promise<MediaPayload> {
  const key = `${sessionDir}|${side}|${target}|${maxWidth}`;
  const cached = mediaCache.get(key);
  if (cached) return cached;

  const task = new Promise<MediaPayload>((resolve) => {
    const start = () => {
      activeMediaFetches++;
      callPanel({
        name: "app_get_media",
        arguments: {
          session_dir: sessionDir,
          side,
          target,
          max_width: maxWidth,
        },
      })
        .then((res) => {
          const sc = res.structuredContent as unknown as MediaPayload | undefined;
          if (!res.isError && sc?.ok && sc.data_uri) {
            resolve(sc);
          } else {
            resolve({
              ok: false,
              message: sc?.message || sc?.error || "图片加载失败",
            });
          }
        })
        .catch((err) => {
          resolve({
            ok: false,
            message: err instanceof Error ? err.message : String(err),
          });
        })
        .finally(() => {
          activeMediaFetches--;
          const next = mediaQueue.shift();
          if (next) next();
        });
    };

    if (activeMediaFetches < MAX_MEDIA_CONCURRENCY) {
      start();
    } else {
      mediaQueue.push(start);
    }
  });

  mediaCache.set(key, task);
  return task;
}

function openLightbox(target: string, side: "base" | "candidate" | "prev", fallbackUri?: string) {
  const baseName = target.split("/").pop() || target;
  const sideLabel = side === "base" ? "修改前" : side === "prev" ? "上一轮" : "候选稿";
  lightboxCaptionEl.textContent = `${sideLabel} · ${baseName}`;
  if (fallbackUri) {
    lightboxImgEl.src = fallbackUri;
  } else {
    lightboxImgEl.removeAttribute("src");
  }
  lightboxEl.classList.remove("hidden");

  const sessionDir = currentSession?.session_dir;
  if (!sessionDir) return;
  void enqueueMediaFetch(sessionDir, side, target, 2000).then((payload) => {
    if (!lightboxEl.classList.contains("hidden") && payload.ok && payload.data_uri) {
      lightboxImgEl.src = payload.data_uri;
      if (payload.width && payload.height) {
        lightboxCaptionEl.textContent = `${sideLabel} · ${baseName}（${payload.width}×${payload.height}）`;
      }
    }
  });
}

function closeLightbox() {
  lightboxEl.classList.add("hidden");
  lightboxImgEl.removeAttribute("src");
}

function parseImgToken(token: string): { target: string; hash: string } | null {
  if (!token.startsWith("⟨IMG:") || !token.endsWith("⟩")) return null;
  const inner = token.slice(5, -1).trim();
  const hashIdx = inner.lastIndexOf("#");
  if (hashIdx > 0) {
    return { target: inner.slice(0, hashIdx), hash: inner.slice(hashIdx + 1) };
  }
  return { target: inner, hash: "" };
}

function extractSingleImgToken(text: string): { target: string; hash: string } | null {
  const trimmed = text.trim();
  const m = trimmed.match(/^(⟨IMG:[^⟩]+⟩)$/);
  if (!m) return null;
  return parseImgToken(m[1]);
}

function createMediaElement(
  target: string,
  hash: string,
  side: "base" | "candidate" | "prev",
  role: "equal" | "delete" | "insert" = "equal"
): HTMLElement {
  const card = document.createElement("figure");
  card.className = `media-card role-${role}`;

  const header = document.createElement("figcaption");
  header.className = "media-header";
  const badge = document.createElement("span");
  badge.className = `media-role-badge role-${role}`;
  badge.textContent = role === "delete" ? "旧图" : role === "insert" ? "新图" : "插图";
  const nameSpan = document.createElement("span");
  nameSpan.className = "media-name";
  const baseName = target.split("/").pop() || target;
  nameSpan.textContent = hash ? `${baseName} #${hash}` : baseName;
  const dimSpan = document.createElement("span");
  dimSpan.className = "media-dims";
  dimSpan.textContent = "加载中…";

  header.appendChild(badge);
  header.appendChild(nameSpan);
  header.appendChild(dimSpan);

  const stage = document.createElement("div");
  stage.className = "media-stage";
  const placeholder = document.createElement("div");
  placeholder.className = "media-placeholder";
  placeholder.textContent = "正在加载图片…";
  stage.appendChild(placeholder);

  card.appendChild(header);
  card.appendChild(stage);

  const sessionDir = currentSession?.session_dir;
  if (!sessionDir) {
    dimSpan.textContent = "";
    placeholder.textContent = "暂无会话，无法读取图片";
    return card;
  }

  void enqueueMediaFetch(sessionDir, side, target, 960).then((payload) => {
    if (!payload.ok || !payload.data_uri) {
      dimSpan.textContent = "加载失败";
      placeholder.textContent = payload.message || "图片读取失败";
      return;
    }
    const img = document.createElement("img");
    img.className = "media-img";
    img.alt = baseName;
    img.src = payload.data_uri;
    img.title = "点击放大查看";
    img.addEventListener("click", () => openLightbox(target, side, payload.data_uri));
    stage.innerHTML = "";
    stage.appendChild(img);
    if (payload.width && payload.height) {
      dimSpan.textContent = `${payload.width}×${payload.height}`;
    } else {
      dimSpan.textContent = "";
    }
  });

  return card;
}

function appendRichText(
  container: HTMLElement,
  text: string,
  side: "base" | "candidate" | "prev" = "candidate",
  mediaRole: "equal" | "delete" | "insert" = "equal"
) {
  const regex = /(⟨DM:[^⟩]*⟩|⟨M:[^⟩]*⟩|⟨IMG:[^⟩]+⟩|⟨公式:[^⟩]*⟩|⟨公式⟩|⟨图:[^⟩]*⟩)/g;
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
    } else if (token.startsWith("⟨IMG:") && token.endsWith("⟩")) {
      const parsed = parseImgToken(token);
      if (parsed) {
        container.appendChild(createMediaElement(parsed.target, parsed.hash, side, mediaRole));
      } else {
        const pill = document.createElement("span");
        pill.className = "media-pill";
        pill.textContent = token;
        container.appendChild(pill);
      }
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

function renderInlineOps(
  ops: InlineOp[],
  mode: "unified" | "old" | "new",
  delSide: "base" | "prev" = "base"
): DocumentFragment {
  const frag = document.createDocumentFragment();
  for (let i = 0; i < ops.length; i++) {
    const op = ops[i];
    if (mode === "old" && op.op === "insert") continue;
    if (mode === "new" && op.op === "delete") continue;

    // Pair adjacent image delete + insert side-by-side in unified view
    if (mode === "unified" && op.op === "delete") {
      const oldImg = extractSingleImgToken(op.text);
      if (oldImg) {
        let j = i + 1;
        while (j < ops.length && ops[j].op === "equal" && !ops[j].text.trim()) {
          j++;
        }
        const nextOp = j < ops.length ? ops[j] : null;
        const newImg = nextOp && nextOp.op === "insert" ? extractSingleImgToken(nextOp.text) : null;
        if (newImg) {
          const pair = document.createElement("div");
          pair.className = "media-diff-pair";
          pair.appendChild(createMediaElement(oldImg.target, oldImg.hash, delSide, "delete"));
          pair.appendChild(createMediaElement(newImg.target, newImg.hash, "candidate", "insert"));
          frag.appendChild(pair);
          i = j;
          continue;
        }
      }
    }

    if (op.op === "equal") {
      const span = document.createElement("span");
      appendRichText(span, op.text, mode === "old" ? delSide : "candidate", "equal");
      frag.appendChild(span);
    } else if (op.op === "delete") {
      const singleImg = extractSingleImgToken(op.text);
      if (singleImg) {
        frag.appendChild(createMediaElement(singleImg.target, singleImg.hash, delSide, "delete"));
      } else {
        const del = document.createElement("del");
        del.className = "op-del";
        appendRichText(del, op.text, delSide, "delete");
        frag.appendChild(del);
      }
    } else if (op.op === "insert") {
      const singleImg = extractSingleImgToken(op.text);
      if (singleImg) {
        frag.appendChild(createMediaElement(singleImg.target, singleImg.hash, "candidate", "insert"));
      } else {
        const ins = document.createElement("ins");
        ins.className = "op-ins";
        appendRichText(ins, op.text, "candidate", "insert");
        frag.appendChild(ins);
      }
    }
  }
  return frag;
}

function computeVisibleRowIndices(rows: TableRowDiff[], hasVmerge: boolean, hunkId: string): Set<number> {
  const all = new Set(rows.map((_, i) => i));
  if (hasVmerge || rows.length <= 10 || expandedTables.has(hunkId)) {
    return all;
  }
  const keep = new Set<number>();
  rows.forEach((row, i) => {
    if (row.is_header || i === 0) keep.add(i);
    if (row.kind !== "equal") {
      keep.add(i);
      if (i - 1 >= 0) keep.add(i - 1);
      if (i + 1 < rows.length) keep.add(i + 1);
    }
  });
  return keep;
}

function buildHtmlTable(
  td: TableDiff,
  hunkId: string,
  sideMode: "unified" | "old" | "new"
): HTMLElement {
  const tableWrap = document.createElement("div");
  tableWrap.className = "diff-table-wrap";
  const table = document.createElement("table");
  table.className = td.is_layout_grid ? "layout-grid-table" : "academic-table";

  const rows = td.rows ?? td.changed_rows ?? [];
  const filteredRows = rows.filter((row) => {
    if (sideMode === "old" && row.kind === "insert") return false;
    if (sideMode === "new" && row.kind === "delete") return false;
    return true;
  });
  const keepSet = computeVisibleRowIndices(filteredRows, Boolean(td.has_vmerge), hunkId);
  const maxColSpan = Math.max(
    1,
    ...filteredRows.map((r) => r.cells.reduce((acc, c) => acc + (c.vmerge_continue ? 0 : c.colspan ?? 1), 0))
  );

  const theadRows: TableRowDiff[] = [];
  const bodyEntries: Array<{ row: TableRowDiff; idx: number }> = [];
  filteredRows.forEach((row, idx) => {
    if (!td.is_layout_grid && row.is_header && idx === 0) {
      theadRows.push(row);
    } else {
      bodyEntries.push({ row, idx });
    }
  });

  function renderCellContent(el: HTMLTableCellElement, cell: TableCellDiff, rowKind: TableRowDiff["kind"]) {
    if (cell.colspan && cell.colspan > 1) el.colSpan = cell.colspan;
    if (cell.rowspan && cell.rowspan > 1) el.rowSpan = cell.rowspan;

    if (rowKind === "equal") {
      appendRichText(el, sideMode === "old" ? cell.old_text : cell.new_text, sideMode === "old" ? "base" : "candidate", "equal");
      return;
    }
    if (rowKind === "insert") {
      if (sideMode === "old") return;
      appendRichText(el, cell.new_text, "candidate", "insert");
      return;
    }
    if (rowKind === "delete") {
      if (sideMode === "new") return;
      if (sideMode === "unified") {
        const del = document.createElement("del");
        del.className = "op-del";
        appendRichText(del, cell.old_text, "base", "delete");
        el.appendChild(del);
      } else {
        appendRichText(el, cell.old_text, "base", "delete");
      }
      return;
    }
    if (cell.changed) {
      el.classList.add("cell-changed");
      el.appendChild(renderInlineOps(cell.inline_ops, sideMode, "base"));
    } else {
      appendRichText(el, sideMode === "old" ? cell.old_text : cell.new_text, sideMode === "old" ? "base" : "candidate", "equal");
    }
  }

  if (theadRows.length > 0) {
    const thead = document.createElement("thead");
    for (const row of theadRows) {
      const tr = document.createElement("tr");
      if (row.kind !== "equal") tr.className = `row-${row.kind}`;
      for (const cell of row.cells) {
        if (cell.vmerge_continue) continue;
        const th = document.createElement("th");
        renderCellContent(th, cell, row.kind);
        tr.appendChild(th);
      }
      thead.appendChild(tr);
    }
    table.appendChild(thead);
  }

  const tbody = document.createElement("tbody");
  let hiddenCount = 0;
  const flushHidden = () => {
    if (hiddenCount <= 0) return;
    const tr = document.createElement("tr");
    tr.className = "fold-row";
    const cell = document.createElement("td");
    cell.colSpan = maxColSpan;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "fold-btn";
    btn.textContent = `⋯ 展开省略的 ${hiddenCount} 行 ⋯`;
    btn.addEventListener("click", () => {
      expandedTables.add(hunkId);
      render();
    });
    cell.appendChild(btn);
    tr.appendChild(cell);
    tbody.appendChild(tr);
    hiddenCount = 0;
  };

  for (const { row, idx } of bodyEntries) {
    if (!keepSet.has(idx)) {
      hiddenCount++;
      continue;
    }
    flushHidden();
    const tr = document.createElement("tr");
    if (row.kind !== "equal") tr.className = `row-${row.kind}`;
    for (const cell of row.cells) {
      if (cell.vmerge_continue) continue;
      const el = document.createElement(row.is_header && !td.is_layout_grid ? "th" : "td");
      renderCellContent(el, cell, row.kind);
      tr.appendChild(el);
    }
    tbody.appendChild(tr);
  }
  flushHidden();
  table.appendChild(tbody);
  tableWrap.appendChild(table);
  return tableWrap;
}

function renderTableDiff(h: Hunk, td: TableDiff): HTMLElement {
  const wrap = document.createElement("div");
  wrap.className = "diff-body";

  const rows = td.rows ?? td.changed_rows ?? [];
  const changedCount = td.changed_rows?.length ?? rows.filter((r) => r.kind !== "equal").length;
  const bar = document.createElement("div");
  bar.className = "table-meta-bar";
  const left = document.createElement("div");
  left.className = "table-meta-left";
  if (h.table_title) {
    const cap = document.createElement("span");
    cap.className = "table-caption";
    cap.textContent = h.table_title;
    left.appendChild(cap);
  }
  const stats = document.createElement("span");
  stats.className = "table-stats";
  stats.textContent = td.is_layout_grid
    ? `子图网格 · 共 ${rows.length} 行`
    : `共 ${rows.length} 行，变更 ${changedCount} 行`;
  left.appendChild(stats);
  bar.appendChild(left);

  if (!td.has_vmerge && rows.length > 10) {
    const toggleBtn = document.createElement("button");
    toggleBtn.type = "button";
    toggleBtn.className = "fold-toggle-btn";
    const isExpanded = expandedTables.has(h.id);
    toggleBtn.textContent = isExpanded ? "仅看变更行" : "展开全部行";
    toggleBtn.addEventListener("click", () => {
      if (isExpanded) expandedTables.delete(h.id);
      else expandedTables.add(h.id);
      render();
    });
    bar.appendChild(toggleBtn);
  }
  wrap.appendChild(bar);

  if (viewMode === "split" && h.kind === "table_modify") {
    const grid = document.createElement("div");
    grid.className = "table-split-grid";

    const oldBox = document.createElement("div");
    oldBox.className = "table-split-pane";
    const oldLbl = document.createElement("span");
    oldLbl.className = "split-label";
    oldLbl.textContent = "原文表格（base.docx）";
    oldBox.appendChild(oldLbl);
    oldBox.appendChild(buildHtmlTable(td, h.id, "old"));

    const newBox = document.createElement("div");
    newBox.className = "table-split-pane";
    const newLbl = document.createElement("span");
    newLbl.className = "split-label";
    newLbl.textContent = "候选稿表格（candidate.docx）";
    newBox.appendChild(newLbl);
    newBox.appendChild(buildHtmlTable(td, h.id, "new"));

    grid.appendChild(oldBox);
    grid.appendChild(newBox);
    wrap.appendChild(grid);
  } else {
    const mode = h.kind === "table_insert" ? "new" : h.kind === "table_delete" ? "old" : "unified";
    wrap.appendChild(buildHtmlTable(td, h.id, mode));
  }
  return wrap;
}

function renderDiffBody(h: Hunk): HTMLElement {
  if (h.table_diff && baselineMode === "original") {
    const td = h.table_diff;
    if (td.schema === "v2" && td.rows && td.rows.length > 0) {
      return renderTableDiff(h, td);
    }
    if (td.changed_rows && td.changed_rows.length > 0) {
      return renderTableDiff(h, { ...td, rows: td.changed_rows });
    }
  }

  const wrap = document.createElement("div");
  wrap.className = "diff-body";

  const usePrev = baselineMode === "prev" && h.round_inline_ops && h.round_inline_ops.length > 0;
  const delSide: "base" | "prev" = usePrev ? "prev" : "base";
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
    oldPane.appendChild(renderInlineOps(ops, "old", delSide));

    const newPane = document.createElement("div");
    newPane.className = "split-pane split-new";
    const newLabel = document.createElement("span");
    newLabel.className = "split-label";
    newLabel.textContent = "候选稿（candidate.docx）";
    newPane.appendChild(newLabel);
    newPane.appendChild(renderInlineOps(ops, "new", delSide));

    grid.appendChild(oldPane);
    grid.appendChild(newPane);
    wrap.appendChild(grid);
  } else {
    const div = document.createElement("div");
    div.className = "diff-unified";
    div.appendChild(renderInlineOps(ops, "unified", delSide));
    wrap.appendChild(div);
  }
  return wrap;
}

function saveDecision(...args: Parameters<typeof persistDecision>) {
  const pending = persistDecision(...args);
  saving.add(pending);
  return pending.finally(() => saving.delete(pending));
}

async function persistDecision(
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
    const res = await callPanel({
      name: "app_save_decision",
      arguments: {
        session_dir: currentSession.session_dir,
        hunk_id: hunkId,
        status,
        comment: hunk.comment,
      },
    });
    if (res.isError) throw new Error("请重新保存本条意见");
    failedSaves.delete(hunkId);
    const payload = res.structuredContent as { counts?: SessionPayload["counts"]; status?: string } | undefined;
    if (payload?.counts) currentSession.counts = payload.counts;
    if (payload?.status) currentSession.status = payload.status;
    setSaveStatus(failedSaves.size ? "有意见未保存" : saving.size > 1 ? "保存中…" : "已保存");
    renderHeaderAndFooter();
  } catch (err) {
    failedSaves.add(hunkId);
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
  for (const hunkId of Array.from(saveTimers.keys())) void flushCommentSave(hunkId);
  await Promise.all(saving);
  if (failedSaves.size) {
    showToast("请先重新保存 " + [...failedSaves].join("、") + " 的审阅意见");
    return false;
  }
  return true;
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
    btnPrimarySubmit.textContent = localPanel ? "复制返工指令给 Codex" : `提交反馈，让 AI 修改（不通过 ${counts.rejected} / 放弃 ${counts.reverted}）`;
  } else {
    btnPrimarySubmit.disabled = false;
    btnPrimarySubmit.textContent = localPanel ? "复制定稿指令给 Codex" : "全部通过，写入正式论文并验收";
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
  failedSaves.clear();
  currentSession = payload;
  if (Array.isArray(payload.recent_sessions)) {
    recentSessions = payload.recent_sessions;
  }
  render();
}

let loadSequence = 0;
async function loadSession(sessionDir?: string) {
  const seq = ++loadSequence;
  try {
    const res = await callPanel({
      name: "app_get_session",
      arguments: sessionDir ? { session_dir: sessionDir } : {},
    });
    if (seq !== loadSequence) return;
    if (res.isError || !res.structuredContent) throw new Error("请重新打开审阅面板");
    applyPayload(res.structuredContent as unknown as SessionPayload);
  } catch (err) {
    if (seq !== loadSequence) return;
    stateBannerEl.classList.remove("hidden");
    stateBannerEl.textContent = `加载会话失败。${err instanceof Error ? err.message : String(err)}`;
  }
}

async function handleBatchApprove() {
  if (!currentSession?.session_dir) return;
  if (!(await flushAllCommentSaves())) return;
  try {
    const res = await callPanel({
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
  if (!(await flushAllCommentSaves())) return;
  const hunks = currentSession.hunks ?? [];
  const counts = computeCounts(hunks);
  const allApproved = counts.pending === 0 && counts.rejected === 0 && counts.reverted === 0 && counts.total > 0;

  const session = `论文审阅会话 ${currentSession.session_id} 第 ${currentSession.round} 轮`;
  const messageText = allApproved
    ? `${session} 的 ${counts.approved} 条修改均已通过。请核对反馈，备份并写入正式稿，按项目要求验收。`
    : `${session} 已审完。请读取我的批注，先回退放弃项，再修订未通过项，完成后重新打开审阅面板。`;

  const caps = localPanel ? undefined : app.getHostCapabilities();
  if (caps?.message) {
    try {
      const result = await app.sendMessage({
        role: "user",
        content: [{ type: "text", text: messageText }],
      });
      if (!result.isError) {
        showToast("已提交至对话窗口");
        return;
      }
    } catch {
      // Fallback below
    }
  }
  try {
    await navigator.clipboard.writeText(messageText);
    showToast("指令已复制，请粘贴到当前对话并发送");
  } catch {
    window.prompt("请复制指令，粘贴到当前对话并发送", messageText);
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
lightboxCloseBtn.addEventListener("click", closeLightbox);
lightboxEl.querySelector(".lightbox-backdrop")?.addEventListener("click", closeLightbox);

document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !lightboxEl.classList.contains("hidden")) {
    closeLightbox();
    return;
  }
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
  if (sc?.session_dir && !sc.hunks) {
    void loadSession(sc.session_dir);
  } else if (sc) {
    ++loadSequence;
    applyPayload(sc);
  }
};

app.onhostcontextchanged = (params) => {
  applyHostContext(params);
};

async function init() {
  if (localPanel) return loadSession();
  try {
    await app.connect();
    applyHostContext(app.getHostContext());
    if (!currentSession && loadSequence === 0) {
      await loadSession();
    }
  } catch (err) {
    stateBannerEl.classList.remove("hidden");
    stateBannerEl.textContent = `连接宿主失败：${err instanceof Error ? err.message : String(err)}`;
  }
}

void init();
