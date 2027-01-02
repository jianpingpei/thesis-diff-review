import { App, applyDocumentTheme, applyHostStyleVariables } from "@modelcontextprotocol/ext-apps";
import katex from "katex";

type HunkStatus = "pending" | "approved" | "rejected" | "reverted";

type WordStyle = Record<string, string>;

interface InlineOp {
  op: "equal" | "delete" | "insert";
  text: string;
  before?: WordStyle;
  after?: WordStyle;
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
  rewritten?: boolean;
  round: number;
  prev_text: string;
  new_text: string;
  comment: string;
  recorded_at?: string;
}

interface Hunk {
  editable?: boolean;
  rewrite_spans?: { marker: string; start: number; end: number }[] | null;
  rewritten?: boolean;
  cand_xml_hash: string;
  old_paragraph_format?: WordStyle;
  new_paragraph_format?: WordStyle;
  prev_paragraph_format?: WordStyle;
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

const app = new App({ name: "thesis-diff-review", version: "1.4.2" });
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
let viewMode: "unified" | "split" | "clean" = "unified";
let baselineMode: "original" | "prev" = "original";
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
const summaryToggle = document.getElementById("toggle-summary")!;
const filterPillsEl = document.getElementById("filter-pills")!;
const filterMenu = document.getElementById("filter-menu") as HTMLSelectElement;
const btnViewUnified = document.getElementById("btn-view-unified")!;
const btnViewClean = document.getElementById("btn-view-clean")!;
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
  saveIndicatorEl.classList.toggle("save-error", failedSaves.size > 0);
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
  return hunks.filter((h) => h.status === activeFilter || h.id === editingId);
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

const formatNames: WordStyle = {
  b: "加粗", i: "斜体", strike: "删除线", dstrike: "双删除线", u: "下划线", vertAlign: "上下标",
  color: "字体颜色", highlight: "突出显示", sz: "字号", rStyle: "字符样式", ascii: "西文字体",
  eastAsia: "中文字体", hAnsi: "非东亚字体", "pStyle.val": "段落样式", "jc.val": "对齐",
  "spacing.before": "段前", "spacing.after": "段后", "spacing.line": "行距", "spacing.lineRule": "行距规则",
  "ind.left": "左缩进", "ind.right": "右缩进", "ind.firstLine": "首行缩进", "ind.hanging": "悬挂缩进",
};

function formatChanges(before: WordStyle = {}, after: WordStyle = {}) {
  const changes: string[] = [];
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
    const a = before[key], b = after[key];
    if (a === b) continue;
    const name = formatNames[key] ?? key;
    if (["b", "i", "strike", "dstrike"].includes(key)) {
      changes.push(b === "1" ? name : a === "1" || b === "0" ? "取消" + name : name + "恢复继承");
    } else if (key === "u" && (!b || b === "none" || b === "single")) {
      changes.push(b === "single" ? name : "取消下划线");
    } else {
      const display = (v?: string) => {
        if (!v) return "默认";
        if (key === "sz") return Number(v) / 2 + " pt";
        if (key === "vertAlign") return v === "superscript" ? "上标" : v === "subscript" ? "下标" : "基线";
        if (key === "jc.val") return ({ center: "居中", both: "两端对齐", left: "左对齐", right: "右对齐" } as WordStyle)[v] ?? v;
        return v;
      };
      changes.push(name + " " + display(a) + " → " + display(b));
    }
  }
  return changes.join("、");
}

function styleText(el: HTMLElement, style?: WordStyle) {
  if (!style) return;
  if (style.b) el.style.fontWeight = style.b === "1" ? "bold" : "normal";
  if (style.i === "1") el.style.fontStyle = "italic";
  const lines = [];
  if (style.u && style.u !== "none") lines.push("underline");
  if (style.strike === "1" || style.dstrike === "1") lines.push("line-through");
  if (lines.length) el.style.textDecorationLine = lines.join(" ");
  if (style.u === "double" || style.dstrike === "1") el.style.textDecorationStyle = "double";
  if (style.vertAlign === "superscript" || style.vertAlign === "subscript") {
    el.style.verticalAlign = style.vertAlign === "superscript" ? "super" : "sub";
    el.style.fontSize = ".8em";
  }
  if (/^[a-f0-9]{6}$/i.test(style.color)) {
    el.style.color = `color-mix(in srgb, #${style.color} 45%, currentColor)`;
  }
  if (style.highlight && /^[a-z]+$/i.test(style.highlight) && style.highlight !== "none") {
    el.style.backgroundColor = `color-mix(in srgb, ${style.highlight} 35%, var(--surface))`;
  }
}

function formatNote(ops: InlineOp[], paragraph = "") {
  const changes = new Set([paragraph]);
  for (const [i, op] of ops.entries()) {
    if (op.op === "equal") changes.add(formatChanges(op.before, op.after));
    if (op.op === "insert" && ops[i - 1]?.op === "delete") {
      changes.add(formatChanges(ops[i - 1].before, op.after));
    }
  }
  changes.delete("");
  return changes.size ? label("format-note", "格式 · " + [...changes].join("，")) : null;
}


function renderInlineOps(
  ops: InlineOp[],
  mode: "unified" | "old" | "new" | "clean",
  delSide: "base" | "prev" = "base"
): DocumentFragment {
  const frag = document.createDocumentFragment();
  for (let i = 0; i < ops.length; i++) {
    const op = ops[i];
    if (mode === "old" && op.op === "insert") continue;
    if ((mode === "new" || mode === "clean") && op.op === "delete") continue;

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

    if (op.op === "equal" || mode === "clean") {
      const span = document.createElement("span");
      styleText(span, mode === "old" ? op.before : op.after);
      const changes = mode === "clean" ? "" : formatChanges(op.before, op.after);
      if (changes) {
        span.className = "format-change";
        span.title = changes;
      }
      appendRichText(span, op.text, mode === "old" ? delSide : "candidate", "equal");
      frag.appendChild(span);
    } else if (op.op === "delete") {
      const singleImg = extractSingleImgToken(op.text);
      if (singleImg) {
        frag.appendChild(createMediaElement(singleImg.target, singleImg.hash, delSide, "delete"));
      } else {
        const del = document.createElement("del");
        del.className = "op-del";
        const content = document.createElement("span");
        styleText(content, op.before);
        appendRichText(content, op.text, delSide, "delete");
        del.append(content);
        frag.appendChild(del);
      }
    } else if (op.op === "insert") {
      const singleImg = extractSingleImgToken(op.text);
      if (singleImg) {
        frag.appendChild(createMediaElement(singleImg.target, singleImg.hash, "candidate", "insert"));
      } else {
        const ins = document.createElement("ins");
        ins.className = "op-ins";
        const content = document.createElement("span");
        styleText(content, op.after);
        appendRichText(content, op.text, "candidate", "insert");
        ins.append(content);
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

    if (viewMode === "clean" || rowKind === "equal" || !cell.changed) {
      el.append(renderInlineOps(cell.inline_ops, viewMode === "clean" ? "clean" : sideMode));
      return;
    }
    if (rowKind === "insert" || rowKind === "delete") {
      el.append(renderInlineOps(cell.inline_ops, sideMode));
      return;
    }
    el.classList.add("cell-changed");
    el.appendChild(renderInlineOps(cell.inline_ops, sideMode, "base"));
    const note = formatNote(cell.inline_ops);
    if (note) el.append(note);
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
      const hunk = currentSession?.hunks?.find(h => h.id === hunkId);
      if (hunk) updateDiff(hunk);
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
  if (viewMode !== "clean") left.appendChild(stats);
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
      updateDiff(h);
    });
    bar.appendChild(toggleBtn);
  }
  wrap.appendChild(bar);

  if (viewMode === "split" && (h.kind === "table_modify" || h.kind === "format_or_media")) {
    const grid = document.createElement("div");
    grid.className = "table-split-grid";

    const oldBox = document.createElement("div");
    oldBox.className = "table-split-pane split-old";
    const oldLbl = document.createElement("span");
    oldLbl.className = "split-label";
    oldLbl.textContent = "原稿";
    oldBox.appendChild(oldLbl);
    oldBox.appendChild(buildHtmlTable(td, h.id, "old"));

    const newBox = document.createElement("div");
    newBox.className = "table-split-pane split-new";
    const newLbl = document.createElement("span");
    newLbl.className = "split-label";
    newLbl.textContent = "候选稿";
    newBox.appendChild(newLbl);
    newBox.appendChild(buildHtmlTable(td, h.id, "new"));

    grid.appendChild(oldBox);
    grid.appendChild(newBox);
    wrap.appendChild(grid);
  } else {
    const mode = viewMode === "clean" || h.kind === "table_insert" ? "new" : h.kind === "table_delete" ? "old" : "unified";
    wrap.appendChild(buildHtmlTable(td, h.id, mode));
  }
  return wrap;
}

function renderDiffBody(h: Hunk): HTMLElement {
  const wrap = document.createElement("div");
  wrap.className = "diff-body";
  if (viewMode === "clean" && (h.kind === "delete" || h.kind === "table_delete")) {
    wrap.append(label("removed", h.kind === "delete" ? "候选稿中已删除此段" : "候选稿中已删除此表"));
    return wrap;
  }
  if (h.table_diff && (baselineMode === "original" || !h.round_inline_ops?.length || viewMode === "clean")) {
    const td = h.table_diff;
    if (td.schema === "v2" && td.rows && td.rows.length > 0) {
      return renderTableDiff(h, td);
    }
    if (td.changed_rows && td.changed_rows.length > 0) {
      return renderTableDiff(h, { ...td, rows: td.changed_rows });
    }
  }

  if (viewMode === "clean") {
    const text = document.createElement("div");
    text.className = "diff-unified";
    if (h.inline_ops?.length) text.append(renderInlineOps(h.inline_ops, "clean"));
    else appendRichText(text, h.new_text);
    wrap.append(text);
    return wrap;
  }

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

  const note = formatNote(ops, formatChanges(usePrev ? h.prev_paragraph_format : h.old_paragraph_format, h.new_paragraph_format));
  if (note) wrap.append(note);
  else if (h.kind === "format_or_media" && !usePrev) wrap.append(label("format-note", "Word 文档结构或其他格式发生变化"));
  if (viewMode === "split") {
    const grid = document.createElement("div");
    grid.className = "diff-split";

    const oldPane = document.createElement("div");
    oldPane.className = "split-pane split-old";
    const oldLabel = document.createElement("span");
    oldLabel.className = "split-label";
    oldLabel.textContent = usePrev ? "上一轮内容" : "原稿";
    oldPane.appendChild(oldLabel);
    oldPane.appendChild(renderInlineOps(ops, "old", delSide));

    const newPane = document.createElement("div");
    newPane.className = "split-pane split-new";
    const newLabel = document.createElement("span");
    newLabel.className = "split-label";
    newLabel.textContent = "候选稿";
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
  comment?: string
) {
  if (!currentSession?.session_dir) return;
  if (currentSession.status === "finalized") return;
  const hunk = currentSession.hunks?.find((x) => x.id === hunkId);
  if (!hunk) return;

  hunk.status = status;
  if (comment !== undefined) hunk.comment = comment;
  currentSession.counts = computeCounts(currentSession.hunks ?? []);
  const session = currentSession;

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
    if (session !== currentSession) return;
    if (res.isError) throw new Error("请重新保存本条意见");
    failedSaves.delete(hunkId);
    const payload = res.structuredContent as { counts?: SessionPayload["counts"]; status?: string } | undefined;
    if (payload?.counts) currentSession.counts = payload.counts;
    if (payload?.status) currentSession.status = payload.status;
    setSaveStatus(failedSaves.size ? "有意见未保存" : saving.size > 1 || saveTimers.size ? "保存中…" : "已保存");
    renderHeaderAndFooter();
  } catch (err) {
    if (session !== currentSession) return;
    failedSaves.add(hunkId);
    setSaveStatus("保存失败");
    showToast(`保存出错: ${err instanceof Error ? err.message : String(err)}`);
  }
}

function scheduleCommentSave(hunkId: string, value: string) {
  const hunk = currentSession?.hunks?.find((x) => x.id === hunkId);
  if (hunk) {
    const hasComment = Boolean(hunk.comment);
    hunk.comment = value;
    if (hasComment !== Boolean(value) || search.value) renderOutline();
  }
  const existing = saveTimers.get(hunkId);
  if (existing !== undefined) window.clearTimeout(existing);
  setSaveStatus("未保存…");
  const timer = window.setTimeout(() => {
    saveTimers.delete(hunkId);
    if (hunk) {
      void saveDecision(hunkId, hunk.status, hunk.comment);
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
      return saveDecision(hunkId, hunk.status, hunk.comment);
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

const scroller = document.getElementById("main-content")!;
const progress = document.getElementById("progress") as HTMLProgressElement;
const btnNext = document.getElementById("btn-next-pending") as HTMLButtonElement;
const navModal = document.getElementById("nav-modal") as HTMLDialogElement;
const batchModal = document.getElementById("batch-modal") as HTMLDialogElement;
const promptModal = document.getElementById("prompt-modal") as HTMLDialogElement;
const shortcuts = document.getElementById("shortcuts") as HTMLDialogElement;
const outline = document.getElementById("outline")!;
const outlineList = document.getElementById("outline-list")!;
const search = document.getElementById("search") as HTMLInputElement;
const wide = window.matchMedia("(min-width: 1040px)");
const showOutlineBtn = document.getElementById("show-outline")!;
const workspace = document.querySelector(".workspace")!;
const cards = new Map<string, HTMLElement>();
let focusedId = "";
// Keep a newly rejected item in its filter while the author is writing the comment.
let editingId = "";

function icon(name: string) {
  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  const use = document.createElementNS(svg.namespaceURI, "use");
  use.setAttribute("href", "#i-" + name);
  svg.setAttribute("class", "icon");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("aria-hidden", "true");
  svg.append(use);
  return svg;
}

function label(className: string, text: string) {
  const span = document.createElement("span");
  span.className = className;
  span.textContent = text;
  return span;
}

function focusHunk(id: string, jump = false) {
  cards.get(focusedId)?.classList.remove("focused");
  focusedId = id;
  const card = cards.get(id);
  card?.classList.add("focused");
  if (jump && card) {
    card.scrollIntoView({ block: "start" });
    scroller.focus({ preventScroll: true });
  }
  outlineList.querySelector("[aria-current]")?.removeAttribute("aria-current");
  const link = document.getElementById("nav-" + id);
  link?.setAttribute("aria-current", "true");
  if (jump) link?.scrollIntoView({ block: "nearest" });
}

function jumpTo(id: string) {
  if (navModal.open) navModal.close();
  if (editingId && editingId !== id) {
    editingId = "";
    refreshFilter();
  }
  focusHunk(id, true);
}

function nextPending() {
  const hunks = currentSession?.hunks ?? [];
  const start = hunks.findIndex(h => h.id === focusedId);
  const next = hunks.slice(start + 1).find(h => h.status === "pending") ?? hunks.find(h => h.status === "pending");
  if (!next) return;
  if (activeFilter !== "all" && activeFilter !== "pending") selectFilter("pending");
  jumpTo(next.id);
}

function renderOutline() {
  const q = search.value.trim().toLowerCase();
  const fragment = document.createDocumentFragment();
  let previousSection = "";
  let previousChapter = "";
  let count = 0;
  for (const h of getVisibleHunks()) {
    if (q && ![h.id, h.section, h.table_title, h.old_text, h.new_text, h.comment].join(" ").toLowerCase().includes(q)) continue;
    const section = h.section || "文档开头";
    if (section !== previousSection) {
      const parts = section.split(" > ");
      const chapter = parts.length > 1 ? parts[0] : "";
      if (chapter && chapter !== previousChapter) fragment.append(label("outline-chapter", chapter));
      previousChapter = chapter;
      const heading = label("outline-section", parts.at(-1)!);
      heading.title = section;
      fragment.append(heading);
      previousSection = section;
    }
    count++;
    const entry = document.createElement("button");
    entry.id = "nav-" + h.id;
    entry.className = "outline-item status-" + h.status;
    if (focusedId === h.id) entry.setAttribute("aria-current", "true");
    const snippet = (h.table_title || h.new_text || h.old_text || "").replace(/⟨IMG:[^⟩]+⟩/g, "插图")
      .replace(/⟨D?M:[^⟩]+⟩/g, "公式").trim() || KIND_LABELS[h.kind];
    entry.title = [h.id, STATUS_LABELS[h.status], snippet.slice(0, 90)].join("  ");
    const symbol = { pending: "pending", approved: "check", rejected: "x", reverted: "undo" }[h.status];
    entry.setAttribute("aria-label", entry.title);
    entry.append(icon(symbol), label("outline-id", h.id), label("snippet", snippet));
    if (h.comment) entry.append(icon("comment"));
    entry.addEventListener("click", () => jumpTo(h.id));
    fragment.append(entry);
  }
  document.getElementById("outline-count")!.textContent = String(count);
  if (!count) fragment.append(label("outline-empty", q ? "未找到匹配的修改" : "暂无修改"));
  outlineList.replaceChildren(fragment);
}

function selectFilter(key: typeof activeFilter) {
  activeFilter = key;
  editingId = "";
  search.value = "";
  refreshFilter();
  focusHunk(getVisibleHunks()[0]?.id ?? "");
  scroller.scrollTop = outlineList.scrollTop = 0;
}

function refreshFilter() {
  const visible = getVisibleHunks();
  const ids = new Set(visible.map(h => h.id));
  let previous = "";
  for (const [id, card] of cards) {
    card.hidden = !ids.has(id);
    if (card.hidden) continue;
    const heading = card.querySelector<HTMLElement>(".section-name")!;
    heading.hidden = previous === heading.title;
    previous = heading.title;
  }
  const empty = !currentSession || currentSession.empty;
  stateBannerEl.classList.toggle("hidden", !!visible.length);
  if (empty) {
    stateBannerEl.textContent = currentSession?.message || "暂无审阅会话，请先创建候选稿。";
  } else if (!visible.length) {
    stateBannerEl.textContent = activeFilter === "all" ? "本轮没有检测到差异。" : "当前筛选下没有修改项。";
  }
  renderOutline();
  renderHeaderAndFooter();
}

function renderFilterPills(counts: ReturnType<typeof computeCounts>) {
  for (const [i, opt] of FILTER_OPTIONS.entries()) {
    let btn = filterPillsEl.children[i] as HTMLButtonElement | undefined;
    if (!btn) {
      btn = document.createElement("button");
      btn.className = "filter-pill";
      btn.append(opt.label, label("count", ""));
      btn.addEventListener("click", () => selectFilter(opt.key));
      filterPillsEl.append(btn);
      filterMenu.add(new Option(opt.label, opt.key));
    }
    const count = opt.key === "all" ? counts.total : counts[opt.key];
    btn.setAttribute("aria-pressed", String(activeFilter === opt.key));
    btn.lastElementChild!.textContent = String(count);
    filterMenu.options[i].text = opt.label + " " + count;
  }
  filterMenu.value = activeFilter;
}

function renderHeaderAndFooter() {
  const counts = computeCounts(currentSession?.hunks ?? []);
  renderFilterPills(counts);
  const done = counts.total - counts.pending;
  const finalized = currentSession?.status === "finalized";
  const pending = counts.pending > 0 && !finalized;
  progress.max = counts.total || 1;
  progress.value = done;
  progressTextEl.textContent = "已审 " + done + " / " + counts.total;
  btnBatchApprove.classList.toggle("hidden", !pending);
  btnNext.classList.toggle("hidden", !pending);
  btnPrimarySubmit.classList.toggle("hidden", pending || finalized || !counts.total);
  btnPrimarySubmit.disabled = pending || finalized || !counts.total;
  const rework = counts.rejected || counts.reverted;
  btnPrimarySubmit.textContent = rework ? "编辑返工提示词" : "编辑定稿提示词";
  const status = currentSession?.status;
  statusBadgeEl.className = status ? "session-status status-" + status : "hidden";
  statusBadgeEl.textContent = finalized ? "已定稿" : status === "approved" ? "全部通过" : "审阅中";
}

function updateCard(h: Hunk) {
  const card = cards.get(h.id)!;
  card.dataset.status = h.status;
  const badge = card.querySelector(".decision")!;
  badge.textContent = STATUS_LABELS[h.status];
  for (const btn of card.querySelectorAll<HTMLButtonElement>(".action-btn")) {
    btn.setAttribute("aria-pressed", String(btn.dataset.status === h.status));
  }
}

function toggleComment(h: Hunk, open: boolean) {
  const card = cards.get(h.id)!;
  const textarea = card.querySelector("textarea")!;
  textarea.hidden = !open;
  card.querySelector(".comment-toggle")!.setAttribute("aria-expanded", String(open));
  if (open) {
    textarea.focus({ preventScroll: true });
    textarea.scrollIntoView({ block: "nearest" });
  } else if (editingId === h.id) {
    const before = getVisibleHunks();
    editingId = "";
    refreshFilter();
    focusAfterRemoval(before, h);
  }
}

function focusAfterRemoval(before: Hunk[], h: Hunk) {
  const next = before.slice(before.indexOf(h) + 1).find(item => !cards.get(item.id)?.hidden)
    ?? getVisibleHunks().at(-1);
  focusHunk(next?.id ?? "", !!next);
}

const rewriteModal = document.getElementById("rewrite-modal") as HTMLDialogElement;
const rewriteForm = rewriteModal.querySelector("form")!;
const rewriteText = document.getElementById("rewrite-text") as HTMLTextAreaElement;
const rewriteError = document.getElementById("rewrite-error")!;
const rewriteSubmit = rewriteForm.querySelector<HTMLButtonElement>('[type="submit"]')!;
const rewriteCancel = document.getElementById("rewrite-cancel") as HTMLButtonElement;
const rewriteReset = document.getElementById("rewrite-reset") as HTMLButtonElement;

function editParagraph(h: Hunk) {
  const session = currentSession;
  if (!session?.session_dir || session.status === "finalized" || !h.editable) return;
  const original = document.getElementById("rewrite-original")!;
  original.replaceChildren();
  if (h.old_text) {
    original.append(label("split-label", "原稿"));
    appendRichText(original, h.old_text, "base");
  }
  const spans = h.rewrite_spans ?? [];
  const legend = document.getElementById("rewrite-objects")!;
  legend.replaceChildren();
  // Python offsets count Unicode code points, not UTF-16 code units.
  const chars = Array.from(h.new_text);
  let initial = "";
  let offset = 0;
  for (const { marker, start, end } of spans) {
    initial += chars.slice(offset, start).join("") + marker;
    offset = end;
    const entry = document.createElement("span");
    entry.append(label("object-marker", marker));
    const visible = chars.slice(start, end).join("");
    if (marker.startsWith("【公式")) appendRichText(entry, visible);
    else entry.append(visible || "无显示文字");
    legend.append(entry);
  }
  initial += chars.slice(offset).join("");
  document.getElementById("rewrite-title")!.textContent = "重写段落 · " + h.id;
  document.getElementById("rewrite-hint")!.textContent =
    (spans.length ? "请按顺序保留全部标记，只修改周围的文字。" : "") + "替换后此段自动通过，定稿时才写入原文件。";
  function validate() {
    const value = rewriteText.value;
    const tokens = value.match(/【(?:公式|交叉引用|超链接)\d+】/g) ?? [];
    rewriteError.textContent = "";
    if (/[\r\n\t]/.test(value)) {
      rewriteError.textContent = "请只输入一个段落，去掉换行和制表符。";
    } else if (tokens.length !== spans.length || spans.some((span, i) => tokens[i] !== span.marker)) {
      rewriteError.textContent = "请按原顺序保留所有公式、交叉引用和超链接标记。";
    }
    rewriteSubmit.disabled = !!rewriteError.textContent || !value.trim() || value === initial;
  }
  rewriteText.oninput = validate;
  rewriteReset.onclick = () => {
    rewriteText.value = initial;
    validate();
    rewriteText.focus();
  };
  rewriteCancel.onclick = () => rewriteModal.close();
  rewriteModal.oncancel = event => { if (rewriteText.disabled) event.preventDefault(); };
  rewriteText.value = initial;
  validate();
  rewriteForm.onsubmit = async event => {
    event.preventDefault();
    if (session !== currentSession || rewriteSubmit.disabled) return;
    const text = rewriteText.value;
    rewriteSubmit.disabled = rewriteCancel.disabled = rewriteReset.disabled = rewriteText.disabled = true;
    rewriteSubmit.textContent = "保存中…";
    try {
      if (!(await flushAllCommentSaves())) throw new Error("批注未保存，请先保存批注。");
      const result = await callPanel({ name: "app_rewrite_paragraph", arguments: {
        session_dir: session.session_dir, hunk_id: h.id, round: session.round, expected_hash: h.cand_xml_hash, text,
      } });
      const data = result.structuredContent as { ok: boolean; message?: string; restored?: boolean } | undefined;
      if (result.isError || !data?.ok) {
        throw new Error(data?.message || "写入失败，请检查候选稿后重试。");
      }
      rewriteModal.close();
      if (session !== currentSession) return;
      const before = getVisibleHunks();
      editingId = "";
      await loadSession(session.session_dir);
      if (session === currentSession) return;
      if (!cards.has(h.id) || cards.get(h.id)?.hidden) focusAfterRemoval(before, h);
      else jumpTo(h.id);
      showToast(data.restored ? "该段已恢复原稿" : "已替换候选稿并通过");
    } catch (error) {
      rewriteError.textContent = error instanceof Error ? error.message : "未能保存段落。";
    } finally {
      rewriteSubmit.disabled = rewriteCancel.disabled = rewriteReset.disabled = rewriteText.disabled = false;
      rewriteSubmit.textContent = "替换并通过";
    }
  };
  rewriteModal.showModal();
  rewriteText.focus();
}


function decide(h: Hunk, status: HunkStatus) {
  if (currentSession?.status === "finalized") return;
  const visible = getVisibleHunks();
  const reject = status === "rejected";
  editingId = reject && activeFilter !== "all" && activeFilter !== status ? h.id : "";
  void saveDecision(h.id, status, h.comment);
  updateCard(h);
  refreshFilter();
  if (cards.get(h.id)?.hidden) {
    focusAfterRemoval(visible, h);
  } else {
    focusHunk(h.id);
    if (reject) toggleComment(h, true);
  }
}

function updateDiff(h: Hunk) {
  cards.get(h.id)?.querySelector(".diff-body")?.replaceWith(renderDiffBody(h));
}

function setView(view: typeof viewMode, baseline: typeof baselineMode) {
  viewMode = view;
  baselineMode = baseline;
  btnViewUnified.setAttribute("aria-pressed", String(view === "unified"));
  btnViewSplit.setAttribute("aria-pressed", String(view === "split"));
  btnViewClean.setAttribute("aria-pressed", String(view === "clean"));
  baselineToggleEl.classList.toggle("hidden", view === "clean" || (currentSession?.round ?? 0) < 2);
  btnBaseOriginal.setAttribute("aria-pressed", String(baseline === "original"));
  btnBasePrev.setAttribute("aria-pressed", String(baseline === "prev"));
  hunkListEl.dataset.view = view;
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

function updateSummaryToggle() {
  const expanded = summaryToggle.getAttribute("aria-expanded") === "true";
  summaryToggle.hidden = !expanded && roundSummaryEl.scrollWidth <= roundSummaryEl.parentElement!.clientWidth;
  summaryToggle.textContent = expanded ? "收起" : "展开";
}

new ResizeObserver(updateSummaryToggle).observe(roundSummaryEl.parentElement!);
summaryToggle.addEventListener("click", () => {
  summaryToggle.setAttribute("aria-expanded", String(summaryToggle.getAttribute("aria-expanded") !== "true"));
  updateSummaryToggle();
});

function render() {
  const session = currentSession;
  sessionTitleEl.textContent = session?.title || "论文 Diff 审阅";
  sessionTitleEl.title = sessionTitleEl.textContent;
  document.title = sessionTitleEl.textContent;
  const round = session?.round ?? 0;
  roundBadgeEl.textContent = "第 " + round + " 轮";
  roundBadgeEl.classList.toggle("hidden", !round);
  roundSummaryEl.replaceChildren();
  if (session?.round_summary) appendRichText(roundSummaryEl, session.round_summary);
  roundSummaryEl.title = session?.round_summary ?? "";
  roundSummaryEl.classList.toggle("hidden", !session?.round_summary);
  summaryToggle.setAttribute("aria-expanded", "false");
  updateSummaryToggle();
  setView(viewMode, round < 2 ? "original" : baselineMode);
  renderSessionSelect();
  cards.clear();
  hunkListEl.replaceChildren();
  const isFinalized = session?.status === "finalized";
  const hunks = session?.hunks ?? [];
  for (const h of hunks) {
    const card = document.createElement("article");
    card.className = "hunk-card";
    card.dataset.hunkId = h.id;
    cards.set(h.id, card);
    const heading = document.createElement("h2");
    heading.className = "section-name";
    heading.title = h.section || "文档开头";
    heading.textContent = heading.title.split(" > ").at(-1)!;
    const change = document.createElement("div");
    change.className = "change";
    const proof = document.createElement("div");
    proof.className = "proof";
    proof.append(renderDiffBody(h));
    const annotation = document.createElement("div");
    annotation.className = "annotation";
    const header = document.createElement("header");
    header.className = "hunk-header";
    const meta = document.createElement("div");
    meta.className = "hunk-meta";
    const formula = h.kind === "modify" && /^⟨DM:[^⟩]+⟩$/.test(h.new_text.trim());
    const kind = h.kind === "format_or_media" && h.table_diff ? "表格格式" :
      h.kind === "format_or_media" && h.editable ? "格式修改" : KIND_LABELS[h.kind] || h.kind;
    meta.append(label("hunk-id", h.id), label("kind", formula ? "公式修改" : kind));
    if (h.manual_revert_required) meta.append(label("badge warning", "需手工回退"));
    if (h.rewritten) meta.append(label("badge updated", "作者重写"));
    if (h.unchanged_since_reject) meta.append(label("badge warning", "上轮未改动"));
    if (round >= 2 && h.updated_in_round === round) meta.append(label("badge updated", "本轮更新"));
    header.append(meta, label("decision", ""));
    annotation.append(header);
    change.append(proof, annotation);
    card.append(heading, change);
    if (h.ai_reason) {
      const reason = document.createElement("div");
      reason.className = "reason";
      appendRichText(reason, h.ai_reason);
      reason.title = "修改说明";
      annotation.append(reason);
    }
    if (h.context_before || h.context_after) {
      const details = document.createElement("details");
      details.className = "context-drawer";
      const summary = document.createElement("summary");
      summary.append(icon("chevron"), "上下文");
      details.append(summary);
      for (const [title, value] of [["上文", h.context_before], ["下文", h.context_after]]) {
        if (!value) continue;
        const p = document.createElement("div");
        p.className = "context-text";
        p.append(label("context-label", title!));
        appendRichText(p, value);
        details.append(p);
      }
      proof.append(details);
    }

    // Multi-round history drawer
    if (h.history && h.history.length > 0) {
      const hDetails = document.createElement("details");
      hDetails.className = "history-drawer";
      const hSum = document.createElement("summary");
      hSum.textContent = `历史修订记录（${h.history.length} 次）`;
      hDetails.appendChild(hSum);
      for (const entry of h.history) {
        const item = document.createElement("div");
        item.className = "history-item";
        const hm = document.createElement("div");
        hm.className = "history-meta";
        hm.textContent = entry.rewritten ? `第 ${entry.round} 轮 · 作者重写前` : `第 ${entry.round} 轮修改前意见：${entry.comment || "（无批注）"}`;
        item.appendChild(hm);
        const ht = document.createElement("div");
        ht.style.whiteSpace = "pre-wrap";
        appendRichText(ht, entry.prev_text || "");
        item.appendChild(ht);
        hDetails.appendChild(item);
      }
      proof.appendChild(hDetails);
    }

    if (isFinalized) {
      if (h.comment) {
        const note = label("saved-comment", h.comment);
        note.prepend(icon("comment"));
        annotation.append(note);
      }
    } else {
      const actions = document.createElement("div");
      actions.className = "hunk-actions";
      const row = document.createElement("div");
      row.className = "action-row";
      for (const [status, text, symbol, key] of [
        ["approved", "通过", "check", "A"],
        ["rejected", "不通过", "x", "R"],
        ["reverted", "放弃", "undo", "U"],
      ] as const) {
        const btn = document.createElement("button");
        btn.className = "action-btn";
        btn.dataset.status = status;
        btn.title = (status === "reverted" ? "放弃修改" : text) + " (" + key + ")";
        btn.append(icon(symbol), text);
        btn.addEventListener("click", () => decide(h, status));
        row.append(btn);
      }
      if (h.editable) {
        const rewrite = document.createElement("button");
        rewrite.className = "rewrite-btn";
        rewrite.title = "重写段落 (E)";
        rewrite.append(icon("edit"), "重写");
        rewrite.onclick = () => editParagraph(h);
        row.append(rewrite);
      }
      const toggle = document.createElement("button");
      toggle.className = "comment-toggle";
      toggle.title = "批注 (C)";
      toggle.append(icon("comment"), label("comment-label", "批注"));
      toggle.setAttribute("aria-label", "批注");
      const textarea = document.createElement("textarea");
      textarea.className = "comment-box";
      textarea.hidden = !h.comment && h.status !== "rejected";
      textarea.setAttribute("aria-label", h.id + " 审阅批注");
      textarea.placeholder = h.last_comment ? "上轮意见 · " + h.last_comment : "写下修改建议，批注会自动保存…";
      textarea.value = h.comment || "";
      textarea.addEventListener("input", () => scheduleCommentSave(h.id, textarea.value));
      textarea.addEventListener("blur", () => void flushCommentSave(h.id));
      toggle.setAttribute("aria-expanded", String(!textarea.hidden));
      toggle.addEventListener("click", () => toggleComment(h, textarea.hidden));
      row.append(toggle);
      actions.append(row, textarea);
      annotation.append(actions);
    }
    card.addEventListener("pointerdown", () => focusHunk(h.id));
    card.addEventListener("focusin", () => focusHunk(h.id));
    updateCard(h);
    hunkListEl.append(card);
  }
  refreshFilter();
  const visible = getVisibleHunks();
  if (!visible.some(h => h.id === focusedId)) focusedId = visible[0]?.id ?? "";
  focusHunk(focusedId);
}

function applyPayload(payload: SessionPayload | undefined) {
  if (!payload) return;
  if (rewriteModal.open) rewriteModal.close();
  if (promptModal.open) promptModal.close();
  if (payload.session_dir !== currentSession?.session_dir || payload.round !== currentSession?.round) {
    editingId = focusedId = search.value = "";
    activeFilter = "all";
    baselineMode = "original";
    scroller.scrollTop = outlineList.scrollTop = 0;
    expandedTables.clear();
    mediaCache.clear();
    setSaveStatus("");
  }
  for (const timer of saveTimers.values()) window.clearTimeout(timer);
  saveTimers.clear();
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
    if (activeFilter === "pending") selectFilter("all");
    showToast("已将其余待审项全部标记为通过");
  } catch (err) {
    showToast(`操作失败: ${err instanceof Error ? err.message : String(err)}`);
  }
}

async function handlePrimarySubmit() {
  const review = currentSession;
  if (!review?.session_dir || !(await flushAllCommentSaves())) return;
  if (review !== currentSession || promptModal.open || btnPrimarySubmit.disabled) return;
  const counts = computeCounts(review.hunks ?? []);
  const allApproved = counts.approved === counts.total;

  const session = `论文审阅会话 ${review.session_id} 第 ${review.round} 轮`;
  const initial = allApproved
    ? `${session} 的 ${counts.approved} 条修改均已通过。请核对反馈，备份并写入正式稿，按项目要求验收。`
    : `${session} 已审完。请读取我的批注，先回退放弃项，再修订未通过项，完成后重新打开审阅面板。`;

  const form = promptModal.querySelector("form")!;
  const text = form.querySelector("textarea")!;
  const hint = document.getElementById("prompt-hint")!;
  const submit = form.querySelector<HTMLButtonElement>('[type="submit"]')!;
  const reset = document.getElementById("prompt-reset") as HTMLButtonElement;
  const cancel = document.getElementById("prompt-cancel") as HTMLButtonElement;
  const send = !localPanel && !!app.getHostCapabilities()?.message;
  document.getElementById("prompt-title")!.textContent = allApproved ? "定稿提示词" : "返工提示词";
  submit.textContent = send ? "发送到对话" : "复制提示词";
  const instructions = send ? "确认后将这段提示词发送到当前对话。" : "复制后，请粘贴到当前对话并发送。";
  function validate() {
    submit.disabled = !text.value.trim();
    reset.disabled = text.value === initial;
    if (hint.textContent !== instructions) hint.textContent = instructions;
  }
  text.oninput = validate;
  reset.onclick = () => {
    text.value = initial;
    validate();
    text.focus();
  };
  cancel.onclick = () => promptModal.close();
  promptModal.oncancel = e => {
    if (text.readOnly) e.preventDefault();
  };
  form.onsubmit = async e => {
    e.preventDefault();
    if (submit.disabled || review !== currentSession) return;
    const message = text.value;
    text.readOnly = submit.disabled = cancel.disabled = reset.disabled = true;
    hint.textContent = send ? "正在发送…" : "正在复制…";
    let sent = false;
    if (send) {
      try {
        const result = await app.sendMessage({
          role: "user",
          content: [{ type: "text", text: message }],
        });
        sent = !result.isError;
      } catch {
        // A host may advertise messaging but reject the request. Offer the same text for copying.
      }
    }
    if (review !== currentSession) return;
    try {
      if (!sent) await navigator.clipboard.writeText(message);
    } catch {
      if (review !== currentSession) return;
      text.readOnly = cancel.disabled = false;
      validate();
      hint.textContent = "请手动复制选中的提示词，粘贴到当前对话并发送。";
      text.select();
      return;
    }
    if (review !== currentSession) return;
    promptModal.close();
    showToast(sent ? "已提交至对话窗口" : "提示词已复制，请粘贴到当前对话并发送");
  };
  text.readOnly = cancel.disabled = false;
  text.value = initial;
  validate();
  toastEl.classList.add("hidden");
  promptModal.showModal();
  text.setSelectionRange(initial.length, initial.length);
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

function keepReadingPosition(update: () => void) {
  const anchor = cards.get(focusedId);
  const top = anchor?.getBoundingClientRect().top;
  update();
  if (anchor && top !== undefined) scroller.scrollTop += anchor.getBoundingClientRect().top - top;
}

function changeView(view: typeof viewMode, baseline: typeof baselineMode) {
  if (view === viewMode && baseline === baselineMode) return;
  keepReadingPosition(() => {
    setView(view, baseline);
    for (const h of currentSession?.hunks ?? []) updateDiff(h);
  });
}

btnViewClean.addEventListener("click", () => changeView("clean", baselineMode));
btnViewUnified.addEventListener("click", () => changeView("unified", baselineMode));
btnViewSplit.addEventListener("click", () => changeView("split", baselineMode));
btnBaseOriginal.addEventListener("click", () => changeView(viewMode, "original"));
btnBasePrev.addEventListener("click", () => changeView(viewMode, "prev"));
filterMenu.addEventListener("change", () => selectFilter(FILTER_OPTIONS[filterMenu.selectedIndex].key));

sessionSelectEl.addEventListener("change", async () => {
  const dir = sessionSelectEl.value;
  if (dir && await flushAllCommentSaves()) await loadSession(dir);
  sessionSelectEl.value = currentSession?.session_dir ?? "";
});

btnNext.addEventListener("click", nextPending);
btnBatchApprove.addEventListener("click", () => {
  const count = computeCounts(currentSession?.hunks ?? []).pending;
  document.getElementById("batch-title")!.textContent = "确认通过其余 " + count + " 条待审修改？";
  batchModal.returnValue = "";
  batchModal.showModal();
});
batchModal.addEventListener("close", () => {
  if (batchModal.returnValue === "approve") void handleBatchApprove();
});
btnPrimarySubmit.addEventListener("click", () => void handlePrimarySubmit());
document.getElementById("help")!.addEventListener("click", () => shortcuts.showModal());
lightboxCloseBtn.addEventListener("click", closeLightbox);
lightboxEl.querySelector(".lightbox-backdrop")?.addEventListener("click", closeLightbox);

function showOutline() {
  if (wide.matches) {
    keepReadingPosition(() => workspace.classList.remove("no-rail"));
    showOutlineBtn.setAttribute("aria-expanded", "true");
  } else {
    navModal.append(outline);
    navModal.showModal();
    showOutlineBtn.setAttribute("aria-expanded", "true");
  }
  search.focus();
  search.select();
}
showOutlineBtn.setAttribute("aria-expanded", String(wide.matches));
showOutlineBtn.addEventListener("click", () => {
  if (wide.matches && !workspace.classList.contains("no-rail")) {
    keepReadingPosition(() => workspace.classList.add("no-rail"));
    showOutlineBtn.setAttribute("aria-expanded", "false");
  } else {
    showOutline();
  }
});
document.getElementById("close-outline")!.addEventListener("click", () => navModal.close());
navModal.addEventListener("close", () => {
  document.getElementById("rail")!.append(outline);
  showOutlineBtn.setAttribute("aria-expanded", String(wide.matches));
});
wide.addEventListener("change", () => {
  workspace.classList.remove("no-rail");
  showOutlineBtn.setAttribute("aria-expanded", String(wide.matches));
  if (wide.matches && navModal.open) navModal.close();
});
search.addEventListener("input", renderOutline);
search.addEventListener("keydown", e => {
  if (e.key === "Enter" && !e.isComposing) outlineList.querySelector("button")?.click();
});

// Keep keyboard actions on screen after manual scrolling.
let scrollFrame = 0;
scroller.addEventListener("scroll", () => {
  if (scrollFrame) return;
  scrollFrame = requestAnimationFrame(() => {
    scrollFrame = 0;
    const bounds = scroller.getBoundingClientRect();
    const rect = cards.get(focusedId)?.getBoundingClientRect();
    if (rect && rect.bottom > bounds.top + 24 && rect.top < bounds.bottom - 24) return;
    const first = getVisibleHunks().find(h => cards.get(h.id)!.getBoundingClientRect().bottom > bounds.top + 24);
    if (first) {
      focusHunk(first.id);
      if (wide.matches) document.getElementById("nav-" + first.id)?.scrollIntoView({ block: "nearest" });
    }
  });
});

document.addEventListener("keydown", e => {
  if (e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey || e.isComposing) return;
  if (!lightboxEl.classList.contains("hidden")) {
    if (e.key === "Escape") closeLightbox();
    return;
  }
  if (document.querySelector("dialog[open]")) return;
  const target = e.target as HTMLElement;
  if (target.matches("textarea, input, select, [contenteditable]")) {
    if (e.key === "Escape") target.blur();
    return;
  }
  if (e.key === "/") {
    e.preventDefault();
    showOutline();
    return;
  }
  if (e.key === "n") return nextPending();
  const visible = getVisibleHunks();
  const index = visible.findIndex(h => h.id === focusedId);
  if (index < 0) return;
  if (e.key === "j" || e.key === "k") {
    const next = visible[index + (e.key === "j" ? 1 : -1)];
    if (next) jumpTo(next.id);
    return;
  }
  if (e.repeat || currentSession?.status === "finalized") return;
  const h = visible[index];
  if (e.key === "r" || e.key === "c") e.preventDefault();
  if (e.key === "a") decide(h, "approved");
  if (e.key === "r") decide(h, "rejected");
  if (e.key === "u") decide(h, "reverted");
  if (e.key === "e") editParagraph(h);
  if (e.key === "c") toggleComment(h, true);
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
  document.querySelector<HTMLLinkElement>('link[rel="icon"]')!.href = document.querySelector<HTMLImageElement>(".project-icon")!.src;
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
