#!/usr/bin/env python3
"""Structured DOCX diff, review-state, safe-revert, and finalize engine."""

from __future__ import annotations

import argparse
import base64
import copy
import datetime as dt
import difflib
import hashlib
import io
import json
import os
import re
import secrets
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
R = f"{{{R_NS}}}"
REL = f"{{{REL_NS}}}"
A = f"{{{A_NS}}}"

COMPLEX_REF_TAGS = {
    f"{W}bookmarkStart",
    f"{W}bookmarkEnd",
    f"{W}hyperlink",
    f"{W}drawing",
    f"{W}commentRangeStart",
    f"{W}commentRangeEnd",
    f"{W}commentReference",
    f"{W}fldChar",
}

CAPTION_RE = re.compile(r"^(表|算法)\s*\d+-\d+")
CHAPTER_RE = re.compile(r"^第\s*\d+\s*章")
SECTION_RE = re.compile(r"^(\d+\.\d+(?:\.\d+){0,2})\s+")
TOKEN_RE = re.compile(r"⟨[^⟩]+⟩|[A-Za-z0-9_.\-%/+]+|[\u4e00-\u9fff]|[^\s]|\s+")
MATH_FORMAT_VERSION = "latex_v1"
RENDER_FORMAT_VERSION = "rich_v4"
EQ_NUM_ONLY_RE = re.compile(r"^\s*[（(]?\s*\d+-\d+[a-zA-Z]?\s*[）)]?\s*$")

UNICODE_TO_LATEX: dict[str, str] = {
    "α": r"\alpha", "β": r"\beta", "γ": r"\gamma", "δ": r"\delta",
    "ε": r"\varepsilon", "ϵ": r"\epsilon", "ζ": r"\zeta", "η": r"\eta",
    "θ": r"\theta", "ϑ": r"\vartheta", "ι": r"\iota", "κ": r"\kappa",
    "λ": r"\lambda", "μ": r"\mu", "ν": r"\nu", "ξ": r"\xi",
    "π": r"\pi", "ϖ": r"\varpi", "ρ": r"\rho", "ϱ": r"\varrho",
    "σ": r"\sigma", "ς": r"\varsigma", "τ": r"\tau", "υ": r"\upsilon",
    "φ": r"\phi", "ϕ": r"\varphi", "χ": r"\chi", "ψ": r"\psi", "ω": r"\omega",
    "Γ": r"\Gamma", "Δ": r"\Delta", "Θ": r"\Theta", "Λ": r"\Lambda",
    "Ξ": r"\Xi", "Π": r"\Pi", "Σ": r"\Sigma", "Υ": r"\Upsilon",
    "Φ": r"\Phi", "Ψ": r"\Psi", "Ω": r"\Omega",
    "·": r"\cdot", "×": r"\times", "÷": r"\div", "±": r"\pm", "∓": r"\mp",
    "−": "-", "–": "-", "—": "-",
    "≤": r"\le", "≥": r"\ge", "≠": r"\ne", "≈": r"\approx", "≡": r"\equiv",
    "∼": r"\sim", "≃": r"\simeq", "≅": r"\cong", "∝": r"\propto",
    "∈": r"\in", "∉": r"\notin", "∋": r"\ni",
    "⊂": r"\subset", "⊃": r"\supset", "⊆": r"\subseteq", "⊇": r"\supseteq",
    "∪": r"\cup", "∩": r"\cap", "∖": r"\setminus", "∅": r"\emptyset",
    "→": r"\to", "←": r"\leftarrow", "↔": r"\leftrightarrow",
    "⇒": r"\Rightarrow", "⇐": r"\Leftarrow", "⇔": r"\Leftrightarrow",
    "↦": r"\mapsto", "↑": r"\uparrow", "↓": r"\downarrow",
    "∞": r"\infty", "∂": r"\partial", "∇": r"\nabla",
    "∀": r"\forall", "∃": r"\exists", "¬": r"\neg",
    "∧": r"\land", "∨": r"\lor", "⊕": r"\oplus", "⊗": r"\otimes",
    "∑": r"\sum", "∏": r"\prod", "∫": r"\int", "∬": r"\iint", "∮": r"\oint",
    "⌈": r"\lceil", "⌉": r"\rceil", "⌊": r"\lfloor", "⌋": r"\rfloor",
    "⟨": r"\langle", "⟩": r"\rangle", "‖": r"\|",
    "…": r"\ldots", "⋯": r"\cdots", "⋮": r"\vdots", "⋱": r"\ddots",
    "′": "'", "″": "''", "°": r"^{\circ}", "∗": "*", "⋆": r"\star",
    "∘": r"\circ", "∙": r"\bullet", "⊤": r"\top", "⊥": r"\perp",
    "ℝ": r"\mathbb{R}", "ℕ": r"\mathbb{N}", "ℤ": r"\mathbb{Z}",
    "ℚ": r"\mathbb{Q}", "ℂ": r"\mathbb{C}", "𝔼": r"\mathbb{E}",
    "ℙ": r"\mathbb{P}", "𝕀": r"\mathbb{I}",
    "\u00a0": " ", "\u200b": "", "\u2009": r"\,", "\u200a": r"\,",
}

KNOWN_MATH_FUNCS = {
    "min", "max", "lim", "ln", "log", "exp", "sin", "cos", "tan",
    "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "sup", "inf", "arg", "argmin", "argmax", "det", "dim", "ker", "Pr", "gcd",
}

LATEX_ESCAPES = {
    "{": r"\{",
    "}": r"\}",
    "%": r"\%",
    "&": r"\&",
    "#": r"\#",
    "$": r"\$",
    "_": r"\_",
    "\\": r"\backslash ",
    "~": r"\sim ",
    "^": r"\hat{} ",
}

CJK_SEG_RE = re.compile(r"([\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]+)")
LATEX_CMD_END_RE = re.compile(r"\\[a-zA-Z]+$")
ALPHA_RUN_RE = re.compile(r"[A-Za-z]+")

ACCENT_MAP = {
    "": ("\\hat", "\\widehat"),
    "\u0302": ("\\hat", "\\widehat"),
    "^": ("\\hat", "\\widehat"),
    "ˆ": ("\\hat", "\\widehat"),
    "\u0304": ("\\bar", "\\overline"),
    "¯": ("\\bar", "\\overline"),
    "‾": ("\\bar", "\\overline"),
    "\u0303": ("\\tilde", "\\widetilde"),
    "~": ("\\tilde", "\\widetilde"),
    "˜": ("\\tilde", "\\widetilde"),
    "\u0307": ("\\dot", "\\dot"),
    "\u0308": ("\\ddot", "\\ddot"),
    "\u20d7": ("\\vec", "\\overrightarrow"),
    "→": ("\\vec", "\\overrightarrow"),
    "\u030c": ("\\check", "\\check"),
    "ˇ": ("\\check", "\\check"),
    "\u0301": ("\\acute", "\\acute"),
    "\u0300": ("\\grave", "\\grave"),
    "\u0306": ("\\breve", "\\breve"),
}

DELIM_MAP = {
    "": ".",
    "(": "(",
    ")": ")",
    "[": "[",
    "]": "]",
    "{": r"\{",
    "}": r"\}",
    "|": "|",
    "‖": r"\|",
    "⌈": r"\lceil",
    "⌉": r"\rceil",
    "⌊": r"\lfloor",
    "⌋": r"\rfloor",
    "⟨": r"\langle",
    "⟩": r"\rangle",
    "<": r"\langle",
    ">": r"\rangle",
}

NARY_MAP = {
    "∑": r"\sum",
    "∏": r"\prod",
    "∐": r"\coprod",
    "∫": r"\int",
    "∬": r"\iint",
    "∭": r"\iiint",
    "∮": r"\oint",
    "⋃": r"\bigcup",
    "⋂": r"\bigcap",
    "⨁": r"\bigoplus",
    "⨂": r"\bigotimes",
    "⋁": r"\bigvee",
    "⋀": r"\bigwedge",
}

STYLE_HEADING_MAP = {
    "heading 1": 1,
    "heading1": 1,
    "标题 1": 1,
    "标题1": 1,
    "heading 2": 2,
    "heading2": 2,
    "标题 2": 2,
    "标题2": 2,
    "heading 3": 3,
    "heading3": 3,
    "标题 3": 3,
    "标题3": 3,
}


def now_iso() -> str:
    return dt.datetime.now(dt.timezone.utc).astimezone().isoformat(timespec="seconds")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def atomic_write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    text = json.dumps(data, ensure_ascii=False, indent=2)
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, path)


def load_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def emit(obj: Any, exit_code: int = 0) -> None:
    print(json.dumps(obj, ensure_ascii=False, indent=2))
    raise SystemExit(exit_code)


def normalize_media_target(target: str) -> str:
    cleaned = target.replace("\\", "/").lstrip("/")
    if cleaned.startswith("word/"):
        return cleaned
    while cleaned.startswith("../"):
        cleaned = cleaned[3:]
    return f"word/{cleaned}"


def load_heading_styles(zf: zipfile.ZipFile) -> dict[str, int]:
    mapping: dict[str, int] = {}
    if "word/styles.xml" not in zf.namelist():
        return mapping
    root = etree.fromstring(zf.read("word/styles.xml"))
    for st in root.findall(f".//{W}style"):
        style_id = st.get(f"{W}styleId")
        if not style_id:
            continue
        name_el = st.find(f"{W}name")
        name_val = (name_el.get(f"{W}val") if name_el is not None else "") or ""
        outline_el = st.find(f"{W}pPr/{W}outlineLvl")
        level: int | None = None
        if outline_el is not None:
            raw = outline_el.get(f"{W}val")
            if raw is not None and raw.isdigit():
                lvl = int(raw) + 1
                if 1 <= lvl <= 3:
                    level = lvl
        if level is None:
            low_name = name_val.strip().lower()
            low_id = style_id.strip().lower()
            level = STYLE_HEADING_MAP.get(low_name) or STYLE_HEADING_MAP.get(low_id)
        if level is not None:
            mapping[style_id] = level
    return mapping


def load_rels(zf: zipfile.ZipFile) -> dict[str, str]:
    rels: dict[str, str] = {}
    rel_path = "word/_rels/document.xml.rels"
    if rel_path not in zf.namelist():
        return rels
    root = etree.fromstring(zf.read(rel_path))
    for el in root.findall(f"{REL}Relationship"):
        rid = el.get("Id")
        target = el.get("Target")
        if rid and target:
            rels[rid] = target
    return rels


def collect_media_hashes(zf: zipfile.ZipFile) -> dict[str, str]:
    hashes: dict[str, str] = {}
    for name in zf.namelist():
        if name.startswith("word/media/") and not name.endswith("/"):
            hashes[name] = sha256_bytes(zf.read(name))
    return hashes


def collect_referenced_media(el: etree._Element, rels: dict[str, str], media_hashes: dict[str, str]) -> list[str]:
    found: list[str] = []
    seen: set[str] = set()
    for node in el.iter():
        for attr in (f"{R}embed", f"{R}id", f"{R}link"):
            rid = node.get(attr)
            if rid and rid in rels:
                target = normalize_media_target(rels[rid])
                if target in media_hashes and target not in seen:
                    seen.add(target)
                    found.append(f"{target}:{media_hashes[target]}")
    return sorted(found)


def collect_rids(el: etree._Element) -> set[str]:
    rids: set[str] = set()
    for node in el.iter():
        for attr in (f"{R}embed", f"{R}id", f"{R}link"):
            val = node.get(attr)
            if val:
                rids.add(val)
    return rids


def collect_bookmark_names(el: etree._Element) -> set[str]:
    names: set[str] = set()
    for node in el.iter(f"{W}bookmarkStart"):
        nm = node.get(f"{W}name")
        if nm:
            names.add(nm)
    return names


def has_complex_refs(el: etree._Element) -> bool:
    for node in el.iter():
        if node.tag in COMPLEX_REF_TAGS:
            return True
    return False


def _join_tex_parts(parts: list[str]) -> str:
    out = ""
    for part in parts:
        if not part:
            continue
        if out and LATEX_CMD_END_RE.search(out) and part[0].isascii() and part[0].isalpha():
            out += " " + part
        else:
            out += part
    return out


def _escape_cjk_for_text(seg: str) -> str:
    buf = []
    for ch in seg:
        if ch in ("{", "}", "%", "&", "#", "$", "_"):
            buf.append("\\" + ch)
        elif ch == "\\":
            buf.append(r"\textbackslash ")
        else:
            buf.append(ch)
    return "".join(buf)


def _convert_math_chars(text: str, upright: bool = False) -> str:
    if not text:
        return ""
    tokens: list[str] = []
    if upright:
        # Split on ASCII letter runs vs everything else so functions & words stay upright
        pos = 0
        for m in ALPHA_RUN_RE.finditer(text):
            if m.start() > pos:
                tokens.append(_convert_math_chars(text[pos : m.start()], upright=False))
            word = m.group(0)
            if word in KNOWN_MATH_FUNCS:
                tokens.append("\\" + word)
            else:
                tokens.append(f"\\mathrm{{{word}}}")
            pos = m.end()
        if pos < len(text):
            tokens.append(_convert_math_chars(text[pos:], upright=False))
        return _join_tex_parts(tokens)

    # Normal math mode: wrap CJK runs in \text{...} and map Greek/operators
    segs = CJK_SEG_RE.split(text)
    for seg in segs:
        if not seg:
            continue
        if CJK_SEG_RE.fullmatch(seg):
            tokens.append(f"\\text{{{_escape_cjk_for_text(seg)}}}")
            continue
        # Preserve multi-letter known functions if written unstyled (e.g. "lim", "min", "max")
        buf: list[str] = []
        i = 0
        n = len(seg)
        while i < n:
            ch = seg[i]
            if ch in UNICODE_TO_LATEX:
                buf.append(UNICODE_TO_LATEX[ch])
                i += 1
            elif ch in LATEX_ESCAPES:
                buf.append(LATEX_ESCAPES[ch])
                i += 1
            elif ch.isascii() and ch.isalpha():
                j = i
                while j < n and seg[j].isascii() and seg[j].isalpha():
                    j += 1
                word = seg[i:j]
                if word in KNOWN_MATH_FUNCS:
                    buf.append("\\" + word)
                else:
                    buf.append(word)
                i = j
            else:
                buf.append(ch)
                i += 1
        tokens.append(_join_tex_parts(buf))
    return _join_tex_parts(tokens)


def _omml_children(parent: etree._Element) -> str:
    return _join_tex_parts([_omml_node(c) for c in parent])


def _omml_child_text(parent: etree._Element, local: str) -> str:
    child = parent.find(f"{M}{local}")
    if child is None:
        return ""
    return _omml_children(child).strip()


def _omml_delim_tex(ch: str) -> str:
    if ch in DELIM_MAP:
        return DELIM_MAP[ch]
    if ch in UNICODE_TO_LATEX:
        return UNICODE_TO_LATEX[ch]
    if ch in LATEX_ESCAPES:
        return LATEX_ESCAPES[ch]
    return ch


def _is_single_base_token(tex: str) -> bool:
    t = tex.strip()
    if len(t) <= 1:
        return True
    if re.fullmatch(r"\\[a-zA-Z]+", t):
        return True
    return False


def _wrap_script_base(base: str) -> str:
    b = base.strip()
    if not b:
        return "{}"
    return f"{{{b}}}"


def _omml_node(el: etree._Element) -> str:
    tag = el.tag
    if not isinstance(tag, str) or not tag.startswith(M):
        return ""
    local = tag[len(M):]

    if local in ("oMathPara", "oMath", "e"):
        return _omml_children(el)

    if local in ("oMathParaPr", "rPr", "ctrlPr", "sSubPr", "sSupPr", "sSubSupPr", "sPrePr",
                 "fPr", "radPr", "accPr", "barPr", "naryPr", "limLowPr", "limUppPr",
                 "dPr", "mPr", "eqArrPr", "funcPr", "borderBoxPr", "boxPr", "groupChrPr",
                 "phantPr", "argPr"):
        return ""

    if local == "r":
        sty_el = el.find(f"{M}rPr/{M}sty")
        sty = sty_el.get(f"{M}val") if sty_el is not None else ""
        # Check whether word-level bold/italic exists when m:sty is absent
        raw_parts = []
        for child in el:
            if child.tag == f"{M}t" and child.text:
                raw_parts.append(child.text)
            elif child.tag == f"{M}br":
                raw_parts.append(r" \\ ")
        raw = "".join(raw_parts)
        if not raw:
            return ""
        if sty == "p":
            return _convert_math_chars(raw, upright=True)
        if sty == "b":
            inner = _convert_math_chars(raw, upright=False)
            if re.search(r"\\[a-zA-Z]+", inner):
                return f"\\boldsymbol{{{inner}}}"
            return f"\\mathbf{{{inner}}}"
        if sty == "bi":
            inner = _convert_math_chars(raw, upright=False)
            return f"\\boldsymbol{{{inner}}}"
        return _convert_math_chars(raw, upright=False)

    if local == "t":
        return _convert_math_chars(el.text or "", upright=False)

    if local == "sSub":
        base = _omml_child_text(el, "e")
        sub = _omml_child_text(el, "sub")
        return f"{_wrap_script_base(base)}_{{{sub}}}"

    if local == "sSup":
        base = _omml_child_text(el, "e")
        sup = _omml_child_text(el, "sup")
        return f"{_wrap_script_base(base)}^{{{sup}}}"

    if local == "sSubSup":
        base = _omml_child_text(el, "e")
        sub = _omml_child_text(el, "sub")
        sup = _omml_child_text(el, "sup")
        return f"{_wrap_script_base(base)}_{{{sub}}}^{{{sup}}}"

    if local == "sPre":
        sub = _omml_child_text(el, "sub")
        sup = _omml_child_text(el, "sup")
        base = _omml_child_text(el, "e")
        return f"{{}}_{{{sub}}}^{{{sup}}}{_wrap_script_base(base)}"

    if local == "f":
        ftype_el = el.find(f"{M}fPr/{M}type")
        ftype = ftype_el.get(f"{M}val") if ftype_el is not None else "bar"
        num = _omml_child_text(el, "num")
        den = _omml_child_text(el, "den")
        if ftype == "lin":
            return f"{num}/{den}"
        if ftype == "noBar":
            return f"\\genfrac{{}}{{}}{{0pt}}{{}}{{{num}}}{{{den}}}"
        return f"\\frac{{{num}}}{{{den}}}"

    if local == "rad":
        deg_hide_el = el.find(f"{M}radPr/{M}degHide")
        deg_hide = (deg_hide_el.get(f"{M}val") == "1") if deg_hide_el is not None else False
        deg = "" if deg_hide else _omml_child_text(el, "deg")
        base = _omml_child_text(el, "e")
        if deg:
            return f"\\sqrt[{deg}]{{{base}}}"
        return f"\\sqrt{{{base}}}"

    if local == "acc":
        chr_el = el.find(f"{M}accPr/{M}chr")
        chr_val = chr_el.get(f"{M}val") if chr_el is not None else "\u0302"
        base = _omml_child_text(el, "e")
        short_cmd, wide_cmd = ACCENT_MAP.get(chr_val, ("\\hat", "\\widehat"))
        cmd = short_cmd if _is_single_base_token(base) else wide_cmd
        return f"{cmd}{{{base}}}"

    if local == "bar":
        pos_el = el.find(f"{M}barPr/{M}pos")
        pos = pos_el.get(f"{M}val") if pos_el is not None else "top"
        base = _omml_child_text(el, "e")
        if pos == "bot":
            return f"\\underline{{{base}}}"
        return f"\\overline{{{base}}}"

    if local == "nary":
        npr = el.find(f"{M}naryPr")
        chr_el = npr.find(f"{M}chr") if npr is not None else None
        chr_val = chr_el.get(f"{M}val") if chr_el is not None else "∫"
        op_tex = NARY_MAP.get(chr_val, _convert_math_chars(chr_val, upright=False))
        sub_hide_el = npr.find(f"{M}subHide") if npr is not None else None
        sup_hide_el = npr.find(f"{M}supHide") if npr is not None else None
        sub_hide = (sub_hide_el.get(f"{M}val") == "1") if sub_hide_el is not None else False
        sup_hide = (sup_hide_el.get(f"{M}val") == "1") if sup_hide_el is not None else False
        sub = "" if sub_hide else _omml_child_text(el, "sub")
        sup = "" if sup_hide else _omml_child_text(el, "sup")
        body = _omml_child_text(el, "e")
        res = op_tex
        if sub:
            res += f"_{{{sub}}}"
        if sup:
            res += f"^{{{sup}}}"
        if body:
            res += f" {body}"
        return res

    if local == "limLow":
        base = _omml_child_text(el, "e")
        lim = _omml_child_text(el, "lim")
        # Normalize \mathrm{min} etc. to operator form
        for fn in ("lim", "min", "max", "inf", "sup"):
            if base == f"\\mathrm{{{fn}}}":
                base = f"\\{fn}"
        if base in (r"\lim", r"\min", r"\max", r"\inf", r"\sup", r"\argmin", r"\argmax"):
            return f"{base}_{{{lim}}}"
        return f"\\operatorname*{{{base}}}_{{{lim}}}"

    if local == "limUpp":
        base = _omml_child_text(el, "e")
        lim = _omml_child_text(el, "lim")
        return f"\\overset{{{lim}}}{{{base}}}"

    if local == "m":
        aligns: list[str] = []
        for mc in el.findall(f"{M}mPr/{M}mcs/{M}mc"):
            mcpr = mc.find(f"{M}mcPr")
            cnt_el = mcpr.find(f"{M}count") if mcpr is not None else None
            jc_el = mcpr.find(f"{M}mcJc") if mcpr is not None else None
            cnt = int(cnt_el.get(f"{M}val")) if (cnt_el is not None and (cnt_el.get(f"{M}val") or "").isdigit()) else 1
            jc = (jc_el.get(f"{M}val") if jc_el is not None else "center") or "center"
            col_code = "l" if jc == "left" else ("r" if jc == "right" else "c")
            aligns.extend([col_code] * cnt)
        rows_tex: list[str] = []
        max_cols = 0
        for mr in el.findall(f"{M}mr"):
            cells = [_omml_children(cell).strip() for cell in mr.findall(f"{M}e")]
            max_cols = max(max_cols, len(cells))
            rows_tex.append(" & ".join(cells))
        if not aligns:
            aligns = ["c"] * max(max_cols, 1)
        elif len(aligns) < max_cols:
            aligns.extend(["c"] * (max_cols - len(aligns)))
        col_spec = "".join(aligns[:max(max_cols, len(aligns))])
        return f"\\begin{{array}}{{{col_spec}}} " + r" \\ ".join(rows_tex) + r" \end{array}"

    if local == "d":
        dpr = el.find(f"{M}dPr")
        beg_el = dpr.find(f"{M}begChr") if dpr is not None else None
        end_el = dpr.find(f"{M}endChr") if dpr is not None else None
        sep_el = dpr.find(f"{M}sepChr") if dpr is not None else None
        # Distinguish absent element (OOXML default '(' / ')') from explicit val=""
        beg_chr = beg_el.get(f"{M}val", "") if beg_el is not None else "("
        end_chr = end_el.get(f"{M}val", "") if end_el is not None else ")"
        sep_chr = sep_el.get(f"{M}val", "") if sep_el is not None else "|"
        es = [_omml_children(child).strip() for child in el.findall(f"{M}e")]
        sep_tex = f" {_omml_delim_tex(sep_chr)} " if sep_chr else " "
        inner = sep_tex.join(es)
        beg_tex = _omml_delim_tex(beg_chr)
        end_tex = _omml_delim_tex(end_chr)
        return f"\\left{beg_tex} {inner} \\right{end_tex}"

    if local == "eqArr":
        rows = [_omml_children(child).strip() for child in el.findall(f"{M}e")]
        return r"\begin{aligned} " + r" \\ ".join(rows) + r" \end{aligned}"

    if local == "func":
        fname = _omml_child_text(el, "fName")
        body = _omml_child_text(el, "e")
        return _join_tex_parts([fname, body])

    if local == "borderBox":
        body = _omml_child_text(el, "e")
        return f"\\boxed{{{body}}}"

    if local in ("box", "groupChr", "phant"):
        return _omml_child_text(el, "e")

    return _omml_children(el)


def omml_to_latex(el: etree._Element) -> str:
    tex = _omml_node(el).strip()
    # Guarantee no stray token delimiters break TOKEN_RE
    tex = tex.replace("⟨", r"\langle ").replace("⟩", r"\rangle ")
    tex = re.sub(r"[ \t]+", " ", tex).strip()
    return tex


def format_math_element(el: etree._Element, display: bool = False) -> str:
    tex = omml_to_latex(el)
    if not tex:
        return "⟨公式⟩"
    prefix = "DM" if display else "M"
    return f"⟨{prefix}:{tex}⟩"


def _is_standalone_equation_paragraph(p_el: etree._Element) -> bool:
    if p_el.tag != f"{W}p":
        return False
    has_math = False
    non_math_parts: list[str] = []

    def walk(node: etree._Element) -> None:
        nonlocal has_math
        tag = node.tag
        if tag in (f"{M}oMathPara", f"{M}oMath"):
            has_math = True
            return
        if tag == f"{W}t" and node.text:
            non_math_parts.append(node.text)
            return
        if tag == f"{W}del":
            return
        for child in node:
            walk(child)

    walk(p_el)
    if not has_math:
        return False
    other = "".join(non_math_parts).strip()
    return other == "" or bool(EQ_NUM_ONLY_RE.match(other))


def format_media_placeholder(el: etree._Element, rels: dict[str, str], media_hashes: dict[str, str]) -> str:
    for node in el.iter():
        for attr in (f"{R}embed", f"{R}id"):
            rid = node.get(attr)
            if rid and rid in rels:
                target = normalize_media_target(rels[rid])
                digest = media_hashes.get(target, "")[:8]
                if digest:
                    return f"⟨IMG:{target}#{digest}⟩"
                return f"⟨IMG:{target}⟩"
    return "⟨图: embedded⟩"


def run_style(run: etree._Element) -> dict[str, str]:
    props = run.find(f"{W}rPr")
    style = {}
    if props is None:
        return style
    for name in ("b", "i", "strike", "dstrike", "u", "vertAlign", "color", "highlight", "sz", "rStyle"):
        prop = props.find(W + name)
        if prop is None:
            continue
        val = prop.get(W + "val", "1")
        if name in ("b", "i", "strike", "dstrike"):
            val = "0" if val.lower() in ("0", "false", "off") else "1"
        style[name] = val
    fonts = props.find(W + "rFonts")
    if fonts is not None:
        for name in ("ascii", "eastAsia", "hAnsi"):
            if fonts.get(W + name):
                style[name] = fonts.get(W + name)
    return style


def extract_inline_text(el: etree._Element, rels: dict[str, str], media_hashes: dict[str, str],
                        styles: list | None = None) -> str:
    parts: list[str] = []
    standalone_eq = _is_standalone_equation_paragraph(el)
    length = 0

    def append(text: str, style=None):
        nonlocal length
        if style:
            if styles and styles[-1][1] == length and styles[-1][2] == style:
                styles[-1] = (styles[-1][0], length + len(text), style)
            else:
                styles.append((length, length + len(text), style))
        parts.append(text)
        length += len(text)

    def walk(node: etree._Element) -> None:
        tag = node.tag
        if tag in (W + "pPr", W + "rPr"):
            return
        if tag == f"{M}oMathPara":
            append(format_math_element(node, display=True))
            return
        if tag == f"{M}oMath":
            append(format_math_element(node, display=standalone_eq))
            return
        if tag in (f"{W}drawing", f"{W}object"):
            append(format_media_placeholder(node, rels, media_hashes))
            return
        if tag == f"{W}t":
            if node.text:
                append(node.text, run_style(node.getparent()) if styles is not None else None)
            return
        if tag == f"{W}tab":
            append("    ")
            return
        if tag == f"{W}br":
            append("\n")
            return
        if tag == f"{W}del":
            # Ignore tracked deletions in plain reading extraction
            return
        for child in node:
            walk(child)

    walk(el)
    return "".join(parts)


def canonical_element_hash(el: etree._Element, rels: dict[str, str], media_hashes: dict[str, str]) -> str:
    xml_bytes = etree.tostring(el, method="c14n", exclusive=False)
    media_refs = collect_referenced_media(el, rels, media_hashes)
    h = hashlib.sha256()
    h.update(xml_bytes)
    if media_refs:
        h.update(b"\n--media--\n")
        h.update("|".join(media_refs).encode("utf-8"))
    return h.hexdigest()


def detect_heading_level(p_el: etree._Element, text: str, heading_styles: dict[str, int]) -> int | None:
    stripped = text.strip()
    if not stripped:
        return None
    pstyle = p_el.find(f"{W}pPr/{W}pStyle")
    if pstyle is not None:
        sid = pstyle.get(f"{W}val")
        if sid and sid in heading_styles:
            return heading_styles[sid]
    if CHAPTER_RE.match(stripped) and len(stripped) <= 80:
        return 1
    m = SECTION_RE.match(stripped)
    if m and len(stripped) <= 80:
        depth = m.group(1).count(".") + 1
        return min(depth, 3)
    return None


PROTECTED_MARKER = re.compile(r"(【(?:公式|交叉引用|超链接)[0-9]+】)")


def field_kind(instruction: str) -> str | None:
    match = re.match(r"\s*(REF|PAGEREF|NOTEREF|HYPERLINK)\s+\S", instruction, re.I)
    if not match:
        return None
    return "超链接" if match[1].upper() == "HYPERLINK" else "交叉引用"


def editable_segments(p: etree._Element):
    """Keep protected XML in place, exposing only the text runs between objects."""
    if p.tag != W + "p" or (p.find(M + "oMath") is not None and _is_standalone_equation_paragraph(p)):
        return None
    groups = [[]]
    objects = []
    counts = {}
    children = iter(p)
    for child in children:
        if child.tag == W + "pPr":
            continue
        if child.tag == M + "oMath":
            kind, visible = "公式", format_math_element(child)
        elif child.tag in (W + "hyperlink", W + "fldSimple"):
            kind = "超链接" if child.tag == W + "hyperlink" else field_kind(child.get(W + "instr", ""))
            if not kind or any(n.tag in (W + "drawing", W + "object") for n in child.iter()):
                return None
            visible = extract_inline_text(child, {}, {})
        elif child.tag == W + "r":
            parts = [n for n in child if n.tag not in (W + "rPr", W + "lastRenderedPageBreak")]
            if all(n.tag == W + "t" for n in parts):
                groups[-1].extend(parts)
                continue
            if len(parts) != 1 or parts[0].tag != W + "fldChar" or parts[0].get(W + "fldCharType") != "begin":
                return None
            # Word may split a REF instruction and its displayed result across many runs.
            instruction, result = [], []
            separated = False
            for run in children:
                if run.tag != W + "r":
                    return None
                fields = [n for n in run if n.tag not in (W + "rPr", W + "lastRenderedPageBreak")]
                if len(fields) == 1 and fields[0].tag == W + "fldChar":
                    boundary = fields[0].get(W + "fldCharType")
                    if boundary == "end" and separated:
                        break
                    if boundary != "separate" or separated:
                        return None
                    separated = True
                elif not separated and all(n.tag == W + "instrText" for n in fields):
                    instruction.extend(n.text or "" for n in fields)
                elif separated and all(n.tag == W + "t" for n in fields):
                    result.extend(n.text or "" for n in fields)
                else:
                    return None
            else:
                return None
            kind, visible = field_kind("".join(instruction)), "".join(result)
            if not kind:
                return None
        else:
            return None
        counts[kind] = counts.get(kind, 0) + 1
        objects.append((f"【{kind}{counts[kind]}】", visible, child))
        groups.append([])
    return (groups, objects) if any(groups) else None


def rewrite_spans(p: etree._Element, text: str) -> list | None:
    segments = editable_segments(p)
    if segments is None or PROTECTED_MARKER.search(text):
        return None
    groups, objects = segments
    spans = []
    offset = 0
    for nodes, (marker, visible, _) in zip(groups, objects):
        offset += sum(len(n.text or "") for n in nodes)
        if not text.startswith(visible, offset):
            return None
        spans.append({"marker": marker, "start": offset, "end": offset + len(visible)})
        offset += len(visible)
    return spans


def replace_paragraph(p: etree._Element, text: str) -> str:
    segments = editable_segments(p)
    if segments is None:
        raise ValueError("此段包含无法直接重写的结构。")
    groups, objects = segments
    # Existing v1.4.0 panels send formula-only edits with expanded math tokens.
    if objects and not PROTECTED_MARKER.search(text) and all(node.tag == M + "oMath" for _, _, node in objects):
        legacy = re.split(r"(⟨(?:M:[^⟩]*|公式)⟩)", text)
        if legacy[1::2] == [visible for _, visible, _ in objects]:
            legacy[1::2] = [marker for marker, _, _ in objects]
            text = "".join(legacy)
    pieces = PROTECTED_MARKER.split(text)
    if pieces[1::2] != [marker for marker, _, _ in objects]:
        raise ValueError("请按原顺序保留所有公式、交叉引用和超链接标记。")
    pieces[1::2] = [visible for _, visible, _ in objects]
    for idx, (nodes, replacement) in enumerate(zip(groups, pieces[::2])):
        if not nodes:
            if not replacement:
                continue
            # Adjacent protected objects have no text run to receive a new phrase.
            run = etree.Element(W + "r")
            if idx < len(objects):
                objects[idx][2].addprevious(run)
            else:
                p.append(run)
            nodes.append(etree.SubElement(run, W + "t"))
        original = "".join(n.text or "" for n in nodes)
        if original == replacement:
            continue
        # Keep unchanged characters in their own runs. New text inherits the replaced
        # run, or the preceding run for an insertion at a formatting boundary.
        owners = [idx for idx, n in enumerate(nodes) for _ in n.text or ""]
        values = [""] * len(nodes)
        for op, a, b, c, d in difflib.SequenceMatcher(None, original, replacement, autojunk=False).get_opcodes():
            if op == "equal":
                for i in range(a, b):
                    values[owners[i]] += original[i]
            elif op != "delete":
                index = a if op == "replace" else max(0, a - 1)
                values[owners[index] if owners else 0] += replacement[c:d]
        for node, value in zip(nodes, values):
            if value != (node.text or ""):
                node.text = value
                if value.strip() != value:
                    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return "".join(pieces)


def parse_docx_blocks(docx_path: Path) -> tuple[list[dict[str, Any]], dict[str, str]]:
    """Parse direct <w:body> children (excluding <w:sectPr>) into structured blocks."""
    blocks: list[dict[str, Any]] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        heading_styles = load_heading_styles(zf)
        rels = load_rels(zf)
        media_hashes = collect_media_hashes(zf)
        doc_xml = zf.read("word/document.xml")
    root = etree.fromstring(doc_xml)
    body = root.find(f"{W}body")
    if body is None:
        return blocks, media_hashes

    heading_stack: list[str] = ["", "", ""]
    last_non_empty_text = ""

    for body_idx, child in enumerate(body):
        if child.tag == f"{W}sectPr":
            continue
        if child.tag == f"{W}p":
            styles = []
            text = extract_inline_text(child, rels, media_hashes, styles)
            spans = rewrite_spans(child, text)
            lvl = detect_heading_level(child, text, heading_styles)
            if lvl is not None:
                heading_stack[lvl - 1] = text.strip()
                for k in range(lvl, 3):
                    heading_stack[k] = ""
            section = " > ".join(h for h in heading_stack if h) or "文档开头"
            xml_hash = canonical_element_hash(child, rels, media_hashes)
            blocks.append(
                {
                    "body_idx": body_idx,
                    "tag": "p",
                    "text": text,
                    "styles": styles,
                    "editable": spans is not None,
                    "rewrite_spans": spans,
                    "paragraph_format": paragraph_format(child),
                    "rows": None,
                    "table_title": "",
                    "section": section,
                    "heading_level": lvl,
                    "xml_hash": xml_hash,
                    "has_complex_refs": has_complex_refs(child),
                    "rids": sorted(collect_rids(child)),
                    "bookmarks": sorted(collect_bookmark_names(child)),
                    "media_refs": collect_referenced_media(child, rels, media_hashes),
                }
            )
            if text.strip():
                last_non_empty_text = text.strip()
        elif child.tag == f"{W}tbl":
            rows, rich_rows, has_vmerge = parse_table_structure(child, rels, media_hashes)
            flat_text = "\n".join(" | ".join(r) for r in rows)
            tentative_title = last_non_empty_text if CAPTION_RE.match(last_non_empty_text) else ""
            is_layout_grid = detect_layout_grid_table(child, flat_text, tentative_title)
            table_title = "" if is_layout_grid else tentative_title
            section = " > ".join(h for h in heading_stack if h) or "文档开头"
            xml_hash = canonical_element_hash(child, rels, media_hashes)
            blocks.append(
                {
                    "body_idx": body_idx,
                    "tag": "tbl",
                    "text": flat_text,
                    "rows": rows,
                    "rich_rows": rich_rows,
                    "is_layout_grid": is_layout_grid,
                    "has_vmerge": has_vmerge,
                    "table_title": table_title,
                    "section": section,
                    "heading_level": None,
                    "xml_hash": xml_hash,
                    "has_complex_refs": has_complex_refs(child),
                    "rids": sorted(collect_rids(child)),
                    "bookmarks": sorted(collect_bookmark_names(child)),
                    "media_refs": collect_referenced_media(child, rels, media_hashes),
                }
            )
            last_non_empty_text = ""
        else:
            local = etree.QName(child.tag).localname
            text = extract_inline_text(child, rels, media_hashes)
            section = " > ".join(h for h in heading_stack if h) or "文档开头"
            xml_hash = canonical_element_hash(child, rels, media_hashes)
            blocks.append(
                {
                    "body_idx": body_idx,
                    "tag": local,
                    "text": text,
                    "rows": None,
                    "table_title": "",
                    "section": section,
                    "heading_level": None,
                    "xml_hash": xml_hash,
                    "has_complex_refs": has_complex_refs(child),
                    "rids": sorted(collect_rids(child)),
                    "bookmarks": sorted(collect_bookmark_names(child)),
                    "media_refs": collect_referenced_media(child, rels, media_hashes),
                }
            )
    return blocks, media_hashes


def tokenize(text: str) -> list[str]:
    if not text:
        return []
    return TOKEN_RE.findall(text)


def paragraph_format(p: etree._Element) -> dict[str, str]:
    props = p.find(W + "pPr")
    result = {}
    if props is not None:
        for name in ("pStyle", "jc", "spacing", "ind"):
            prop = props.find(W + name)
            if prop is not None:
                for key, value in prop.items():
                    result[name + "." + etree.QName(key).localname] = value
    return result


def style_map(text: str, ranges: list) -> list:
    chars = [None] * len(text)
    for start, end, style in ranges:
        chars[start:end] = [style] * (end - start)
    return chars


def compute_inline_diff(old_text: str, new_text: str, old_styles=(), new_styles=()) -> list[dict[str, Any]]:
    old_toks = tokenize(old_text)
    new_toks = tokenize(new_text)
    sm = difflib.SequenceMatcher(None, old_toks, new_toks, autojunk=False)
    ops = []
    before = style_map(old_text, old_styles)
    after = style_map(new_text, new_styles)
    old_pos = new_pos = 0

    def push(op: str, text: str) -> None:
        nonlocal old_pos, new_pos
        if not old_styles and not new_styles:
            if text:
                ops.append({"op": op, "text": text})
            return
        start = 0
        for index in range(len(text)):
            left = before[old_pos] if op != "insert" else None
            right = after[new_pos] if op != "delete" else None
            old_pos += op != "insert"
            new_pos += op != "delete"
            if not ops or ops[-1]["op"] != op or ops[-1].get("before") != left or ops[-1].get("after") != right:
                if index:
                    ops[-1]["text"] += text[start:index]
                start = index
                item = {"op": op, "text": ""}
                if left:
                    item["before"] = left
                if right:
                    item["after"] = right
                ops.append(item)
        if text:
            ops[-1]["text"] += text[start:]

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            push("equal", "".join(old_toks[i1:i2]))
        elif tag == "delete":
            push("delete", "".join(old_toks[i1:i2]))
        elif tag == "insert":
            push("insert", "".join(new_toks[j1:j2]))
        elif tag == "replace":
            push("delete", "".join(old_toks[i1:i2]))
            push("insert", "".join(new_toks[j1:j2]))
    return ops


def parse_table_structure(
    tbl_el: etree._Element,
    rels: dict[str, str],
    media_hashes: dict[str, str],
) -> tuple[list[list[str]], list[dict[str, Any]], bool]:
    """Parse Word table rows preserving gridSpan (colspan), vMerge (rowspan), and header metadata."""
    plain_rows: list[list[str]] = []
    rich_rows: list[dict[str, Any]] = []
    active_vmerge: dict[int, dict[str, Any]] = {}
    has_vmerge = False

    for row_idx, tr in enumerate(tbl_el.findall(f"{W}tr")):
        is_header = (row_idx == 0) or (tr.find(f"{W}trPr/{W}tblHeader") is not None)
        plain_cells: list[str] = []
        rich_cells: list[dict[str, Any]] = []
        grid_col = 0

        for tc in tr.findall(f"{W}tc"):
            tc_pr = tc.find(f"{W}tcPr")
            colspan = 1
            if tc_pr is not None:
                gs = tc_pr.find(f"{W}gridSpan")
                if gs is not None:
                    raw_val = gs.get(f"{W}val")
                    if raw_val and raw_val.isdigit():
                        colspan = max(1, int(raw_val))

            vmerge_el = tc_pr.find(f"{W}vMerge") if tc_pr is not None else None
            cell_text = ""
            cell_styles = []
            for p in tc.findall(W + "p"):
                spans = []
                line = extract_inline_text(p, rels, media_hashes, spans)
                if not line.strip():
                    continue
                if cell_text:
                    cell_text += "\n"
                offset = len(cell_text)
                cell_text += line.strip()
                shift = offset - (len(line) - len(line.lstrip()))
                for start, end, style in spans:
                    a, b = max(offset, shift + start), min(len(cell_text), shift + end)
                    if a < b:
                        cell_styles.append((a, b, style))

            vmerge_continue = False
            if vmerge_el is not None:
                has_vmerge = True
                vm_val = vmerge_el.get(f"{W}val", "")
                if vm_val == "restart":
                    cell_obj: dict[str, Any] = {
                        "col_idx": grid_col,
                        "colspan": colspan,
                        "rowspan": 1,
                        "vmerge_continue": False,
                        "text": cell_text,
                    }
                    for c in range(grid_col, grid_col + colspan):
                        active_vmerge[c] = cell_obj
                else:
                    vmerge_continue = True
                    origin = active_vmerge.get(grid_col)
                    if origin is not None:
                        origin["rowspan"] = int(origin.get("rowspan", 1)) + 1
                    cell_obj = {
                        "col_idx": grid_col,
                        "colspan": colspan,
                        "rowspan": 1,
                        "vmerge_continue": True,
                        "text": cell_text,
                    }
            else:
                for c in range(grid_col, grid_col + colspan):
                    active_vmerge.pop(c, None)
                cell_obj = {
                    "col_idx": grid_col,
                    "colspan": colspan,
                    "rowspan": 1,
                    "vmerge_continue": False,
                    "text": cell_text,
                }

            cell_obj["styles"] = cell_styles
            plain_cells.append(cell_text)
            rich_cells.append(cell_obj)
            grid_col += colspan

        plain_rows.append(plain_cells)
        rich_rows.append({"is_header": is_header, "cells": rich_cells})

    return plain_rows, rich_rows, has_vmerge


def detect_layout_grid_table(tbl_el: etree._Element, flat_text: str, table_title: str) -> bool:
    if "⟨IMG:" not in flat_text:
        return False
    borders = tbl_el.find(f"{W}tblPr/{W}tblBorders")
    if borders is not None:
        side_vals = [
            child.get(f"{W}val", "")
            for child in borders
            if etree.QName(child.tag).localname in ("top", "bottom", "left", "right", "insideH", "insideV")
        ]
        if side_vals and all(v in ("none", "nil", "") for v in side_vals):
            return True
    if not table_title:
        return True
    return False


def _rich_row_key(row_obj: dict[str, Any]) -> tuple:
    return tuple((c["text"], json.dumps(c.get("styles", []), sort_keys=True)) for c in row_obj["cells"])


def compute_table_diff(
    old_rich_rows: list[dict[str, Any]],
    new_rich_rows: list[dict[str, Any]],
    is_layout_grid: bool = False,
    has_vmerge: bool = False,
) -> dict[str, Any]:
    old_keys = [_rich_row_key(r) for r in old_rich_rows]
    new_keys = [_rich_row_key(r) for r in new_rich_rows]
    sm = difflib.SequenceMatcher(None, old_keys, new_keys, autojunk=False)
    all_rows: list[dict[str, Any]] = []
    changed_rows: list[dict[str, Any]] = []

    def make_single_side_cells(src_cells: list[dict[str, Any]], kind: str) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for c in src_cells:
            txt = c.get("text", "")
            old_t = txt if kind in ("equal", "delete") else ""
            new_t = txt if kind in ("equal", "insert") else ""
            changed = kind != "equal"
            styles = c.get("styles", [])
            ops = compute_inline_diff(old_t, new_t, styles if old_t else [], styles if new_t else [])
            out.append(
                {
                    "col_idx": c.get("col_idx", 0),
                    "colspan": c.get("colspan", 1),
                    "rowspan": c.get("rowspan", 1),
                    "vmerge_continue": bool(c.get("vmerge_continue", False)),
                    "old_text": old_t,
                    "new_text": new_t,
                    "changed": changed,
                    "inline_ops": ops,
                }
            )
        return out

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for offset in range(i2 - i1):
                o_row = old_rich_rows[i1 + offset]
                n_row = new_rich_rows[j1 + offset]
                all_rows.append(
                    {
                        "row_idx": j1 + offset,
                        "old_row_idx": i1 + offset,
                        "new_row_idx": j1 + offset,
                        "kind": "equal",
                        "is_header": bool(n_row.get("is_header") or o_row.get("is_header")),
                        "cells": make_single_side_cells(n_row.get("cells", []), "equal"),
                    }
                )
        elif tag == "delete":
            for r_idx in range(i1, i2):
                o_row = old_rich_rows[r_idx]
                entry = {
                    "row_idx": r_idx,
                    "old_row_idx": r_idx,
                    "new_row_idx": None,
                    "kind": "delete",
                    "is_header": bool(o_row.get("is_header")),
                    "cells": make_single_side_cells(o_row.get("cells", []), "delete"),
                }
                all_rows.append(entry)
                changed_rows.append(entry)
        elif tag == "insert":
            for r_idx in range(j1, j2):
                n_row = new_rich_rows[r_idx]
                entry = {
                    "row_idx": r_idx,
                    "old_row_idx": None,
                    "new_row_idx": r_idx,
                    "kind": "insert",
                    "is_header": bool(n_row.get("is_header")),
                    "cells": make_single_side_cells(n_row.get("cells", []), "insert"),
                }
                all_rows.append(entry)
                changed_rows.append(entry)
        elif tag == "replace":
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                o_row = old_rich_rows[i1 + k]
                n_row = new_rich_rows[j1 + k]
                o_cells = o_row.get("cells", [])
                n_cells = n_row.get("cells", [])
                max_len = max(len(o_cells), len(n_cells))
                cells: list[dict[str, Any]] = []
                for idx in range(max_len):
                    oc = o_cells[idx] if idx < len(o_cells) else None
                    nc = n_cells[idx] if idx < len(n_cells) else None
                    ov = oc.get("text", "") if oc else ""
                    nv = nc.get("text", "") if nc else ""
                    old_styles = (oc or {}).get("styles", [])
                    new_styles = (nc or {}).get("styles", [])
                    changed = ov != nv or old_styles != new_styles
                    base_c = nc or oc or {}
                    cells.append(
                        {
                            "col_idx": base_c.get("col_idx", idx),
                            "colspan": base_c.get("colspan", 1),
                            "rowspan": base_c.get("rowspan", 1),
                            "vmerge_continue": bool(base_c.get("vmerge_continue", False)),
                            "old_text": ov,
                            "new_text": nv,
                            "changed": changed,
                            "inline_ops": compute_inline_diff(ov, nv, old_styles, new_styles),
                        }
                    )
                entry = {
                    "row_idx": j1 + k,
                    "old_row_idx": i1 + k,
                    "new_row_idx": j1 + k,
                    "kind": "modify",
                    "is_header": bool(n_row.get("is_header") or o_row.get("is_header")),
                    "cells": cells,
                }
                all_rows.append(entry)
                changed_rows.append(entry)
            for r_idx in range(i1 + pair_count, i2):
                o_row = old_rich_rows[r_idx]
                entry = {
                    "row_idx": r_idx,
                    "old_row_idx": r_idx,
                    "new_row_idx": None,
                    "kind": "delete",
                    "is_header": bool(o_row.get("is_header")),
                    "cells": make_single_side_cells(o_row.get("cells", []), "delete"),
                }
                all_rows.append(entry)
                changed_rows.append(entry)
            for r_idx in range(j1 + pair_count, j2):
                n_row = new_rich_rows[r_idx]
                entry = {
                    "row_idx": r_idx,
                    "old_row_idx": None,
                    "new_row_idx": r_idx,
                    "kind": "insert",
                    "is_header": bool(n_row.get("is_header")),
                    "cells": make_single_side_cells(n_row.get("cells", []), "insert"),
                }
                all_rows.append(entry)
                changed_rows.append(entry)

    return {
        "schema": "v2",
        "is_layout_grid": bool(is_layout_grid),
        "has_vmerge": bool(has_vmerge),
        "old_row_count": len(old_rich_rows),
        "new_row_count": len(new_rich_rows),
        "rows": all_rows,
        "changed_rows": changed_rows,
    }


def make_anchor_key(section: str, kind: str, old_text: str, base_range: list[int]) -> str:
    payload = f"{section}||{kind}||{old_text[:200]}||{base_range[0]}-{base_range[1]}"
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()[:16]


def join_blocks_text(blocks: list[dict[str, Any]]) -> str:
    return "\n".join(b["text"] for b in blocks)


def combined_xml_hash(blocks: list[dict[str, Any]]) -> str:
    if not blocks:
        return sha256_bytes(b"__empty__")
    h = hashlib.sha256()
    for b in blocks:
        h.update(b["tag"].encode("utf-8"))
        h.update(b":")
        h.update(b["xml_hash"].encode("utf-8"))
        h.update(b"\n")
    return h.hexdigest()


def context_text(blocks: list[dict[str, Any]], start_idx: int, direction: int) -> str:
    idx = start_idx + direction
    while 0 <= idx < len(blocks):
        txt = blocks[idx]["text"].strip()
        if txt:
            return txt[:300]
        idx += direction
    return ""


def slice_to_body_range(blocks: list[dict[str, Any]], i1: int, i2: int) -> list[int]:
    if i1 >= i2:
        if i1 < len(blocks):
            pos = blocks[i1]["body_idx"]
            return [pos, pos]
        if blocks:
            pos = blocks[-1]["body_idx"] + 1
            return [pos, pos]
        return [0, 0]
    return [blocks[i1]["body_idx"], blocks[i2 - 1]["body_idx"] + 1]


def build_raw_hunks(base_blocks: list[dict[str, Any]], cand_blocks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    base_keys = [(b["tag"], b["text"]) for b in base_blocks]
    cand_keys = [(b["tag"], b["text"]) for b in cand_blocks]
    sm = difflib.SequenceMatcher(None, base_keys, cand_keys, autojunk=False)
    raw: list[dict[str, Any]] = []

    def append_hunk(kind: str, i1: int, i2: int, j1: int, j2: int) -> None:
        b_slice = base_blocks[i1:i2]
        c_slice = cand_blocks[j1:j2]
        primary = c_slice[0] if c_slice else (b_slice[0] if b_slice else None)
        section = primary["section"] if primary else "文档开头"
        old_text = join_blocks_text(b_slice)
        new_text = join_blocks_text(c_slice)
        is_single_tbl = len(b_slice) == 1 and len(c_slice) == 1 and b_slice[0]["tag"] == "tbl" and c_slice[0]["tag"] == "tbl"
        is_tbl_insert = len(b_slice) == 0 and len(c_slice) == 1 and c_slice[0]["tag"] == "tbl"
        is_tbl_delete = len(b_slice) == 1 and len(c_slice) == 0 and b_slice[0]["tag"] == "tbl"
        table_diff = None
        table_title = ""
        if is_single_tbl:
            kind = "table_modify" if kind == "modify" else kind
            table_diff = compute_table_diff(
                b_slice[0].get("rich_rows") or [],
                c_slice[0].get("rich_rows") or [],
                is_layout_grid=bool(c_slice[0].get("is_layout_grid") or b_slice[0].get("is_layout_grid")),
                has_vmerge=bool(c_slice[0].get("has_vmerge") or b_slice[0].get("has_vmerge")),
            )
            table_title = c_slice[0]["table_title"] or b_slice[0]["table_title"]
        elif is_tbl_insert:
            kind = "table_insert"
            table_diff = compute_table_diff(
                [],
                c_slice[0].get("rich_rows") or [],
                is_layout_grid=bool(c_slice[0].get("is_layout_grid")),
                has_vmerge=bool(c_slice[0].get("has_vmerge")),
            )
            table_title = c_slice[0]["table_title"]
        elif is_tbl_delete:
            kind = "table_delete"
            table_diff = compute_table_diff(
                b_slice[0].get("rich_rows") or [],
                [],
                is_layout_grid=bool(b_slice[0].get("is_layout_grid")),
                has_vmerge=bool(b_slice[0].get("has_vmerge")),
            )
            table_title = b_slice[0]["table_title"]
        base_range = slice_to_body_range(base_blocks, i1, i2)
        cand_range = slice_to_body_range(cand_blocks, j1, j2)
        # Collect complexity metadata for safe revert check
        base_rids = sorted({r for b in b_slice for r in b["rids"]})
        cand_rids = sorted({r for b in c_slice for r in b["rids"]})
        base_bms = sorted({r for b in b_slice for r in b["bookmarks"]})
        cand_bms = sorted({r for b in c_slice for r in b["bookmarks"]})
        base_media = sorted({r for b in b_slice for r in b["media_refs"]})
        cand_media = sorted({r for b in c_slice for r in b["media_refs"]})
        complex_cross_part = (
            base_rids != cand_rids
            or base_bms != cand_bms
            or base_media != cand_media
        )
        before = b_slice[0] if len(b_slice) == 1 else {}
        after = c_slice[0] if len(c_slice) == 1 else {}
        raw.append(
            {
                "kind": kind,
                "section": section,
                "table_title": table_title,
                "base_block_range": [i1, i2],
                "cand_block_range": [j1, j2],
                "base_range": base_range,
                "cand_range": cand_range,
                "old_text": old_text,
                "new_text": new_text,
                "base_xml_hash": combined_xml_hash(b_slice),
                "cand_xml_hash": combined_xml_hash(c_slice),
                "inline_ops": compute_inline_diff(old_text, new_text, before.get("styles", []), after.get("styles", [])),
                "editable": bool(after.get("editable") and len(b_slice) <= 1 and before.get("tag", "p") == "p"),
                "rewrite_spans": after.get("rewrite_spans"),
                "old_paragraph_format": before.get("paragraph_format", {}),
                "new_paragraph_format": after.get("paragraph_format", {}),
                "table_diff": table_diff,
                "context_before": context_text(cand_blocks if c_slice else base_blocks, j1 if c_slice else i1, -1),
                "context_after": context_text(cand_blocks if c_slice else base_blocks, (j2 - 1) if c_slice else (i2 - 1), 1),
                "has_complex_refs": any(b["has_complex_refs"] for b in b_slice + c_slice),
                "complex_cross_part": bool(complex_cross_part),
                "anchor_key": make_anchor_key(section, kind, old_text, base_range),
            }
        )

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for offset in range(i2 - i1):
                b = base_blocks[i1 + offset]
                c = cand_blocks[j1 + offset]
                if b["xml_hash"] != c["xml_hash"]:
                    append_hunk("format_or_media", i1 + offset, i1 + offset + 1, j1 + offset, j1 + offset + 1)
        elif tag == "insert":
            for j in range(j1, j2):
                append_hunk("insert", i1, i1, j, j + 1)
        elif tag == "delete":
            for i in range(i1, i2):
                append_hunk("delete", i, i + 1, j1, j1)
        elif tag == "replace":
            b_len = i2 - i1
            c_len = j2 - j1
            if b_len == c_len and all(
                base_blocks[i1 + k]["tag"] == cand_blocks[j1 + k]["tag"] for k in range(b_len)
            ):
                for k in range(b_len):
                    append_hunk("modify", i1 + k, i1 + k + 1, j1 + k, j1 + k + 1)
            elif b_len == 1 and c_len >= 2:
                b0 = base_blocks[i1]
                best_j = max(
                    range(j1, j2),
                    key=lambda j: (
                        cand_blocks[j]["tag"] == b0["tag"],
                        difflib.SequenceMatcher(None, b0["text"], cand_blocks[j]["text"]).ratio(),
                    ),
                )
                best_ratio = difflib.SequenceMatcher(None, b0["text"], cand_blocks[best_j]["text"]).ratio()
                if cand_blocks[best_j]["tag"] == b0["tag"] and best_ratio >= 0.35:
                    for j in range(j1, best_j):
                        append_hunk("insert", i1, i1, j, j + 1)
                    append_hunk("modify", i1, i1 + 1, best_j, best_j + 1)
                    for j in range(best_j + 1, j2):
                        append_hunk("insert", i2, i2, j, j + 1)
                else:
                    append_hunk("modify", i1, i2, j1, j2)
            elif b_len >= 2 and c_len == 1:
                c0 = cand_blocks[j1]
                best_i = max(
                    range(i1, i2),
                    key=lambda i: (
                        base_blocks[i]["tag"] == c0["tag"],
                        difflib.SequenceMatcher(None, base_blocks[i]["text"], c0["text"]).ratio(),
                    ),
                )
                best_ratio = difflib.SequenceMatcher(None, base_blocks[best_i]["text"], c0["text"]).ratio()
                if base_blocks[best_i]["tag"] == c0["tag"] and best_ratio >= 0.35:
                    for i in range(i1, best_i):
                        append_hunk("delete", i, i + 1, j1, j1)
                    append_hunk("modify", best_i, best_i + 1, j1, j1 + 1)
                    for i in range(best_i + 1, i2):
                        append_hunk("delete", i, i + 1, j2, j2)
                else:
                    append_hunk("modify", i1, i2, j1, j2)
            else:
                append_hunk("modify", i1, i2, j1, j2)
    return raw


def parse_reasons_arg(reasons_json: str | None) -> list[dict[str, Any]]:
    if not reasons_json:
        return []
    candidate_path = Path(reasons_json)
    raw_text = candidate_path.read_text(encoding="utf-8") if candidate_path.exists() and candidate_path.is_file() else reasons_json
    parsed = json.loads(raw_text)
    if isinstance(parsed, list):
        return [item for item in parsed if isinstance(item, dict)]
    if isinstance(parsed, dict):
        if "reasons" in parsed and isinstance(parsed["reasons"], list):
            return [item for item in parsed["reasons"] if isinstance(item, dict)]
        # Map of hunk_id -> reason
        return [{"hunk_id": k, "reason": str(v)} for k, v in parsed.items()]
    return []


def next_hunk_number(existing_ids: set[str]) -> int:
    max_num = 0
    for hid in existing_ids:
        m = re.match(r"^H-(\d+)$", hid)
        if m:
            max_num = max(max_num, int(m.group(1)))
    return max_num + 1


def compute_counts(hunks: list[dict[str, Any]]) -> dict[str, int]:
    counts = {"total": len(hunks), "pending": 0, "approved": 0, "rejected": 0, "reverted": 0}
    for h in hunks:
        st = h.get("status", "pending")
        if st in counts:
            counts[st] += 1
    return counts


def match_previous_hunk(raw: dict[str, Any], prev_hunks: list[dict[str, Any]], used_ids: set[str]) -> dict[str, Any] | None:
    # 1. Exact anchor_key match
    for ph in prev_hunks:
        if ph["id"] in used_ids:
            continue
        if ph.get("anchor_key") == raw["anchor_key"]:
            return ph
    # 2. Same kind + base_range + old_text
    for ph in prev_hunks:
        if ph["id"] in used_ids:
            continue
        if (
            ph.get("kind") == raw["kind"]
            and ph.get("base_range") == raw["base_range"]
            and ph.get("old_text") == raw["old_text"]
        ):
            return ph
    # 3. Fallback for inserted blocks at same base_range with high similarity
    if raw["kind"] == "insert":
        best_ph = None
        best_ratio = 0.5
        for ph in prev_hunks:
            if ph["id"] in used_ids or ph.get("kind") != "insert":
                continue
            if ph.get("base_range") == raw["base_range"]:
                ratio = difflib.SequenceMatcher(None, ph.get("new_text", ""), raw["new_text"]).ratio()
                if ratio >= best_ratio:
                    best_ratio = ratio
                    best_ph = ph
        if best_ph is not None:
            return best_ph
    # 4. Exact cand_xml_hash match (handles pure shifted indices)
    for ph in prev_hunks:
        if ph["id"] in used_ids:
            continue
        if ph.get("cand_xml_hash") == raw["cand_xml_hash"] and ph.get("old_text") == raw["old_text"]:
            return ph
    # 5. Format-migration safe fallback: match by kind + base_xml_hash + base_range
    for ph in prev_hunks:
        if ph["id"] in used_ids:
            continue
        if (
            ph.get("kind") == raw["kind"]
            and ph.get("base_xml_hash") == raw["base_xml_hash"]
            and ph.get("base_range") == raw["base_range"]
        ):
            return ph
    return None


def upgrade_session_math_if_needed(session: dict[str, Any], session_file: Path) -> bool:
    """Losslessly upgrade legacy session formats to latest LaTeX + rich table/image schema."""
    if (
        session.get("math_format") == MATH_FORMAT_VERSION
        and session.get("render_format") == RENDER_FORMAT_VERSION
    ):
        return False
    if int(session.get("round", 0)) < 1:
        session["math_format"] = MATH_FORMAT_VERSION
        session["render_format"] = RENDER_FORMAT_VERSION
        if session.get("status") != "finalized":
            atomic_write_json(session_file, session)
        return True

    base_path = Path(session.get("base_path", ""))
    candidate_path = Path(session.get("candidate_path", ""))
    if not base_path.exists() or not candidate_path.exists():
        return False

    base_blocks, _ = parse_docx_blocks(base_path)
    cand_blocks, _ = parse_docx_blocks(candidate_path)
    raw_hunks = build_raw_hunks(base_blocks, cand_blocks)

    prev_hunks: list[dict[str, Any]] = session.get("hunks", [])
    used_raw_idxs: set[int] = set()
    refresh_fields = (
        "kind",
        "old_text",
        "new_text",
        "inline_ops",
        "editable",
        "rewrite_spans",
        "old_paragraph_format",
        "new_paragraph_format",
        "table_diff",
        "context_before",
        "context_after",
        "anchor_key",
        "table_title",
    )

    for ph in prev_hunks:
        matched_idx: int | None = None
        # 1. Exact (base_xml_hash, cand_xml_hash)
        for idx, raw in enumerate(raw_hunks):
            if idx in used_raw_idxs:
                continue
            if (
                raw.get("base_xml_hash") == ph.get("base_xml_hash")
                and raw.get("cand_xml_hash") == ph.get("cand_xml_hash")
            ):
                matched_idx = idx
                break
        # 2. Same (kind, base_range, cand_range)
        if matched_idx is None:
            for idx, raw in enumerate(raw_hunks):
                if idx in used_raw_idxs:
                    continue
                if (
                    raw.get("kind") == ph.get("kind")
                    and raw.get("base_range") == ph.get("base_range")
                    and raw.get("cand_range") == ph.get("cand_range")
                ):
                    matched_idx = idx
                    break
        # 3. Same (base_range, cand_range) (allows table_insert/table_delete kind upgrades)
        if matched_idx is None:
            for idx, raw in enumerate(raw_hunks):
                if idx in used_raw_idxs:
                    continue
                if (
                    raw.get("base_range") == ph.get("base_range")
                    and raw.get("cand_range") == ph.get("cand_range")
                ):
                    matched_idx = idx
                    break
        # 4. Same (kind, base_xml_hash)
        if matched_idx is None:
            for idx, raw in enumerate(raw_hunks):
                if idx in used_raw_idxs:
                    continue
                if raw.get("kind") == ph.get("kind") and raw.get("base_xml_hash") == ph.get("base_xml_hash"):
                    matched_idx = idx
                    break
        if matched_idx is not None:
            used_raw_idxs.add(matched_idx)
            raw = raw_hunks[matched_idx]
            for field in refresh_fields:
                if field in raw:
                    ph[field] = raw[field]

    session["math_format"] = MATH_FORMAT_VERSION
    session["render_format"] = RENDER_FORMAT_VERSION
    if session.get("status") != "finalized":
        atomic_write_json(session_file, session)
    return True


def cmd_prepare(args: argparse.Namespace) -> None:
    docx_path = Path(args.docx).expanduser().resolve()
    if not docx_path.exists():
        emit({"ok": False, "error": "DOCX_NOT_FOUND", "message": f"找不到文件: {docx_path}"}, exit_code=1)

    if args.session_root:
        session_root = Path(args.session_root).expanduser().resolve()
    else:
        rev_dir = docx_path.parent / "修订稿"
        session_root = (rev_dir / ".review_sessions") if rev_dir.exists() else (docx_path.parent / ".review_sessions")

    if args.session_id:
        session_id = args.session_id
    else:
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        session_id = f"review_{stamp}_{secrets.token_hex(2)}"

    session_dir = session_root / session_id
    rounds_dir = session_dir / "rounds"
    rounds_dir.mkdir(parents=True, exist_ok=True)

    base_path = session_dir / "base.docx"
    candidate_path = session_dir / "candidate.docx"
    shutil.copy2(docx_path, base_path)
    shutil.copy2(docx_path, candidate_path)
    base_sha = sha256_file(docx_path)
    ts = now_iso()

    session = {
        "version": 1,
        "session_id": session_id,
        "title": args.title or f"{docx_path.stem} 修订审阅",
        "docx_path": str(docx_path),
        "session_dir": str(session_dir),
        "base_path": str(base_path),
        "candidate_path": str(candidate_path),
        "base_sha256": base_sha,
        "status": "draft",
        "round": 0,
        "math_format": MATH_FORMAT_VERSION,
        "render_format": RENDER_FORMAT_VERSION,
        "created_at": ts,
        "updated_at": ts,
        "round_summary": "",
        "hunks": [],
        "reverted_archive": [],
        "rounds": [],
    }
    atomic_write_json(session_dir / "session.json", session)
    emit({"ok": True, "session": session})


def previous_diff(previous: dict, current: dict, *, keep_baseline: bool = False) -> list:
    def ranges(ops, old=False):
        spans = []
        pos = 0
        for op in ops:
            if op["op"] == ("insert" if old else "delete"):
                continue
            end = pos + len(op["text"])
            style = op.get("before" if old else "after")
            if style:
                spans.append((pos, end, style))
            pos = end
        return spans

    text = previous["prev_round_text"] if keep_baseline else previous["new_text"]
    ops = previous["round_inline_ops"] if keep_baseline else previous["inline_ops"]
    return compute_inline_diff(text, current["new_text"], ranges(ops, keep_baseline), ranges(current["inline_ops"]))



def cmd_sync(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    if not session_file.exists():
        emit({"ok": False, "error": "SESSION_NOT_FOUND", "message": f"找不到会话: {session_file}"}, exit_code=1)

    session = load_json(session_file)
    upgrade_session_math_if_needed(session, session_file)
    base_path = Path(session["base_path"])
    candidate_path = Path(session["candidate_path"])
    if not base_path.exists() or not candidate_path.exists():
        emit({"ok": False, "error": "DOCX_MISSING", "message": "base.docx 或 candidate.docx 不存在"}, exit_code=1)

    base_blocks, _ = parse_docx_blocks(base_path)
    cand_blocks, _ = parse_docx_blocks(candidate_path)
    raw_hunks = build_raw_hunks(base_blocks, cand_blocks)

    prev_hunks: list[dict[str, Any]] = session.get("hunks", [])
    reverted_archive: list[dict[str, Any]] = list(session.get("reverted_archive", []))
    prev_round = int(session.get("round", 0))
    new_round = prev_round + 1

    # Match raw hunks against previous hunks
    used_prev_ids: set[str] = set()
    matched_pairs: list[tuple[dict[str, Any], dict[str, Any] | None]] = []
    for raw in raw_hunks:
        ph = match_previous_hunk(raw, prev_hunks, used_prev_ids)
        if ph is not None:
            used_prev_ids.add(ph["id"])
        matched_pairs.append((raw, ph))

    # Approved-hunk Lock Guard
    if prev_round >= 1 and not args.allow_approved_override:
        violations: list[dict[str, Any]] = []
        matched_by_prev_id = {ph["id"]: raw for raw, ph in matched_pairs if ph is not None}
        for ph in prev_hunks:
            if ph.get("status") != "approved":
                continue
            expected_hash = ph.get("approved_xml_hash") or ph.get("cand_xml_hash")
            curr = matched_by_prev_id.get(ph["id"])
            if curr is None:
                violations.append(
                    {
                        "hunk_id": ph["id"],
                        "section": ph.get("section", ""),
                        "reason": "已通过的修改项在 candidate.docx 中被删除或还原",
                    }
                )
            elif curr["cand_xml_hash"] != expected_hash:
                violations.append(
                    {
                        "hunk_id": ph["id"],
                        "section": ph.get("section", ""),
                        "reason": "已通过的修改项内容被再次改动",
                        "expected_hash": expected_hash,
                        "actual_hash": curr["cand_xml_hash"],
                    }
                )
        if violations:
            emit(
                {
                    "ok": False,
                    "error": "LOCKED_HUNK_MODIFIED",
                    "message": "检测到已通过的修改项被改动，已阻止同步以保护已确认段落。",
                    "violations": violations,
                },
                exit_code=2,
            )

    # Archive any previously reverted hunks that now equal base (no longer present in raw_hunks)
    for ph in prev_hunks:
        if ph["id"] not in used_prev_ids and ph.get("status") == "reverted":
            archived = dict(ph)
            archived["archived_at"] = now_iso()
            archived["archived_reason"] = "reverted_to_base"
            reverted_archive.append(archived)

    existing_ids = {h["id"] for h in prev_hunks} | {h["id"] for h in reverted_archive}
    next_num = next_hunk_number(existing_ids)

    reasons = parse_reasons_arg(args.reasons_json)
    new_hunks: list[dict[str, Any]] = []

    for raw, ph in matched_pairs:
        if ph is not None:
            hunk_id = ph["id"]
            prev_status = ph.get("status", "pending")
            history = list(ph.get("history", []))
            status = prev_status
            comment = ph.get("comment", "")
            last_comment = ph.get("last_comment", "")
            prev_round_text = ph.get("prev_round_text")
            prev_format = ph.get("prev_paragraph_format")
            round_inline_ops = ph.get("round_inline_ops")
            unchanged_since_reject = False
            updated_in_round = ph.get("updated_in_round")
            approved_xml_hash = ph.get("approved_xml_hash")
            ai_reason = ph.get("ai_reason", "")
            manual_revert_required = ph.get("manual_revert_required", False)

            if prev_status == "approved":
                status = "approved"
                approved_xml_hash = raw["cand_xml_hash"]
            elif prev_status == "rejected":
                if raw["cand_xml_hash"] != ph.get("cand_xml_hash"):
                    status = "pending"
                    prev_round_text = ph.get("new_text", "")
                    prev_format = ph.get("new_paragraph_format")
                    round_inline_ops = previous_diff(ph, raw)
                    history.append(
                        {
                            "round": new_round,
                            "prev_text": prev_round_text,
                            "new_text": raw["new_text"],
                            "comment": ph.get("comment", ""),
                            "recorded_at": now_iso(),
                        }
                    )
                    last_comment = ph.get("comment", "")
                    comment = ""
                    updated_in_round = new_round
                else:
                    status = "rejected"
                    unchanged_since_reject = True
            elif prev_status == "reverted":
                status = "reverted"
            else:
                if raw["cand_xml_hash"] != ph.get("cand_xml_hash"):
                    prev_round_text = ph.get("new_text", "")
                    prev_format = ph.get("new_paragraph_format")
                    round_inline_ops = previous_diff(ph, raw)
                    updated_in_round = new_round
        else:
            hunk_id = f"H-{next_num:02d}"
            next_num += 1
            status = "pending"
            comment = ""
            last_comment = ""
            prev_round_text = None
            prev_format = None
            round_inline_ops = None
            history = []
            unchanged_since_reject = False
            updated_in_round = new_round if prev_round >= 1 else 1
            approved_xml_hash = None
            ai_reason = ""
            manual_revert_required = False

        hunk_obj = {
            **raw,
            "id": hunk_id,
            "status": status,
            "comment": comment,
            "last_comment": last_comment,
            "ai_reason": ai_reason,
            "prev_round_text": prev_round_text,
            "round_inline_ops": round_inline_ops,
            "history": history,
            "unchanged_since_reject": unchanged_since_reject,
            "updated_in_round": updated_in_round,
            "approved_xml_hash": approved_xml_hash,
            "manual_revert_required": manual_revert_required,
            "prev_paragraph_format": prev_format,
            "rewritten": bool(ph and ph.get("rewritten") and ph["cand_xml_hash"] == raw["cand_xml_hash"]),
        }
        new_hunks.append(hunk_obj)

    # Apply reasons matching by hunk_id or substring match
    for r_item in reasons:
        reason_text = str(r_item.get("reason", "")).strip()
        if not reason_text:
            continue
        target_id = r_item.get("hunk_id")
        match_sub = r_item.get("match")
        if target_id:
            for h in new_hunks:
                if h["id"] == target_id:
                    h["ai_reason"] = reason_text
                    break
        elif match_sub:
            ms = str(match_sub)
            for h in new_hunks:
                if ms in h["old_text"] or ms in h["new_text"] or ms in h["section"]:
                    h["ai_reason"] = reason_text

    # Snapshot round candidate
    rounds_dir = session_dir / "rounds"
    rounds_dir.mkdir(parents=True, exist_ok=True)
    round_docx = rounds_dir / f"round_{new_round}.docx"
    shutil.copy2(candidate_path, round_docx)
    shutil.copy2(candidate_path, session_dir / "prev_candidate.docx")

    counts = compute_counts(new_hunks)
    ts = now_iso()
    session["round"] = new_round
    session.pop("rewritten_sha256", None)
    session["math_format"] = MATH_FORMAT_VERSION
    session["render_format"] = RENDER_FORMAT_VERSION
    session["updated_at"] = ts
    if args.round_summary is not None:
        session["round_summary"] = args.round_summary
    session["hunks"] = new_hunks
    session["reverted_archive"] = reverted_archive
    session["status"] = "approved" if counts["total"] == 0 else (
        "approved" if counts["pending"] == 0 and counts["rejected"] == 0 and counts["reverted"] == 0 else "in_review"
    )
    rounds = list(session.get("rounds", []))
    rounds.append(
        {
            "round": new_round,
            "summary": args.round_summary or "",
            "created_at": ts,
            "counts": counts,
            "snapshot_path": str(round_docx),
        }
    )
    session["rounds"] = rounds
    atomic_write_json(session_file, session)

    emit(
        {
            "ok": True,
            "session_id": session["session_id"],
            "round": new_round,
            "status": session["status"],
            "counts": counts,
            "round_summary": session["round_summary"],
            "hunks": [
                {
                    "id": h["id"],
                    "kind": h["kind"],
                    "section": h["section"],
                    "status": h["status"],
                    "updated_in_round": h["updated_in_round"],
                    "ai_reason": h["ai_reason"],
                }
                for h in new_hunks
            ],
        }
    )


def reviewed_hash(session_dir: Path, session: dict) -> str:
    return session.get("rewritten_sha256") or sha256_file(session_dir / "rounds" / f"round_{session['round']}.docx")


def cmd_rewrite(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    initial_state = session_file.read_bytes()
    session = json.loads(initial_state)
    if session["status"] == "finalized":
        emit({"ok": False, "error": "SESSION_FINALIZED", "message": "已定稿，无法替换。"}, 1)
    target = next((h for h in session["hunks"] if h["id"] == args.hunk_id), None)
    if not target or args.round != session["round"] or target["cand_xml_hash"] != args.expected_hash:
        emit({"ok": False, "error": "STALE_HUNK", "message": "段落已更新，请刷新面板后重试。"}, 1)
    text = args.text
    if not target.get("editable") or not text.strip() or re.search(r"[\x00-\x1f]", text) or text == target["new_text"]:
        emit({"ok": False, "error": "INVALID_REWRITE", "message": "请输入修改后的单段正文。"}, 1)
    candidate = session_dir / "candidate.docx"
    expected = reviewed_hash(session_dir, session)
    original = candidate.read_bytes()
    changed = {"ok": False, "error": "CANDIDATE_CHANGED", "message": "候选稿已变化，请重新同步后再编辑。"}
    if sha256_bytes(original) != expected:
        emit(changed, 1)

    with tempfile.TemporaryDirectory(dir=session_dir) as work:
        edited = Path(work) / "candidate.docx"
        with zipfile.ZipFile(io.BytesIO(original)) as src:
            doc = etree.fromstring(src.read("word/document.xml"))
            body = doc.find(W + "body")
            start, end = target["cand_range"]
            if end != start + 1 or body is None or not 0 <= start < len(body):
                emit(changed, 1)
            try:
                text = replace_paragraph(body[start], text)
                if text == target["new_text"]:
                    raise ValueError("请输入修改后的单段正文。")
            except ValueError as exc:
                emit({"ok": False, "error": "INVALID_REWRITE", "message": str(exc)}, 1)
            with zipfile.ZipFile(edited, "w") as dst:
                for entry in src.infolist():
                    data = (etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone="yes")
                            if entry.filename == "word/document.xml" else src.read(entry))
                    dst.writestr(entry, data)

        base, _ = parse_docx_blocks(session_dir / "base.docx")
        blocks, _ = parse_docx_blocks(edited)
        block = blocks[target["cand_block_range"][0]]
        if block["text"] != text or block["body_idx"] != start:
            emit({"ok": False, "error": "INVALID_REWRITE", "message": "请保留正文和公式的原有结构。"}, 1)
        # A rewrite must never transfer a decision to a different paragraph.
        def key(h):
            return tuple(h["base_range"]), tuple(h["cand_range"])

        refreshed = {key(h): h for h in build_raw_hunks(base, blocks)}
        updated = refreshed.pop(key(target), None)
        for h in session["hunks"]:
            if h is target:
                continue
            raw = refreshed.pop(key(h), None)
            if not raw or h["cand_xml_hash"] != raw["cand_xml_hash"] or h["base_xml_hash"] != raw["base_xml_hash"]:
                emit(changed, 1)
            h.update(raw)
        if refreshed or (not updated and text != target["old_text"]):
            emit({"ok": False, "error": "ALIGNMENT_CHANGED", "message": "替换会改变相邻段落的对应关系，请通过批注返工。"}, 1)

        now = now_iso()
        if updated:
            target["history"].append({"round": args.round, "prev_text": target["new_text"], "new_text": text,
                                      "comment": target["comment"], "recorded_at": now, "rewritten": True})
            if target.get("round_inline_ops"):
                target["round_inline_ops"] = previous_diff(target, updated, keep_baseline=True)
            target.update(updated)
            target.update(status="approved", approved_xml_hash=updated["cand_xml_hash"], rewritten=True,
                          decided_at=now, unchanged_since_reject=False, manual_revert_required=False, ai_reason="")
        else:
            session["hunks"].remove(target)
        session["status"] = "approved" if all(h["status"] == "approved" for h in session["hunks"]) else "in_review"
        session["updated_at"] = now
        session["rewritten_sha256"] = sha256_file(edited)
        if sha256_file(candidate) != expected or session_file.read_bytes() != initial_state:
            emit(changed, 1)
        try:
            os.replace(edited, candidate)
            try:
                atomic_write_json(session_file, session)
            except OSError:
                edited.write_bytes(original)
                os.replace(edited, candidate)
                raise
        except OSError:
            emit({"ok": False, "error": "WRITE_FAILED", "message": "无法保存，请关闭占用候选稿的程序后重试。"}, 1)
    emit({"ok": True, "restored": not updated})



def cmd_set_decision(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    if not session_file.exists():
        emit({"ok": False, "error": "SESSION_NOT_FOUND"}, exit_code=1)

    session = load_json(session_file)
    if session.get("status") == "finalized":
        emit({"ok": False, "error": "SESSION_FINALIZED", "message": "会话已写入正式论文，不能再修改审阅状态。"}, exit_code=1)
    target = None
    for h in session.get("hunks", []):
        if h["id"] == args.hunk_id:
            target = h
            break
    if target is None:
        emit({"ok": False, "error": "HUNK_NOT_FOUND", "hunk_id": args.hunk_id}, exit_code=1)

    target["status"] = args.status
    if args.comment is not None:
        target["comment"] = args.comment
    if args.status == "approved":
        target["approved_xml_hash"] = target["cand_xml_hash"]
    elif args.status != "approved":
        target["approved_xml_hash"] = None
    target["decided_at"] = now_iso()

    counts = compute_counts(session["hunks"])
    if counts["total"] > 0 and counts["pending"] == 0 and counts["rejected"] == 0 and counts["reverted"] == 0:
        session["status"] = "approved"
    elif session.get("status") != "finalized":
        session["status"] = "in_review"
    session["updated_at"] = now_iso()
    atomic_write_json(session_file, session)

    emit({"ok": True, "hunk": target, "counts": counts, "status": session["status"]})


def cmd_batch_approve(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    if not session_file.exists():
        emit({"ok": False, "error": "SESSION_NOT_FOUND"}, exit_code=1)

    session = load_json(session_file)
    if session.get("status") == "finalized":
        emit({"ok": False, "error": "SESSION_FINALIZED", "message": "会话已写入正式论文，不能再批量修改审阅状态。"}, exit_code=1)
    changed = 0
    ts = now_iso()
    for h in session.get("hunks", []):
        if args.only_pending and h.get("status") != "pending":
            continue
        if not args.only_pending and h.get("status") == "reverted":
            continue
        if h.get("status") != "approved":
            h["status"] = "approved"
            h["approved_xml_hash"] = h["cand_xml_hash"]
            h["decided_at"] = ts
            changed += 1

    counts = compute_counts(session["hunks"])
    if counts["total"] > 0 and counts["pending"] == 0 and counts["rejected"] == 0 and counts["reverted"] == 0:
        session["status"] = "approved"
    session["updated_at"] = ts
    atomic_write_json(session_file, session)
    emit({"ok": True, "changed": changed, "counts": counts, "status": session["status"]})


def perform_apply_reverts(session_dir: Path) -> dict[str, Any]:
    session_file = session_dir / "session.json"
    if not session_file.exists():
        return {"ok": False, "error": "SESSION_NOT_FOUND"}

    session = load_json(session_file)
    upgrade_session_math_if_needed(session, session_file)
    base_path = Path(session["base_path"])
    candidate_path = Path(session["candidate_path"])
    reverted_hunks = [h for h in session.get("hunks", []) if h.get("status") == "reverted"]
    if not reverted_hunks:
        return {"ok": True, "applied": [], "manual_reverts": [], "counts": compute_counts(session["hunks"])}

    # Read base document.xml and candidate document.xml
    with zipfile.ZipFile(base_path, "r") as zf_base:
        base_doc = etree.fromstring(zf_base.read("word/document.xml"))
    with zipfile.ZipFile(candidate_path, "r") as zf_cand:
        cand_doc = etree.fromstring(zf_cand.read("word/document.xml"))
        cand_infos = zf_cand.infolist()
        cand_parts = {info.filename: zf_cand.read(info.filename) for info in cand_infos}

    base_body = base_doc.find(f"{W}body")
    cand_body = cand_doc.find(f"{W}body")
    if base_body is None or cand_body is None:
        return {"ok": False, "error": "INVALID_DOCX_BODY"}

    # Sort descending by candidate body index start (and base range as tie-breaker so
    # multiple deletions inserted at the same candidate position preserve original order)
    sortable = sorted(
        reverted_hunks,
        key=lambda h: (h["cand_range"][0], h["cand_range"][1], h["base_range"][0], h["base_range"][1]),
        reverse=True,
    )
    applied: list[str] = []
    manual_reverts: list[dict[str, Any]] = []

    for h in sortable:
        if h.get("complex_cross_part"):
            h["manual_revert_required"] = True
            manual_reverts.append(
                {
                    "hunk_id": h["id"],
                    "section": h.get("section", ""),
                    "reason": "包含跨部件引用、媒体或书签差异，需人工或定向脚本处理",
                }
            )
            continue

        c_start, c_end = h["cand_range"]
        b_start, b_end = h["base_range"]

        # Remove candidate slice nodes [c_start, c_end)
        for idx in range(c_end - 1, c_start - 1, -1):
            if 0 <= idx < len(cand_body):
                cand_body.remove(cand_body[idx])

        # Insert deep-copied base slice nodes [b_start, b_end) at c_start
        insert_pos = min(max(c_start, 0), len(cand_body))
        for offset, b_idx in enumerate(range(b_start, b_end)):
            if 0 <= b_idx < len(base_body):
                node_copy = copy.deepcopy(base_body[b_idx])
                cand_body.insert(insert_pos + offset, node_copy)

        h["manual_revert_required"] = False
        applied.append(h["id"])

    if applied:
        new_doc_bytes = etree.tostring(cand_doc, xml_declaration=True, encoding="UTF-8", standalone="yes")
        tmp_zip = candidate_path.with_suffix(".docx.tmp")
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf_out:
            for info in cand_infos:
                data = new_doc_bytes if info.filename == "word/document.xml" else cand_parts[info.filename]
                zf_out.writestr(info, data)
        os.replace(tmp_zip, candidate_path)

        # Recompute raw hunks and refresh session.json moving auto-reverted hunks to archive
        base_blocks, _ = parse_docx_blocks(base_path)
        cand_blocks, _ = parse_docx_blocks(candidate_path)
        raw_hunks = build_raw_hunks(base_blocks, cand_blocks)
        applied_set = set(applied)
        remaining_prev = [h for h in session["hunks"] if h["id"] not in applied_set]
        archived_now = []
        ts = now_iso()
        for h in session["hunks"]:
            if h["id"] in applied_set:
                item = dict(h)
                item["archived_at"] = ts
                item["archived_reason"] = "auto_reverted"
                archived_now.append(item)

        used_ids: set[str] = set()
        all_archive = list(session.get("reverted_archive", [])) + archived_now
        next_num = next_hunk_number({h["id"] for h in session["hunks"]} | {h["id"] for h in all_archive})
        refreshed: list[dict[str, Any]] = []
        for raw in raw_hunks:
            ph = match_previous_hunk(raw, remaining_prev, used_ids)
            if ph is not None:
                used_ids.add(ph["id"])
                merged = dict(ph)
                merged.update(raw)
                if merged.get("status") == "approved":
                    merged["approved_xml_hash"] = raw["cand_xml_hash"]
                refreshed.append(merged)
            else:
                new_id = f"H-{next_num:02d}"
                next_num += 1
                refreshed.append(
                    {
                        **raw,
                        "id": new_id,
                        "status": "pending",
                        "comment": "",
                        "last_comment": "",
                        "ai_reason": "",
                        "prev_round_text": None,
                        "round_inline_ops": None,
                        "history": [],
                        "unchanged_since_reject": False,
                        "updated_in_round": int(session.get("round", 1)) or 1,
                        "approved_xml_hash": None,
                        "manual_revert_required": False,
                    }
                )
        session["hunks"] = refreshed
        session["reverted_archive"] = all_archive

    counts = compute_counts(session["hunks"])
    if counts["total"] > 0 and counts["pending"] == 0 and counts["rejected"] == 0 and counts["reverted"] == 0:
        session["status"] = "approved"
    session["updated_at"] = now_iso()
    atomic_write_json(session_file, session)

    return {
        "ok": True,
        "applied": applied,
        "manual_reverts": manual_reverts,
        "counts": counts,
        "status": session["status"],
    }


def cmd_apply_reverts(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    result = perform_apply_reverts(session_dir)
    emit(result, exit_code=0 if result.get("ok") else 1)


def cmd_finalize(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    if not session_file.exists():
        emit({"ok": False, "error": "SESSION_NOT_FOUND"}, exit_code=1)

    session = load_json(session_file)
    if (args.require_snapshot or session.get("rewritten_sha256")) and (
        sha256_file(session_dir / "candidate.docx") != reviewed_hash(session_dir, session)
    ):
        emit({"ok": False, "error": "CANDIDATE_CHANGED", "message": "候选稿已变化，请重新同步差异并交由作者审阅。"}, 1)
    counts = compute_counts(session.get("hunks", []))
    if counts["pending"] > 0 or counts["rejected"] > 0:
        emit(
            {
                "ok": False,
                "error": "UNRESOLVED_HUNKS",
                "message": "仍有待审或不通过的修改项，无法写入正式论文。",
                "counts": counts,
            },
            exit_code=1,
        )

    if counts["reverted"] > 0:
        rev_res = perform_apply_reverts(session_dir)
        if not rev_res.get("ok"):
            emit(rev_res, exit_code=1)
        if rev_res.get("manual_reverts"):
            emit(
                {
                    "ok": False,
                    "error": "MANUAL_REVERT_REQUIRED",
                    "message": "存在需人工处理的复杂回退项，暂不覆盖正式论文。",
                    "manual_reverts": rev_res["manual_reverts"],
                },
                exit_code=1,
            )
        session = load_json(session_file)

    docx_path = Path(session["docx_path"])
    candidate_path = Path(session["candidate_path"])
    if not docx_path.exists():
        emit({"ok": False, "error": "MASTER_NOT_FOUND", "message": f"正式文档不存在: {docx_path}"}, exit_code=1)

    live_sha = sha256_file(docx_path)
    if live_sha != session["base_sha256"]:
        emit(
            {
                "ok": False,
                "error": "MASTER_CHANGED_EXTERNALLY",
                "message": "正式文档在审阅期间被外部改动，已阻止覆盖以保护现场。",
                "expected_sha256": session["base_sha256"],
                "actual_sha256": live_sha,
            },
            exit_code=2,
        )

    if args.backup_dir:
        backup_dir = Path(args.backup_dir).expanduser().resolve()
    else:
        rev_dir = docx_path.parent / "修订稿"
        backup_dir = rev_dir if rev_dir.exists() else session_dir
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup_path = backup_dir / f"备份_review_{session['session_id']}_修改前.docx"
    shutil.copy2(docx_path, backup_path)

    tmp_target = docx_path.with_suffix(".docx.review_tmp")
    shutil.copy2(candidate_path, tmp_target)
    os.replace(tmp_target, docx_path)

    new_sha = sha256_file(docx_path)
    ts = now_iso()
    session["status"] = "finalized"
    session["backup_path"] = str(backup_path)
    session["finalized_at"] = ts
    session["final_sha256"] = new_sha
    session["updated_at"] = ts
    atomic_write_json(session_file, session)

    suggested_commands: list[str] = []
    rev_dir = docx_path.parent / "修订稿"
    if (rev_dir / "finalize_toc_and_pdf.py").exists():
        suggested_commands.append(f'python "{rev_dir / "finalize_toc_and_pdf.py"}"')
    if (rev_dir / "verify_thesis.py").exists():
        suggested_commands.append(f'python "{rev_dir / "verify_thesis.py"}" --after-toc')

    emit(
        {
            "ok": True,
            "session_id": session["session_id"],
            "docx_path": str(docx_path),
            "backup_path": str(backup_path),
            "finalized_at": ts,
            "final_sha256": new_sha,
            "counts": compute_counts(session.get("hunks", [])),
            "suggested_commands": suggested_commands,
        }
    )


def cmd_get_media(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    if not session_file.exists():
        emit({"ok": False, "error": "SESSION_NOT_FOUND"}, exit_code=1)

    target = str(args.target or "").replace("\\", "/").lstrip("/")
    if not target.startswith("word/media/") or ".." in target.split("/"):
        emit({"ok": False, "error": "INVALID_MEDIA_TARGET", "message": f"非法媒体路径: {args.target}"}, exit_code=1)

    session = load_json(session_file)
    side = args.side
    if side == "base":
        docx_path = Path(session.get("base_path", ""))
    elif side == "candidate":
        docx_path = Path(session.get("candidate_path", ""))
    elif side == "prev":
        prev_p = session_dir / "prev_candidate.docx"
        docx_path = prev_p if prev_p.exists() else Path(session.get("base_path", ""))
    else:
        emit({"ok": False, "error": "INVALID_SIDE", "message": f"非法来源 side: {side}"}, exit_code=1)

    if not docx_path.exists():
        emit({"ok": False, "error": "DOCX_MISSING", "message": f"找不到文档: {docx_path}"}, exit_code=1)

    with zipfile.ZipFile(docx_path, "r") as zf:
        if target not in zf.namelist():
            emit({"ok": False, "error": "MEDIA_NOT_FOUND", "message": f"文档中未找到图片: {target}"}, exit_code=1)
        raw = zf.read(target)

    ext = Path(target).suffix.lower()
    mime_map = {
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".gif": "image/gif",
        ".webp": "image/webp",
        ".svg": "image/svg+xml",
        ".bmp": "image/bmp",
        ".tif": "image/tiff",
        ".tiff": "image/tiff",
    }
    mime = mime_map.get(ext, "application/octet-stream")
    orig_bytes = len(raw)
    max_b64_len = 700_000

    if ext == ".svg":
        b64 = base64.b64encode(raw).decode("ascii")
        if len(b64) > max_b64_len:
            emit({"ok": False, "error": "MEDIA_TOO_LARGE", "message": "SVG 图片体积过大"}, exit_code=1)
        emit(
            {
                "ok": True,
                "target": target,
                "side": side,
                "mime_type": mime,
                "width": None,
                "height": None,
                "orig_bytes": orig_bytes,
                "data_uri": f"data:{mime};base64,{b64}",
            }
        )

    max_width = max(0, int(args.max_width or 960))
    orig_w: int | None = None
    orig_h: int | None = None
    out_bytes = raw
    out_mime = mime

    try:
        from PIL import Image

        with Image.open(io.BytesIO(raw)) as im:
            orig_w, orig_h = im.size
            need_convert = ext in (".bmp", ".tif", ".tiff")
            need_resize = (max_width > 0 and orig_w > max_width) or (orig_bytes > 350_000) or need_convert
            if need_resize:
                cur_w = min(orig_w, max_width) if max_width > 0 else orig_w
                for attempt in range(5):
                    cur_h = max(1, int(round(orig_h * (cur_w / orig_w))))
                    resized = im.resize((cur_w, cur_h), Image.Resampling.LANCZOS) if cur_w < orig_w else im.copy()
                    # Attempt optimized PNG first for crisp academic diagrams
                    if attempt == 0 and ext not in (".jpg", ".jpeg"):
                        buf = io.BytesIO()
                        resized.save(buf, format="PNG", optimize=True)
                        cand = buf.getvalue()
                        if len(cand) <= 320_000:
                            out_bytes = cand
                            out_mime = "image/png"
                            break
                    # Fall back to high-quality WebP (preserves alpha)
                    buf = io.BytesIO()
                    save_im = resized
                    if save_im.mode not in ("RGB", "RGBA"):
                        save_im = save_im.convert("RGBA" if "A" in save_im.getbands() else "RGB")
                    save_im.save(buf, format="WEBP", quality=max(70, 90 - attempt * 5), method=4)
                    cand = buf.getvalue()
                    out_bytes = cand
                    out_mime = "image/webp"
                    if len(base64.b64encode(cand)) <= max_b64_len:
                        break
                    cur_w = max(240, int(cur_w * 0.78))
    except ImportError:
        if orig_bytes > 520_000:
            emit(
                {
                    "ok": False,
                    "error": "MEDIA_TOO_LARGE",
                    "message": "图片体积过大，请安装 Pillow 以自动缩放预览",
                },
                exit_code=1,
            )

    b64 = base64.b64encode(out_bytes).decode("ascii")
    if len(b64) > max_b64_len:
        emit({"ok": False, "error": "MEDIA_TOO_LARGE", "message": "图片缩放后仍超出传输上限"}, exit_code=1)

    emit(
        {
            "ok": True,
            "target": target,
            "side": side,
            "mime_type": out_mime,
            "width": orig_w,
            "height": orig_h,
            "orig_bytes": orig_bytes,
            "data_uri": f"data:{out_mime};base64,{b64}",
        }
    )


def cmd_get_session(args: argparse.Namespace) -> None:
    session_dir = Path(args.session_dir).expanduser().resolve()
    session_file = session_dir / "session.json"
    if not session_file.exists():
        emit({"ok": False, "error": "SESSION_NOT_FOUND"}, exit_code=1)
    session = load_json(session_file)
    upgrade_session_math_if_needed(session, session_file)
    emit({"ok": True, "session": session, "counts": compute_counts(session.get("hunks", []))})


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="DOCX structured diff and review engine")
    sub = parser.add_subparsers(dest="command", required=True)

    p_prep = sub.add_parser("prepare")
    p_prep.add_argument("--docx", required=True)
    p_prep.add_argument("--title", default=None)
    p_prep.add_argument("--session-root", default=None)
    p_prep.add_argument("--session-id", default=None)

    p_sync = sub.add_parser("sync")
    p_sync.add_argument("--session-dir", required=True)
    p_sync.add_argument("--round-summary", default=None)
    p_sync.add_argument("--reasons-json", default=None)
    p_sync.add_argument("--allow-approved-override", action="store_true")

    p_dec = sub.add_parser("set-decision")
    p_dec.add_argument("--session-dir", required=True)
    p_dec.add_argument("--hunk-id", required=True)
    p_dec.add_argument("--status", required=True, choices=["pending", "approved", "rejected", "reverted"])
    p_dec.add_argument("--comment", default=None)

    p_edit = sub.add_parser("rewrite")
    p_edit.add_argument("--session-dir", required=True)
    p_edit.add_argument("--hunk-id", required=True)
    p_edit.add_argument("--round", type=int, required=True)
    p_edit.add_argument("--expected-hash", required=True)
    p_edit.add_argument("--text", required=True)

    p_batch = sub.add_parser("batch-approve")
    p_batch.add_argument("--session-dir", required=True)
    p_batch.add_argument("--only-pending", action="store_true")

    p_rev = sub.add_parser("apply-reverts")
    p_rev.add_argument("--session-dir", required=True)

    p_fin = sub.add_parser("finalize")
    p_fin.add_argument("--session-dir", required=True)
    p_fin.add_argument("--backup-dir", default=None)
    p_fin.add_argument("--require-snapshot", action="store_true")

    p_get = sub.add_parser("get-session")
    p_get.add_argument("--session-dir", required=True)

    p_media = sub.add_parser("get-media")
    p_media.add_argument("--session-dir", required=True)
    p_media.add_argument("--side", required=True, choices=["base", "candidate", "prev"])
    p_media.add_argument("--target", required=True)
    p_media.add_argument("--max-width", type=int, default=960)

    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    dispatch = {
        "prepare": cmd_prepare,
        "sync": cmd_sync,
        "set-decision": cmd_set_decision,
        "rewrite": cmd_rewrite,
        "batch-approve": cmd_batch_approve,
        "apply-reverts": cmd_apply_reverts,
        "finalize": cmd_finalize,
        "get-session": cmd_get_session,
        "get-media": cmd_get_media,
    }
    dispatch[args.command](args)


if __name__ == "__main__":
    main()
