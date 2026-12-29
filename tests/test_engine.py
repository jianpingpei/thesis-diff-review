# -*- coding: utf-8 -*-
"""Self-contained end-to-end tests for python/docx_diff_engine.py."""

from __future__ import annotations

import json
import struct
import subprocess
import sys
import tempfile
import zipfile
import zlib
from pathlib import Path
from lxml import etree

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
ENGINE = PLUGIN_ROOT / "python" / "docx_diff_engine.py"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
R = f"{{{R_NS}}}"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/>
</Relationships>"""


def make_png_bytes(width: int, height: int, rgb: tuple[int, int, int]) -> bytes:
    """Create a tiny valid RGB PNG purely with stdlib."""
    def chunk(ctype: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", zlib.crc32(ctype + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    raw_row = b"\x00" + bytes(rgb) * width
    idat = zlib.compress(raw_row * height)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")


def make_drawing_para(rid: str) -> etree._Element:
    p = etree.Element(f"{W}p")
    r = etree.SubElement(p, f"{W}r")
    drawing = etree.SubElement(r, f"{W}drawing")
    inline = etree.SubElement(drawing, f"{{{WP_NS}}}inline")
    graphic = etree.SubElement(inline, f"{{{A_NS}}}graphic")
    gdata = etree.SubElement(graphic, f"{{{A_NS}}}graphicData", uri=PIC_NS)
    pic = etree.SubElement(gdata, f"{{{PIC_NS}}}pic")
    blip_fill = etree.SubElement(pic, f"{{{PIC_NS}}}blipFill")
    etree.SubElement(blip_fill, f"{{{A_NS}}}blip", {f"{R}embed": rid})
    return p

STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>"""


def make_run(text: str) -> etree._Element:
    r = etree.Element(f"{W}r")
    t = etree.SubElement(r, f"{W}t")
    if text != text.strip() or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def make_para(text: str, style: str = "Normal") -> etree._Element:
    p = etree.Element(f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    ps = etree.SubElement(ppr, f"{W}pStyle")
    ps.set(f"{W}val", style)
    if text:
        p.append(make_run(text))
    return p


def make_omath_run(text: str, upright: bool = False) -> etree._Element:
    mr = etree.Element(f"{M}r")
    rpr = etree.SubElement(mr, f"{M}rPr")
    if upright:
        sty = etree.SubElement(rpr, f"{M}sty")
        sty.set(f"{M}val", "p")
    mt = etree.SubElement(mr, f"{M}t")
    mt.text = text
    return mr


def make_ssub(base_el: etree._Element, sub_el: etree._Element) -> etree._Element:
    ssub = etree.Element(f"{M}sSub")
    e = etree.SubElement(ssub, f"{M}e")
    e.append(base_el)
    sub = etree.SubElement(ssub, f"{M}sub")
    sub.append(sub_el)
    return ssub


def make_acc(base_el: etree._Element, chr_val: str | None = None) -> etree._Element:
    acc = etree.Element(f"{M}acc")
    accpr = etree.SubElement(acc, f"{M}accPr")
    if chr_val is not None:
        c = etree.SubElement(accpr, f"{M}chr")
        c.set(f"{M}val", chr_val)
    e = etree.SubElement(acc, f"{M}e")
    e.append(base_el)
    return acc


def make_frac(num_els: list[etree._Element], den_els: list[etree._Element]) -> etree._Element:
    f = etree.Element(f"{M}f")
    etree.SubElement(f, f"{M}fPr")
    num = etree.SubElement(f, f"{M}num")
    for el in num_els:
        num.append(el)
    den = etree.SubElement(f, f"{M}den")
    for el in den_els:
        den.append(el)
    return f


def make_table(rows: list[list[str]]) -> etree._Element:
    tbl = etree.Element(f"{W}tbl")
    for row in rows:
        tr = etree.SubElement(tbl, f"{W}tr")
        for cell_text in row:
            tc = etree.SubElement(tr, f"{W}tc")
            tc.append(make_para(cell_text))
    return tbl


def build_sample_docx(path: Path) -> None:
    doc = etree.Element(f"{W}document", nsmap={"w": W_NS, "m": M_NS, "r": R_NS})
    body = etree.SubElement(doc, f"{W}body")

    body.append(make_para("第1章  分布式计算优化", "Heading1"))
    body.append(make_para("1.1  通信开销建模", "Heading2"))
    body.append(make_para("在分布式训练中，节点间梯度同步会带来显著的通信开销。"))

    # Inline math paragraph: θ, T_comm, x̂_i
    p_math = make_para("", "Normal")
    p_math.append(make_run("给定阈值参数"))
    om_theta = etree.Element(f"{M}oMath")
    om_theta.append(make_omath_run("θ"))
    p_math.append(om_theta)
    p_math.append(make_run("与通信耗时"))
    om_tcomm = etree.Element(f"{M}oMath")
    om_tcomm.append(make_ssub(make_omath_run("T"), make_omath_run("comm", upright=True)))
    p_math.append(om_tcomm)
    p_math.append(make_run("，估计量"))
    om_xhat = etree.Element(f"{M}oMath")
    om_xhat.append(make_ssub(make_acc(make_omath_run("x")), make_omath_run("i")))
    p_math.append(om_xhat)
    p_math.append(make_run("满足预设误差上界。"))
    body.append(p_math)

    # Standalone equation paragraph: α·L / B_eff
    p_eq = etree.Element(f"{W}p")
    om_eq = etree.Element(f"{M}oMath")
    om_eq.append(
        make_frac(
            [make_omath_run("α·L")],
            [make_ssub(make_omath_run("B"), make_omath_run("eff", upright=True))],
        )
    )
    p_eq.append(om_eq)
    body.append(p_eq)

    # Standalone figure paragraph
    body.append(make_drawing_para("rIdImg1"))

    # Subfigure layout grid table (borderless, contains images)
    sub_tbl = etree.Element(f"{W}tbl")
    tbl_pr = etree.SubElement(sub_tbl, f"{W}tblPr")
    borders = etree.SubElement(tbl_pr, f"{W}tblBorders")
    for side in ("top", "bottom", "left", "right", "insideH", "insideV"):
        etree.SubElement(borders, f"{W}{side}", {f"{W}val": "none"})
    tr_imgs = etree.SubElement(sub_tbl, f"{W}tr")
    for rid in ("rIdImg1", "rIdImg2"):
        tc = etree.SubElement(tr_imgs, f"{W}tc")
        tc.append(make_drawing_para(rid))
    body.append(sub_tbl)

    body.append(make_para("表1-1  通信参数对比", "Normal"))
    tbl = make_table(
        [
            ["方法", "带宽占用", "收敛轮数"],
            ["基线同步", "100%", "120"],
            ["稀疏压缩", "25%", "132"],
        ]
    )
    # Add a colspan row (gridSpan=2) to test merged cells
    tr_span = etree.SubElement(tbl, f"{W}tr")
    tc_left = etree.SubElement(tr_span, f"{W}tc")
    tcpr = etree.SubElement(tc_left, f"{W}tcPr")
    etree.SubElement(tcpr, f"{W}gridSpan", {f"{W}val": "2"})
    tc_left.append(make_para("合计平均"))
    tc_right = etree.SubElement(tr_span, f"{W}tc")
    tc_right.append(make_para("126"))
    body.append(tbl)

    body.append(make_para("删除段A", "Normal"))
    body.append(make_para("删除段B", "Normal"))
    body.append(make_para("保留段C", "Normal"))
    etree.SubElement(body, f"{W}sectPr")

    xml_bytes = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("_rels/.rels", ROOT_RELS)
        zf.writestr("word/_rels/document.xml.rels", DOC_RELS)
        zf.writestr("word/styles.xml", STYLES_XML)
        zf.writestr("word/media/image1.png", make_png_bytes(80, 40, (220, 60, 60)))
        zf.writestr("word/media/image2.png", make_png_bytes(80, 40, (60, 120, 220)))
        zf.writestr("word/document.xml", xml_bytes)


def modify_docx(path: Path, fn) -> None:
    with zipfile.ZipFile(path, "r") as zf:
        infos = zf.infolist()
        parts = {info.filename: zf.read(info.filename) for info in infos}
    root = etree.fromstring(parts["word/document.xml"])
    body = root.find(f"{W}body")
    assert body is not None
    fn(body)
    parts["word/document.xml"] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        for info in infos:
            zf.writestr(info, parts[info.filename])
    tmp.replace(path)


def run_engine(args: list[str], expect_ok: bool = True) -> dict:
    proc = subprocess.run(
        [sys.executable, str(ENGINE), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    data = json.loads(proc.stdout)
    if expect_ok:
        assert proc.returncode == 0 and data.get("ok"), f"Engine failed ({proc.returncode}): {data} {proc.stderr}"
    else:
        assert proc.returncode != 0 and not data.get("ok"), f"Expected failure, got: {data}"
    return data


def count_omath(docx_path: Path) -> int:
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    return sum(1 for _ in root.iter(f"{M}oMath"))


def check_protected_rewrite(root: Path) -> None:
    source = root / "references.docx"
    build_sample_docx(source)

    def with_references(body):
        p = body[3]  # Three inline equations, followed by a split REF and a hyperlink.
        for tag, val in [("fldChar", "begin"), ("instrText", " RE"), ("instrText", "F _Ref1 \\h "),
                         ("fldChar", "separate"), ("t", "图1"), ("fldChar", "end")]:
            run = etree.SubElement(p, W + "r")
            if val == "begin":
                etree.SubElement(run, W + "lastRenderedPageBreak")
            element = etree.SubElement(run, W + tag)
            if tag == "fldChar":
                element.set(W + "fldCharType", val)
            else:
                element.text = val
        link = etree.SubElement(p, W + "hyperlink", {W + "anchor": "_Ref1"})
        link.append(make_run("链接"))

    def protected_xml():
        with zipfile.ZipFile(candidate) as z:
            p = etree.fromstring(z.read("word/document.xml")).find(W + "body")[3]
            return [etree.tostring(n, method="c14n") for n in p if n.tag != W + "r"
                    or n.find(W + "t") is None or n.findtext(W + "t") == "图1"]

    prep = run_engine(["prepare", "--docx", str(source)])["session"]
    candidate = Path(prep["candidate_path"])
    modify_docx(candidate, with_references)
    args = ["--session-dir", prep["session_dir"]]
    run_engine(["sync", *args])
    h = run_engine(["get-session", *args])["session"]["hunks"][0]
    before = candidate.read_bytes()
    protected = protected_xml()
    rewrite = ["rewrite", *args, "--round", "1", "--hunk-id", h["id"], "--expected-hash", h["cand_xml_hash"]]
    template = "改写【公式1】和【公式2】及【公式3】，见【交叉引用1】与【超链接1】。"
    for bad in (template.replace("【交叉引用1】", ""), template.replace("【超链接1】", "【交叉引用1】"),
                template.replace("【交叉引用1】与【超链接1】", "【超链接1】与【交叉引用1】")):
        assert run_engine([*rewrite, "--text=" + bad], expect_ok=False)["error"] == "INVALID_REWRITE"
        assert candidate.read_bytes() == before
    run_engine([*rewrite, "--text=" + template])
    edited = run_engine(["get-session", *args])["session"]["hunks"][0]
    assert edited["editable"] and edited["new_text"].endswith("，见图1与链接。")
    assert protected_xml() == protected


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        check_protected_rewrite(root)
        target_docx = root / "sample_thesis.docx"
        build_sample_docx(target_docx)
        orig_omath = count_omath(target_docx)
        assert orig_omath == 4, f"Expected 4 oMath elements, got {orig_omath}"

        # 1. Prepare
        prep = run_engine(["prepare", "--docx", str(target_docx), "--title=自测会话"])
        session_dir = Path(prep["session"]["session_dir"])
        cand = Path(prep["session"]["candidate_path"])

        # Edit plain para, inline math para text, table cell, and delete two adjacent paras
        def apply_round1(body):
            for el in list(body):
                if el.tag == f"{W}p":
                    txt = "".join(t.text or "" for t in el.iter(f"{W}t"))
                    if "显著的通信开销" in txt:
                        for t in el.iter(f"{W}t"):
                            if t.text:
                                t.text = t.text.replace("显著的通信开销", "较大的同步延迟")
                    elif "满足预设误差上界" in txt:
                        for t in el.iter(f"{W}t"):
                            if t.text and "满足预设误差上界" in t.text:
                                t.text = t.text.replace("满足预设误差上界", "满足收敛误差界")
                    elif txt.strip() in ("删除段A", "删除段B"):
                        body.remove(el)
                elif el.tag == f"{W}tbl":
                    for t in el.iter(f"{W}t"):
                        if t.text == "25%":
                            t.text = "20%"

        modify_docx(cand, apply_round1)
        reasons = [{"match": "同步延迟", "reason": "使表述更准确"}]
        r1 = run_engine(["sync", "--session-dir", str(session_dir), "--round-summary=第1轮自测", "--reasons-json", json.dumps(reasons, ensure_ascii=False)])
        assert r1["round"] == 1
        sess = run_engine(["get-session", "--session-dir", str(session_dir)])["session"]
        assert sess["math_format"] == "latex_v1"
        hunks = sess["hunks"]
        assert len(hunks) >= 4, f"Expected >=4 hunks, got {len(hunks)}: {[h['kind'] for h in hunks]}"

        h_plain = next(h for h in hunks if "较大的同步延迟" in h["new_text"])
        h_math = next(h for h in hunks if "⟨M:\\theta⟩" in h["new_text"])
        h_tbl = next(h for h in hunks if h["kind"] == "table_modify")
        h_dels = [h for h in hunks if h["kind"] == "delete"]
        assert "⟨M:{T}_{\\mathrm{comm}}⟩" in h_math["new_text"]
        assert "⟨M:{\\hat{x}}_{i}⟩" in h_math["new_text"]
        assert h_plain["ai_reason"] == "使表述更准确"
        assert h_tbl["table_diff"]["changed_rows"]
        assert len(h_dels) == 2

        # Check standalone display math extraction from base context/doc
        sys.path.insert(0, str(PLUGIN_ROOT / "python"))
        import docx_diff_engine as eng
        blocks, _ = eng.parse_docx_blocks(target_docx)
        assert any("⟨DM:\\frac{" in b["text"] for b in blocks), "Standalone equation should be marked ⟨DM:...⟩"

        # 2. Decisions (including leading-dash comment)
        run_engine(["set-decision", "--session-dir", str(session_dir), "--hunk-id", h_plain["id"], "--status", "approved"])
        run_engine(["set-decision", "--session-dir", str(session_dir), "--hunk-id", h_math["id"], "--status", "rejected", "--comment=-请保留“预设”二字"])
        run_engine(["set-decision", "--session-dir", str(session_dir), "--hunk-id", h_tbl["id"], "--status", "approved"])
        for hd in h_dels:
            run_engine(["set-decision", "--session-dir", str(session_dir), "--hunk-id", hd["id"], "--status", "reverted"])

        # 3. Lock Guard: mutating approved hunk must fail with LOCKED_HUNK_MODIFIED
        def tamper(body):
            for t in body.iter(f"{W}t"):
                if t.text and "较大的同步延迟" in t.text:
                    t.text = t.text.replace("较大的同步延迟", "被误改的内容")
        modify_docx(cand, tamper)
        lock_err = run_engine(["sync", "--session-dir", str(session_dir)], expect_ok=False)
        assert lock_err["error"] == "LOCKED_HUNK_MODIFIED"

        def untamper(body):
            for t in body.iter(f"{W}t"):
                if t.text and "被误改的内容" in t.text:
                    t.text = t.text.replace("被误改的内容", "较大的同步延迟")
        modify_docx(cand, untamper)

        # 4. Revert adjacent deleted paragraphs and verify original order
        rev = run_engine(["apply-reverts", "--session-dir", str(session_dir)])
        assert len(rev["applied"]) == 2
        assert len(rev["manual_reverts"]) == 0
        blocks_after_rev, _ = eng.parse_docx_blocks(cand)
        tail_texts = [b["text"] for b in blocks_after_rev[-3:]]
        assert tail_texts == ["删除段A", "删除段B", "保留段C"], f"Unexpected tail order: {tail_texts}"

        # 5. Round 2: revise rejected math paragraph
        def apply_round2(body):
            for t in body.iter(f"{W}t"):
                if t.text and "满足收敛误差界" in t.text:
                    t.text = t.text.replace("满足收敛误差界", "满足预设收敛误差界")
        modify_docx(cand, apply_round2)
        r2 = run_engine(["sync", "--session-dir", str(session_dir), "--round-summary=第2轮修订"])
        assert r2["round"] == 2
        sess2 = run_engine(["get-session", "--session-dir", str(session_dir)])["session"]
        h_map = {h["id"]: h for h in sess2["hunks"]}
        assert h_map[h_plain["id"]]["status"] == "approved"
        assert h_map[h_tbl["id"]]["status"] == "approved"
        hm2 = h_map[h_math["id"]]
        assert hm2["status"] == "pending"
        assert hm2["prev_round_text"] is not None
        assert hm2["round_inline_ops"]
        assert len(hm2["history"]) == 1

        # 6. Rewrite around inline equations and finalize without losing OMML.
        rewrite = ["rewrite", "--session-dir", str(session_dir), "--round", "2",
                   "--hunk-id", hm2["id"], "--expected-hash", hm2["cand_xml_hash"]]
        before = cand.read_bytes()
        assert run_engine(rewrite + ["--text=遗漏公式"], expect_ok=False)["error"] == "INVALID_REWRITE"
        assert cand.read_bytes() == before
        revised = hm2["new_text"].replace("满足预设收敛误差界", "符合作者设定的误差上界")
        run_engine(rewrite + ["--text=" + revised])
        assert run_engine(rewrite + ["--text=过期编辑"], expect_ok=False)["error"] == "STALE_HUNK"
        assert eng.parse_docx_blocks(cand)[0][3]["text"] == revised
        assert not any(b["text"] == revised for b in eng.parse_docx_blocks(target_docx)[0])
        fin = run_engine(["finalize", "--session-dir", str(session_dir)])
        assert Path(fin["backup_path"]).exists()
        assert count_omath(target_docx) == orig_omath
        assert eng.parse_docx_blocks(target_docx)[0][3]["text"] == revised
        assert run_engine(rewrite + ["--text=定稿后编辑"], expect_ok=False)["error"] == "SESSION_FINALIZED"

        # Finalized session rejects mutations
        err_dec = run_engine(["set-decision", "--session-dir", str(session_dir), "--hunk-id", h_plain["id"], "--status", "rejected"], expect_ok=False)
        assert err_dec["error"] == "SESSION_FINALIZED"
        err_batch = run_engine(["batch-approve", "--session-dir", str(session_dir)], expect_ok=False)
        assert err_batch["error"] == "SESSION_FINALIZED"

        # 7. External modification guard
        target2 = root / "external_edit.docx"
        build_sample_docx(target2)
        prep2 = run_engine(["prepare", "--docx", str(target2)])
        sdir2 = Path(prep2["session"]["session_dir"])
        modify_docx(Path(prep2["session"]["candidate_path"]), lambda b: next(t for t in b.iter(f"{W}t") if t.text == "25%").__setattr__("text", "22%"))
        run_engine(["sync", "--session-dir", str(sdir2)])
        run_engine(["batch-approve", "--session-dir", str(sdir2), "--only-pending"])
        modify_docx(target2, lambda b: next(t for t in b.iter(f"{W}t") if t.text == "120").__setattr__("text", "125"))
        ext_err = run_engine(["finalize", "--session-dir", str(sdir2)], expect_ok=False)
        assert ext_err["error"] == "MASTER_CHANGED_EXTERNALLY"

        # 8. Rich tables (schema v2, colspan, layout grid, table_insert) & image media extraction
        target3 = root / "media_and_tables.docx"
        build_sample_docx(target3)
        prep3 = run_engine(["prepare", "--docx", str(target3)])
        sdir3 = Path(prep3["session"]["session_dir"])
        cand3 = Path(prep3["session"]["candidate_path"])

        # Verify table_diff v2 structure and subfigure layout grid detection
        blocks3, _ = eng.parse_docx_blocks(target3)
        img_blocks = [b for b in blocks3 if "⟨IMG:word/media/image1.png#" in b["text"]]
        assert len(img_blocks) >= 1, "Expected ⟨IMG:word/media/image1.png#...⟩ token"
        tbl_blocks = [b for b in blocks3 if b["tag"] == "tbl"]
        assert any(b["is_layout_grid"] for b in tbl_blocks), "Expected borderless image table flagged is_layout_grid=True"
        assert any(any(c["colspan"] == 2 for c in r["cells"]) for b in tbl_blocks for r in b["rich_rows"]), "Expected colspan=2 parsed"

        # Replace PNG bytes in candidate AND insert a new table
        with zipfile.ZipFile(cand3, "r") as zf:
            infos = zf.infolist()
            parts = {info.filename: zf.read(info.filename) for info in infos}
        parts["word/media/image1.png"] = make_png_bytes(80, 40, (40, 180, 90))
        doc_root = etree.fromstring(parts["word/document.xml"])
        body_el = doc_root.find(f"{W}body")
        assert body_el is not None
        sect_pr = body_el.find(f"{W}sectPr")
        new_tbl = make_table([["新增列1", "新增列2"], ["A", "B"]])
        body_el.insert(list(body_el).index(sect_pr), new_tbl)
        parts["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        tmp3 = cand3.with_suffix(".tmp.docx")
        with zipfile.ZipFile(tmp3, "w", zipfile.ZIP_DEFLATED) as zf:
            for info in infos:
                zf.writestr(info, parts[info.filename])
        tmp3.replace(cand3)

        run_engine(["sync", "--session-dir", str(sdir3), "--round-summary=图片与表格测试"])
        sess3 = run_engine(["get-session", "--session-dir", str(sdir3)])["session"]
        assert sess3["render_format"] == "rich_v4"
        assert any(h["kind"] == "table_insert" and h["table_diff"]["schema"] == "v2" for h in sess3["hunks"])
        assert any("⟨IMG:word/media/image1.png#" in h["old_text"] and "⟨IMG:word/media/image1.png#" in h["new_text"] for h in sess3["hunks"])

        # Test get-media on both base & candidate + reject path traversal
        m_base = run_engine(["get-media", "--session-dir", str(sdir3), "--side", "base", "--target", "word/media/image1.png"])
        m_cand = run_engine(["get-media", "--session-dir", str(sdir3), "--side", "candidate", "--target", "word/media/image1.png"])
        assert m_base["data_uri"].startswith("data:image/png;base64,")
        assert m_cand["data_uri"].startswith("data:image/png;base64,")
        assert m_base["data_uri"] != m_cand["data_uri"]
        bad_media = run_engine(["get-media", "--session-dir", str(sdir3), "--side", "base", "--target", "../word/document.xml"], expect_ok=False)
        assert bad_media["error"] == "INVALID_MEDIA_TARGET"

    print("ALL ENGINE TESTS PASSED")


if __name__ == "__main__":
    main()
