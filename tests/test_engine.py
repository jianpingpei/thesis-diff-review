# -*- coding: utf-8 -*-
"""Self-contained end-to-end tests for python/docx_diff_engine.py."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from lxml import etree

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
ENGINE = PLUGIN_ROOT / "python" / "docx_diff_engine.py"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"""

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
    doc = etree.Element(f"{W}document", nsmap={"w": W_NS, "m": M_NS})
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

    body.append(make_para("表1-1  通信参数对比", "Normal"))
    body.append(
        make_table(
            [
                ["方法", "带宽占用", "收敛轮数"],
                ["基线同步", "100%", "120"],
                ["稀疏压缩", "25%", "132"],
            ]
        )
    )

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


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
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

        # 6. Approve remaining and finalize
        run_engine(["set-decision", "--session-dir", str(session_dir), "--hunk-id", h_math["id"], "--status", "approved"])
        fin = run_engine(["finalize", "--session-dir", str(session_dir)])
        assert Path(fin["backup_path"]).exists()
        assert count_omath(target_docx) == orig_omath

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

    print("ALL ENGINE TESTS PASSED")


if __name__ == "__main__":
    main()
