"""Synthetic Q9 regressions; no official case, score, or prepared answer is used."""
from __future__ import annotations
import base64, hashlib, json, os, shutil, subprocess, sys, tempfile, uuid, zipfile
import xml.etree.ElementTree as ET
from contextlib import contextmanager
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
@contextmanager
def workspace():
    base = Path(os.environ.get("PG_SELFTEST_ROOT") or tempfile.gettempdir()); base.mkdir(parents=True, exist_ok=True)
    path = base / ("q09_synth_" + uuid.uuid4().hex); path.mkdir()
    try:
        yield str(path)
    finally:
        shutil.rmtree(path, ignore_errors=True)
sys.path.insert(0, str(ROOT / "scripts"))
import pptx_util as X

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFElEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==")
SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"


def save_parts(path: Path, parts: dict[str, bytes]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)


def multi_layout_template(path: Path) -> dict[str, bytes]:
    """Four genuine layouts, all attached to the same real master."""
    X.generate_minimal([
        {"title": "TEMPLATE_OLD_COVER", "bullets": ["TEMPLATE_OLD_BODY"], "notes": "old"},
        {"title": "TEMPLATE_OLD_TITLE_2", "bullets": ["TEMPLATE_OLD_BODY_2"], "notes": "old"},
    ], path)
    with zipfile.ZipFile(path) as zf:
        parts = {n: zf.read(n) for n in zf.namelist()}
    specs = [
        (1, "title", "Cover Academic", [("ctrTitle", "0", 548640, 900000, 11094720, 900000),
                                        ("subTitle", "1", 900000, 2100000, 10300000, 1200000)]),
        (2, "obj", "Title and Content", [("title", "0", 548640, 300000, 11094720, 800000),
                                         ("body", "1", 700000, 1400000, 10600000, 4300000)]),
        (3, "picObj", "Figure Picture and Text", [("title", "0", 548640, 300000, 11094720, 800000),
                                                   ("body", "1", 600000, 1400000, 5000000, 1500000),
                                                   ("pic", "2", 6000000, 1500000, 5000000, 3500000)]),
        (4, "title", "Closing Thank You", [("ctrTitle", "0", 548640, 1100000, 11094720, 1000000),
                                           ("body", "1", 1000000, 2500000, 10000000, 1400000)]),
    ]
    ct = X._xml(parts["[Content_Types].xml"])
    master = X._xml(parts["ppt/slideMasters/slideMaster1.xml"])
    master_rels = X._rels_root(parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"])
    for rel in list(X._rel_items(master_rels)):
        if rel.get("Type", "").endswith("/slideLayout"):
            master_rels.remove(rel)
    layout_ids = master.find("{%s}sldLayoutIdLst" % X.P)
    for child in list(layout_ids):
        layout_ids.remove(child)
    for number, typ, name, placeholders in specs:
        shapes = []
        for idx, (ph_type, ph_idx, x, y, cx, cy) in enumerate(placeholders, start=2):
            shapes.append(X._shape(idx, ph_type + " placeholder", ph_type, x, y, cx, cy,
                                   ["OLD_LAYOUT_PROMPT_%d" % number]))
        part = "ppt/slideLayouts/slideLayout%d.xml" % number
        parts[part] = (('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<p:sldLayout %s type="%s" preserve="1"><p:cSld name="%s"><p:spTree>%s%s</p:spTree></p:cSld>'
                        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')
                       % (X.NS, typ, name, X._group(), "".join(shapes))).encode("utf-8")
        parts["ppt/slideLayouts/_rels/slideLayout%d.xml.rels" % number] = (
            '<?xml version="1.0"?><Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slideMaster" '
            'Target="../slideMasters/slideMaster1.xml"/></Relationships>' % (X.PR, X.R)).encode("utf-8")
        rid = "rIdLayout%d" % number
        ET.SubElement(master_rels, "{%s}Relationship" % X.PR,
                      {"Id": rid, "Type": X.R + "/slideLayout", "Target": "../slideLayouts/slideLayout%d.xml" % number})
        ET.SubElement(layout_ids, "{%s}sldLayoutId" % X.P,
                      {"id": str(2147483648 + number), "{%s}id" % X.R: rid})
        X._set_override(ct, part, SLIDE_CT)
    parts["ppt/slideMasters/slideMaster1.xml"] = X._bytes(master)
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = X._bytes(master_rels)
    parts["[Content_Types].xml"] = X._bytes(ct)
    parts["ppt/media/original.png"] = PNG
    save_parts(path, parts)
    return parts


def main():
    with workspace() as td:
        root = Path(td); inp = root / "input"; out = root / "output"; work = root / "work"; inp.mkdir()
        template = inp / "frozen_template.pptx"; starting = inp / "starting_deck.pptx"
        original_parts = multi_layout_template(template)
        long_result = "结果：图1对应合成结果 3.0 单位，" + "合成证据" * 150 + "。"
        X.generate_minimal([
            {"title": "研究问题：如何验证多版式模板适配。", "bullets": [""], "notes": "source"},
            {"title": "方法：按真实版式实例化占位符并清除旧样例。", "bullets": [""], "notes": "source"},
            {"title": long_result, "bullets": [""], "notes": "source"},
            {"title": "限制：合成结果不用于正式科研结论。", "bullets": [""], "notes": "source"},
        ], starting)
        template_sha = X._file_sha(template); starting_sha = X._file_sha(starting)
        protected = {n: hashlib.sha256(b).hexdigest() for n, b in original_parts.items()
                     if n.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/media/"))}
        (inp / "figure_1.png").write_bytes(PNG)
        case = {"case_id": "SYNTH_Q09_MULTI", "template": template.name, "starting_deck": starting.name,
                "slide_count": 6, "duration_min": 8,
                "output_contract": {"editable_source": "", "layout_checks": "", "render_report": "", "dynamic_flag": ""}}
        (inp / "case.json").write_text(json.dumps(case, ensure_ascii=False), encoding="utf-8")
        (inp / "task.md").write_text("以独立模板为版式基底，起始 deck 仅作内容来源；6页，8分钟；合成自检。", encoding="utf-8")
        env = os.environ.copy(); env.update(PG_INPUT_DIR=str(inp), PG_OUTPUT_DIR=str(out), PG_WORK_DIR=str(work))
        proc = subprocess.run([sys.executable, str(ROOT / "scripts" / "run.py")], env=env,
                              capture_output=True, text=True, timeout=120)
        debug = (proc.stdout, proc.stderr, (out / "result.json").read_text(encoding="utf-8")
                 if (out / "result.json").is_file() else "no result")
        assert proc.returncode == 0, debug
        result = json.loads((out / "result.json").read_text(encoding="utf-8"))
        deck = Path(result["editable_source"]); check = X.validate(deck, 6)
        assert check["ok"] and check["notes"] == 6, check
        assert X._file_sha(template) == template_sha and X._file_sha(starting) == starting_sha
        assert Path(result["self_check"]["base_deck"]) == template
        assert result["self_check"]["base_mode"] == "template_adaptation_with_starting_content"
        assert result["self_check"]["input_template_used"]
        assert not result["self_check"]["starting_deck_used"]
        assert result["self_check"]["starting_deck_used_as_content_source"]
        with zipfile.ZipFile(deck) as zf:
            after = {n: hashlib.sha256(zf.read(n)).hexdigest() for n in protected}
        assert after == protected, "protected masters/layouts/theme/original media changed"
        checks = json.loads((out / "layout_checks.json").read_text(encoding="utf-8"))
        evidence = json.loads((out / "evidence_map.json").read_text(encoding="utf-8"))
        assert checks["protected_part_preservation"]["original_media_preserved"]
        assert checks["actual_slide_count"] == checks["requested_slide_count"] == checks["batch_slides_filled"] == 6
        assert not checks["figure_number_check"]["unsupported_slide_references"] and checks["visual_bindings"]
        assert evidence["content_source_decks"] == [str(starting)]
        assert any(ev["source"] == str(starting) and "slide:" in ev["locator"] for ev in result["sources"])
        assert "dynamic_flag" in result, "dynamic output_contract field was dropped"
        details = checks["layout_selection"]
        assert len(details) == 6 and all(d["instantiated_from_layout"] for d in details)
        assert all(d["old_slide_local_shapes_cleared"] and d["layout"]["selection_reason"] for d in details)
        assert details[0]["layout"]["layout_part"].endswith("slideLayout1.xml")
        assert details[-1]["layout"]["layout_part"].endswith("slideLayout4.xml")
        result_page = next(d for d in details if d["role"] == "result")
        assert result_page["layout"]["layout_part"].endswith("slideLayout3.xml"), result_page
        assert len({d["layout"]["layout_part"] for d in details}) >= 4
        visible = X.slide_texts(deck); flattened = "\n".join(t for page in visible for t in page)
        assert "TEMPLATE_OLD" not in flattened and "OLD_LAYOUT_PROMPT" not in flattened
        assert not checks["layout_audit"]["overflow_slides"], checks["layout_audit"]["overflow_slides"]
        assert not checks["layout_audit"]["outside_slides"] and not checks["layout_audit"]["below_16pt_slides"]
        assert result_page["display_shortened"], "long result was not proactively shortened"
        result_evidence = next(s for s in evidence["slides"] if s.get("role") == "result")["evidence"][0]
        assert result_evidence["quote"] == long_result, "full original was not retained in evidence"
        media = result_page["media"]
        assert media and abs(media["source_aspect"] - media["output_aspect"]) < .002 and media["noChangeAspect"]
        if not result["self_check"]["preview_count"]:
            assert result["status"] == "partial", "missing real rendering must degrade honestly"
        else:
            assert result["self_check"]["render_page_count_ok"]

        # A blank/zero-page real layout still produces editable fallback text boxes, not copied pages.
        empty = root / "zero_slide_template.pptx"; X.generate_minimal([], empty)
        filled = root / "zero_filled.pptx"
        zero_info = X.adapt_template(empty, [{"title": "A", "bullets": ["B"], "notes": "N", "role": "title"},
                                             {"title": "C", "bullets": ["D"], "notes": "M", "role": "close"}], filled)
        assert X.validate(filled, 2)["ok"]
        assert all(d["placeholder_fallbacks"] for d in zero_info["details"])
        # The audit still catches an unadapted dense deck; adaptation above performs the repair.
        overflow = root / "overflow.pptx"; X.generate_minimal([{"title": "T", "bullets": ["长" * 2000], "notes": "N"}], overflow)
        assert X.audit_layout(overflow, 1)["overflow_slides"] == [1]
        print("Q09 SYNTH PASS", json.dumps({
            "status": result["status"], "slides": 6, "notes": 6, "protected_parts": len(protected),
            "layouts_selected": sorted({d["layout"]["layout_part"] for d in details}),
            "old_sample_text_cleared": True, "template_precedence": True,
            "long_text_shortened_with_full_evidence": True, "dynamic_contract": True,
            "preview_count": result["self_check"]["preview_count"]}, ensure_ascii=False))


if __name__ == "__main__":
    main()
