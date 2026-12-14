"""Stdlib-first PPTX editing with real template/deck preservation.

The editor starts from the supplied PPTX package, changes only presentation/slide/
notes parts, and retains masters, layouts, themes and existing media byte-for-byte.
It is not a visual renderer. Rendering is handled separately and reported honestly.
"""
from __future__ import annotations

import hashlib
import html
import os
import posixpath
import re
import struct
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (A, R, P)
for prefix, uri in (("p", P), ("a", A), ("r", R), ("", PR)):
    try:
        ET.register_namespace(prefix, uri)
    except ValueError:
        pass


def _x(value) -> str:
    return html.escape(str(value), quote=False)


def _attr(value) -> str:
    return html.escape(str(value), quote=True)


def _content_types(nslides: int, notes: bool = True) -> str:
    parts = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Default Extension="png" ContentType="image/png"/>',
        '<Default Extension="jpeg" ContentType="image/jpeg"/>',
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>',
    ]
    for i in range(1, nslides + 1):
        parts.append('<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % i)
        if notes:
            parts.append('<Override PartName="/ppt/notesSlides/notesSlide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>' % i)
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="%s">%s</Types>' % (CT, "".join(parts))


def _root_rels() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/officeDocument" Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" Type="%s/core-properties" Target="docProps/core.xml"/>'
            '</Relationships>' % (PR, R, R))


def _presentation(nslides: int) -> str:
    ids = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (255 + i, i + 10) for i in range(1, nslides + 1))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation %s saveSubsetFonts="1">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>'
            '<p:sldIdLst>%s</p:sldIdLst>'
            '<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>'
            '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
            % (NS, ids))


def _presentation_rels(nslides: int) -> str:
    rels = ['<Relationship Id="rId1" Type="%s/slideMaster" Target="slideMasters/slideMaster1.xml"/>' % R]
    rels.append('<Relationship Id="rId2" Type="%s/notesMaster" Target="notesMasters/notesMaster1.xml"/>' % R)
    rels.append('<Relationship Id="rId3" Type="%s/theme" Target="theme/theme1.xml"/>' % R)
    for i in range(1, nslides + 1):
        rels.append('<Relationship Id="rId%d" Type="%s/slide" Target="slides/slide%d.xml"/>' % (i + 10, R, i))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">%s</Relationships>' % (PR, "".join(rels)))


def _group() -> str:
    return ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')


def _clr_map() -> str:
    return ('<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
            'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>')


def _master() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster %s><p:cSld><p:spTree>%s</p:spTree></p:cSld>%s'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
            '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>' % (NS, _group(), _clr_map()))


def _master_rels() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="%s/theme" Target="../theme/theme1.xml"/>'
            '</Relationships>' % (PR, R, R))


def _layout() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout %s type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>%s</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' % (NS, _group()))


def _layout_rels() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            '</Relationships>' % (PR, R))


def _theme() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="%s" name="Minimal fallback"><a:themeElements>'
            '<a:clrScheme name="Minimal"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
            '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F2937"/></a:dk2>'
            '<a:lt2><a:srgbClr val="F8FAFC"/></a:lt2><a:accent1><a:srgbClr val="2563EB"/></a:accent1>'
            '<a:accent2><a:srgbClr val="DC2626"/></a:accent2><a:accent3><a:srgbClr val="059669"/></a:accent3>'
            '<a:accent4><a:srgbClr val="D97706"/></a:accent4><a:accent5><a:srgbClr val="7C3AED"/></a:accent5>'
            '<a:accent6><a:srgbClr val="0891B2"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
            '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
            '<a:fontScheme name="Minimal"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
            '<a:fmtScheme name="Minimal"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
            '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
            '</a:fmtScheme></a:themeElements></a:theme>' % A)


def _shape(sid: int, name: str, ph_type: str, x, y, cx, cy, lines: list[str], size: int | None = None) -> str:
    size = size or (2400 if ph_type in {"title", "ctrTitle"} else 1800)
    paras = "".join('<a:p><a:r><a:rPr lang="zh-CN" sz="%d"/><a:t>%s</a:t></a:r></a:p>' % (size, _x(line)) for line in lines)
    nvpr = '<p:nvPr><p:ph type="%s"/></p:nvPr>' % ph_type if ph_type else '<p:nvPr/>'
    return ('<p:sp %s><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            '%s</p:nvSpPr><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>%s</p:txBody></p:sp>'
            % (NS, sid, _attr(name), nvpr, x, y, cx, cy, paras))


def _slide(slide: dict) -> str:
    title = str(slide.get("title", ""))
    body = [str(b) for b in slide.get("bullets", [])]
    if slide.get("source_label"):
        body.append("来源: " + str(slide["source_label"]))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld %s><p:cSld><p:spTree>%s%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
            % (NS, _group(), _shape(2, "Title", "title", 548640, 365760, 11094720, 914400, [title]),
               _shape(3, "Content", "body", 548640, 1463040, 11094720, 4572000, body or [""])))


def _notes(slide: dict) -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:notes %s><p:cSld><p:spTree>%s%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
            % (NS, _group(), _shape(2, "Slide image", "sldImg", 1371600, 457200, 4114800, 2314580, []),
               _shape(3, "Notes", "body", 685800, 3200400, 5486400, 4572000, [str(slide.get("notes", ""))])))


def _notes_master() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notesMaster %s><p:cSld><p:spTree>%s</p:spTree></p:cSld>%s'
            '<p:notesStyle><a:lvl1pPr/></p:notesStyle></p:notesMaster>' % (NS, _group(), _clr_map()))


def _notes_master_rels() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/theme" Target="../theme/theme1.xml"/></Relationships>' % (PR, R))


def _core() -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Source-grounded academic deck</dc:title>'
            '<dc:creator>ZZU P2 skill</dc:creator></cp:coreProperties>')


def _write_package(parts: dict[str, bytes | str], out_path: Path) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = out_path.with_suffix(out_path.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts.items():
            zf.writestr(name, content.encode("utf-8") if isinstance(content, str) else content)
    os.replace(tmp, out_path)
    return out_path


def generate_minimal(slides: list[dict], out_path: Path) -> Path:
    """Fallback only when no usable input deck exists; includes real notes parts."""
    parts: dict[str, bytes | str] = {
        "[Content_Types].xml": _content_types(len(slides)), "_rels/.rels": _root_rels(),
        "ppt/presentation.xml": _presentation(len(slides)),
        "ppt/_rels/presentation.xml.rels": _presentation_rels(len(slides)),
        "ppt/slideMasters/slideMaster1.xml": _master(), "ppt/slideMasters/_rels/slideMaster1.xml.rels": _master_rels(),
        "ppt/slideLayouts/slideLayout1.xml": _layout(), "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _layout_rels(),
        "ppt/theme/theme1.xml": _theme(), "ppt/notesMasters/notesMaster1.xml": _notes_master(),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": _notes_master_rels(), "docProps/core.xml": _core(),
    }
    for i, slide in enumerate(slides, start=1):
        parts["ppt/slides/slide%d.xml" % i] = _slide(slide)
        parts["ppt/slides/_rels/slide%d.xml.rels" % i] = _slide_rels(i, "slide%d.xml" % i, True)
        parts["ppt/notesSlides/notesSlide%d.xml" % i] = _notes(slide)
        parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % i] = _notes_rels(i)
    return _write_package(parts, Path(out_path))


def _slide_rels(number: int, target_slide: str, notes: bool = False) -> str:
    items = ['<Relationship Id="rId1" Type="%s/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' % R]
    if notes:
        items.append('<Relationship Id="rId2" Type="%s/notesSlide" Target="../notesSlides/notesSlide%d.xml"/>' % (R, number))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">%s</Relationships>' % (PR, "".join(items)))


def _notes_rels(number: int, master: str = "../notesMasters/notesMaster1.xml") -> str:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/slide" Target="../slides/slide%d.xml"/>'
            '<Relationship Id="rId2" Type="%s/notesMaster" Target="%s"/></Relationships>' % (PR, R, number, R, master))


def _xml(data: bytes | str) -> ET.Element:
    return ET.fromstring(data.encode("utf-8") if isinstance(data, str) else data)


def _bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _rels_root(data: bytes | str) -> ET.Element:
    return _xml(data)


def _rel_items(root: ET.Element) -> list[ET.Element]:
    return list(root.findall("{%s}Relationship" % PR))


def _next_rid(root: ET.Element) -> str:
    used = {r.get("Id", "") for r in _rel_items(root)}
    i = 1
    while "rId%d" % i in used:
        i += 1
    return "rId%d" % i


def _add_rel(root: ET.Element, kind: str, target: str) -> str:
    rid = _next_rid(root)
    ET.SubElement(root, "{%s}Relationship" % PR, {"Id": rid, "Type": R + "/" + kind, "Target": target})
    return rid


def _resolve(source_part: str, target: str) -> str:
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target)).lstrip("/")


def _ordered_slides(parts: dict[str, bytes | str]) -> list[str]:
    pres = _xml(parts["ppt/presentation.xml"])
    rels = _rels_root(parts["ppt/_rels/presentation.xml.rels"])
    targets = {r.get("Id"): _resolve("ppt/presentation.xml", r.get("Target", ""))
               for r in _rel_items(rels) if r.get("Type", "").endswith("/slide")}
    return [targets[e.get("{%s}id" % R)] for e in pres.findall(".//{%s}sldId" % P)
            if e.get("{%s}id" % R) in targets]


def _set_override(ct: ET.Element, part: str, content_type: str) -> None:
    name = "/" + part
    for e in ct.findall("{%s}Override" % CT):
        if e.get("PartName") == name:
            e.set("ContentType", content_type)
            return
    ET.SubElement(ct, "{%s}Override" % CT, {"PartName": name, "ContentType": content_type})


def _remove_override(ct: ET.Element, part: str) -> None:
    for e in list(ct.findall("{%s}Override" % CT)):
        if e.get("PartName") == "/" + part:
            ct.remove(e)


def _shape_records(root: ET.Element) -> list[tuple[ET.Element, str, str]]:
    records = []
    for sp in root.findall(".//{%s}sp" % P):
        ph = sp.find("./{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P, P, P))
        typ = ph.get("type", "body") if ph is not None else ""
        name_el = sp.find("./{%s}nvSpPr/{%s}cNvPr" % (P, P))
        records.append((sp, typ, name_el.get("name", "") if name_el is not None else ""))
    return records


def _replace_shape_text(sp: ET.Element, lines: list[str], default_size: int) -> None:
    tx = sp.find("{%s}txBody" % P)
    if tx is None:
        tx = ET.SubElement(sp, "{%s}txBody" % P)
        ET.SubElement(tx, "{%s}bodyPr" % A, {"wrap": "square"})
        ET.SubElement(tx, "{%s}lstStyle" % A)
    old_paras = list(tx.findall("{%s}p" % A))
    ppr = old_paras[0].find("{%s}pPr" % A) if old_paras else None
    rpr = old_paras[0].find(".//{%s}rPr" % A) if old_paras else None
    for p in old_paras:
        tx.remove(p)
    for line in lines or [""]:
        p = ET.SubElement(tx, "{%s}p" % A)
        if ppr is not None:
            p.append(ET.fromstring(ET.tostring(ppr)))
        run = ET.SubElement(p, "{%s}r" % A)
        attrs = {"lang": "zh-CN"}
        if rpr is not None:
            attrs.update(rpr.attrib)
        # Fit by pagination/shortening, never by shrinking below the 16 pt contract.
        attrs["sz"] = str(max(1600, int(default_size)))
        rp = ET.SubElement(run, "{%s}rPr" % A, attrs)
        ET.SubElement(run, "{%s}t" % A).text = str(line)
        ET.SubElement(p, "{%s}endParaRPr" % A, {"lang": "zh-CN", "sz": attrs.get("sz", str(default_size))})


def _set_box(sp: ET.Element, x: int, y: int, cx: int, cy: int) -> None:
    sppr = sp.find("{%s}spPr" % P)
    if sppr is None:
        sppr = ET.Element("{%s}spPr" % P)
        sp.insert(1, sppr)
    xf = sppr.find("{%s}xfrm" % A)
    if xf is None:
        xf = ET.SubElement(sppr, "{%s}xfrm" % A)
    off = xf.find("{%s}off" % A)
    if off is None:
        off = ET.SubElement(xf, "{%s}off" % A)
    ext = xf.find("{%s}ext" % A)
    if ext is None:
        ext = ET.SubElement(xf, "{%s}ext" % A)
    off.set("x", str(x)); off.set("y", str(y)); ext.set("cx", str(cx)); ext.set("cy", str(cy))


def _slide_size(parts: dict[str, bytes | str]) -> tuple[int, int]:
    root = _xml(parts["ppt/presentation.xml"])
    sz = root.find("{%s}sldSz" % P)
    return (int(sz.get("cx", "12192000")), int(sz.get("cy", "6858000"))) if sz is not None else (12192000, 6858000)


def _append_shape_xml(root: ET.Element, xml: str) -> None:
    tree = root.find(".//{%s}spTree" % P)
    if tree is None:
        raise ValueError("slide has no shape tree")
    tree.append(_xml(xml))


def _shape_box(sp: ET.Element) -> tuple[int, int, int, int] | None:
    xf = sp.find("./{%s}spPr/{%s}xfrm" % (P, A))
    if xf is None:
        return None
    off, ext = xf.find("{%s}off" % A), xf.find("{%s}ext" % A)
    if off is None or ext is None:
        return None
    return int(off.get("x", 0)), int(off.get("y", 0)), int(ext.get("cx", 0)), int(ext.get("cy", 0))


def _layout_master(parts: dict[str, bytes | str], layout_part: str) -> str | None:
    rel_name = _rels_name(layout_part)
    if rel_name not in parts:
        return None
    for rel in _rel_items(_rels_root(parts[rel_name])):
        if rel.get("Type", "").endswith("/slideMaster"):
            return _resolve(layout_part, rel.get("Target", ""))
    return None


def _layout_placeholder_info(parts: dict[str, bytes | str], layout_part: str,
                             sp: ET.Element) -> dict | None:
    ph = sp.find("./{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P, P, P))
    if ph is None:
        return None
    name_el = sp.find("./{%s}nvSpPr/{%s}cNvPr" % (P, P))
    typ = ph.get("type"); idx = ph.get("idx"); box = _shape_box(sp); inherited = False
    master_part = _layout_master(parts, layout_part)
    if master_part and master_part in parts and (not typ or box is None):
        master = _xml(parts[master_part])
        candidates = []
        for msp, mtyp, mname in _shape_records(master):
            mph = msp.find("./{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P, P, P))
            if mph is None:
                continue
            if idx is not None and mph.get("idx") == idx:
                candidates = [(msp, mph, mtyp)]; break
            if typ and mtyp == typ:
                candidates.append((msp, mph, mtyp))
        if candidates:
            msp, mph, mtyp = candidates[0]
            if not typ:
                typ = mtyp
            if box is None:
                box = _shape_box(msp); inherited = box is not None
    return {"type": typ or "body", "idx": idx, "name": name_el.get("name", "") if name_el is not None else "",
            "box": list(box) if box else None, "geometry_inherited_from_master": inherited}


def layout_catalog(parts: dict[str, bytes | str]) -> list[dict]:
    """Describe real layout type/name/placeholders without modifying protected parts."""
    catalog = []
    names = sorted((n for n in parts if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)),
                   key=lambda n: int(re.search(r"(\d+)", n.rsplit("/", 1)[-1]).group(1)))
    for part in names:
        root = _xml(parts[part]); csld = root.find("{%s}cSld" % P)
        placeholders = []
        tree = root.find("./{%s}cSld/{%s}spTree" % (P, P))
        for sp in list(tree) if tree is not None else []:
            if sp.tag != "{%s}sp" % P:
                continue
            info = _layout_placeholder_info(parts, part, sp)
            if info:
                placeholders.append(info)
        catalog.append({"part": part, "type": root.get("type", "custom"),
                        "name": csld.get("name", "") if csld is not None else "",
                        "matching_name": root.get("matchingName", ""), "placeholders": placeholders})
    return catalog


def select_layout(catalog: list[dict], slide: dict) -> dict:
    """Select cover/body/picture/closing layouts from actual OOXML semantics."""
    role = slide.get("role", "body"); visual = bool(slide.get("image"))
    best = None
    for order, layout in enumerate(catalog):
        ltype = layout["type"].lower(); name = (layout["name"] + " " + layout["matching_name"]).lower()
        phs = {p["type"].lower() for p in layout["placeholders"]}; score = 0; reasons = []
        def award(condition, points, reason):
            nonlocal score
            if condition:
                score += points; reasons.append(reason)
        if role == "title":
            award(ltype == "title", 8, "layout type=title")
            award(any(w in name for w in ("cover", "title slide", "封面")), 10, "layout name indicates cover")
            award("ctrtitle" in phs, 5, "centered title placeholder")
            award("subtitle" in phs, 2, "subtitle placeholder")
        elif role == "close":
            award(any(w in name for w in ("closing", "thank", "end", "封底", "结束", "致谢", "谢谢")), 14,
                  "layout name indicates closing/end")
            award(ltype == "title", 3, "title-type closing fallback")
            award("ctrtitle" in phs, 3, "centered closing title")
            award(bool(phs & {"body", "obj", "subtitle"}), 2, "closing text placeholder")
        elif visual:
            award(ltype in {"picobj", "txandclipart", "twoobj"}, 7, "layout type supports picture+content")
            award(any(w in name for w in ("picture", "image", "figure", "photo", "图片", "图文", "图像")), 10,
                  "layout name indicates picture/text")
            award("pic" in phs, 9, "picture placeholder available")
            award(bool(phs & {"body", "obj"}), 4, "text placeholder beside visual")
            award(bool(phs & {"title", "ctrtitle"}), 2, "title placeholder")
        else:
            award(ltype in {"obj", "txobj", "twoobj", "twotxobj", "chartandtx", "tbl"}, 7,
                  "layout type supports body content")
            award(any(w in name for w in ("content", "text", "正文", "内容", "对象")), 6,
                  "layout name indicates body content")
            award(bool(phs & {"title", "ctrtitle"}) and bool(phs & {"body", "obj", "subtitle"}), 8,
                  "title and body placeholders available")
            award(any(w in name for w in ("closing", "thank", "封底", "结束", "致谢")), -8,
                  "avoid closing layout for body")
        if best is None or score > best["score"]:
            best = {"layout": layout, "score": score, "reasons": reasons, "order": order}
    if best is None:
        raise ValueError("template has no real slideLayout parts")
    reason = "; ".join(best["reasons"]) or "no semantic match; deterministic first usable layout fallback"
    return {"layout_part": best["layout"]["part"], "layout_name": best["layout"]["name"],
            "layout_type": best["layout"]["type"], "layout_placeholders": best["layout"]["placeholders"],
            "selection_score": best["score"], "selection_reason": reason,
            "semantic_fallback": not bool(best["reasons"]), "_layout": best["layout"]}


def _instantiate_layout(parts: dict[str, bytes | str], selection: dict,
                        width: int, height: int) -> bytes:
    """Create slide-local placeholder instances; never copy an old sample slide."""
    layout_part = selection["layout_part"]; layout = _xml(parts[layout_part])
    root = _xml(('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<p:sld %s><p:cSld><p:spTree>%s</p:spTree></p:cSld>'
                 '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>') % (NS, _group()))
    target_tree = root.find("./{%s}cSld/{%s}spTree" % (P, P))
    source_tree = layout.find("./{%s}cSld/{%s}spTree" % (P, P))
    sid = 2
    for sp in list(source_tree) if source_tree is not None else []:
        if sp.tag != "{%s}sp" % P:
            continue
        info = _layout_placeholder_info(parts, layout_part, sp)
        if not info or info["type"] in {"dt", "ftr", "sldNum", "sldImg"}:
            continue
        clone = ET.fromstring(ET.tostring(sp))
        ph = clone.find("./{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P, P, P))
        if ph is not None and ph.get("type") is None:
            ph.set("type", info["type"])
        if info.get("box"):
            _set_box(clone, *info["box"])
        # Layout sample/prompt text is not content: instantiate an empty paragraph.
        _replace_shape_text(clone, [""], 2400 if info["type"] in {"title", "ctrTitle"} else 1800)
        cnv = clone.find("./{%s}nvSpPr/{%s}cNvPr" % (P, P))
        if cnv is not None:
            cnv.set("id", str(sid)); sid += 1
        target_tree.append(clone)
    return _bytes(root)


def _weight(text: str) -> float:
    return sum(1.0 if ord(c) > 255 else .55 for c in str(text))


def _line_count(text: str, chars_per_line: float) -> int:
    return max(1, int((_weight(text) + chars_per_line - .0001) // chars_per_line)) if text else 1


def _truncate_weighted(text: str, capacity: float) -> str:
    if _weight(text) <= capacity:
        return text
    out = []; used = 0.0; allowance = max(0.0, capacity - 1.0)
    for char in text:
        w = 1.0 if ord(char) > 255 else .55
        if used + w > allowance:
            break
        out.append(char); used += w
    return "".join(out).rstrip() + "…"


def _fit_paragraphs(sp: ET.Element, paragraphs: list[str], size: int) -> tuple[list[str], dict]:
    box = _shape_box(sp)
    if not box:
        return paragraphs, {"measurable": False, "shortened": False}
    available_pt = box[3] / 12700; cpl = max(1.0, box[2] / 12700 / size)
    max_lines = max(1, int((available_pt - 8) // (size * 1.18)))
    paras = [str(p) for p in paragraphs if str(p) != ""] or [""]
    if len(paras) > max_lines:
        paras = [" | ".join(paras)]
    fitted = []; remaining = max_lines; shortened = False
    for i, text in enumerate(paras):
        reserve = len(paras) - i - 1
        allowed = max(1, remaining - reserve)
        needed = _line_count(text, cpl)
        if needed > allowed:
            text = _truncate_weighted(text, allowed * cpl); shortened = True; needed = allowed
        fitted.append(text); remaining = max(0, remaining - needed)
    return fitted, {"measurable": True, "shortened": shortened, "max_lines": max_lines,
                    "weighted_characters_per_line": round(cpl, 2), "font_pt": size,
                    "policy": "layout-aware display shortening; full source quote remains in evidence"}


def _fill_slide(data: bytes | str, slide: dict, width: int, height: int,
                has_picture_placeholder: bool = False) -> tuple[bytes, list[str], dict]:
    root = _xml(data); records = _shape_records(root)
    title_sp = next((sp for sp, typ, name in records if typ in {"title", "ctrTitle"} or "title" in name.lower()), None)
    body_sp = next((sp for sp, typ, name in records if sp is not title_sp and
                    (typ in {"body", "obj", "subTitle"} or "content" in name.lower())), None)
    warnings = []; fit = {}
    title_lines = [str(slide.get("title", ""))]
    if title_sp is None:
        title_sp = _xml(_shape(900, "Generated title", "", int(width*.05), int(height*.06), int(width*.9), int(height*.13), title_lines))
        root.find(".//{%s}spTree" % P).append(title_sp)
        warnings.append("no suitable title placeholder; generated editable non-placeholder title text box")
    else:
        if not _shape_box(title_sp):
            _set_box(title_sp, int(width*.05), int(height*.06), int(width*.9), int(height*.13))
            warnings.append("title placeholder geometry unavailable; slide-local fallback geometry applied")
    title_lines, fit["title"] = _fit_paragraphs(title_sp, title_lines, 2400)
    _replace_shape_text(title_sp, title_lines, 2400)
    raw = [str(b) for b in slide.get("bullets", [])]
    # Wrapped fragments of one claim become one paragraph; separate claims remain separated.
    content = ("".join(raw) if slide.get("evidence") else "；".join(raw)) if raw else ""
    lines = [content] if content else []
    source = "来源: " + str(slide["source_label"]) if slide.get("source_label") else ""
    if source:
        lines.append(source)
    body_w = int(width * (.9 if has_picture_placeholder or not slide.get("image") else .46))
    if body_sp is None:
        body_sp = _xml(_shape(901, "Generated content", "", int(width*.05), int(height*.23), body_w, int(height*.65), lines or [""]))
        root.find(".//{%s}spTree" % P).append(body_sp)
        warnings.append("no suitable body placeholder; generated editable non-placeholder body text box")
    else:
        if slide.get("image") and not has_picture_placeholder:
            _set_box(body_sp, int(width*.05), int(height*.23), body_w, int(height*.62))
        elif not _shape_box(body_sp):
            _set_box(body_sp, int(width*.05), int(height*.23), body_w, int(height*.65))
            warnings.append("body placeholder geometry unavailable; slide-local fallback geometry applied")
    fitted, fit["body"] = _fit_paragraphs(body_sp, lines or [""], 1800)
    _replace_shape_text(body_sp, fitted, 1800)
    slide["display_title"] = title_lines[0] if title_lines else ""
    slide["display_bullets"] = fitted
    slide["display_shortened"] = bool(fit["title"].get("shortened") or fit["body"].get("shortened"))
    slide["display_fit"] = fit
    if slide["display_shortened"]:
        warnings.append("text display shortened to fit at >=16 pt; full original remains in evidence")
    return _bytes(root), warnings, fit


def _image_size(path: Path) -> tuple[int, int]:
    try:
        from PIL import Image  # optional, already available in some runtimes
        with Image.open(path) as im:
            return im.width, im.height
    except Exception:
        pass
    data = path.read_bytes()[:32]
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        return struct.unpack(">II", data[16:24])
    return 4, 3


def _add_picture(parts: dict[str, bytes | str], slide_part: str, image: Path, width: int, height: int,
                 box: tuple[int, int, int, int] | None = None) -> dict:
    image = Path(image); image_bytes = image.read_bytes()
    ext = image.suffix.lower().lstrip(".") or "png"
    if ext == "jpg":
        ext = "jpeg"
    slide_no = int(re.search(r"(\d+)", slide_part.rsplit("/", 1)[-1]).group(1))
    safe_name = re.sub(r"[^A-Za-z0-9_.-]", "_", image.name)
    media = "ppt/media/evidence_slide%d_%s" % (slide_no, safe_name)
    if media in parts:
        media = "ppt/media/evidence_slide%d_%s_%s" % (slide_no, hashlib.sha1(image_bytes).hexdigest()[:10], safe_name)
        suffix = 2
        while media in parts:
            media = "ppt/media/evidence_slide%d_%s_%d_%s" % (slide_no, hashlib.sha1(image_bytes).hexdigest()[:10], suffix, safe_name)
            suffix += 1
    parts[media] = image_bytes
    rel_name = "ppt/slides/_rels/" + slide_part.rsplit("/", 1)[-1] + ".rels"
    rels = _rels_root(parts.get(rel_name, '<?xml version="1.0"?><Relationships xmlns="%s"/>' % PR))
    rid = _add_rel(rels, "image", "../media/" + media.rsplit("/", 1)[-1])
    parts[rel_name] = _bytes(rels)
    ct = _xml(parts["[Content_Types].xml"])
    defaults = {e.get("Extension", "").lower() for e in ct.findall("{%s}Default" % CT)}
    if ext not in defaults:
        ET.SubElement(ct, "{%s}Default" % CT, {"Extension": ext, "ContentType": "image/" + ext})
    parts["[Content_Types].xml"] = _bytes(ct)
    iw, ih = _image_size(image)
    box_x, box_y, box_w, box_h = box or (int(width*.55), int(height*.25), int(width*.4), int(height*.57))
    scale = min(box_w / iw, box_h / ih)
    cx, cy = max(1, int(iw*scale)), max(1, int(ih*scale))
    x, y = box_x + (box_w-cx)//2, box_y + (box_h-cy)//2
    pic = ('<p:pic %s><p:nvPicPr><p:cNvPr id="950" name="Evidence %s"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
           '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
           '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>') % (NS, _attr(image.name), rid, x, y, cx, cy)
    root = _xml(parts[slide_part]); _append_shape_xml(root, pic); parts[slide_part] = _bytes(root)
    return {"part": media, "source": str(image), "source_pixels": [iw, ih], "container": [box_x, box_y, box_w, box_h],
            "output_extent": [cx, cy], "source_aspect": round(iw/ih, 6), "output_aspect": round(cx/cy, 6),
            "noChangeAspect": True, "container_from_layout_picture_placeholder": bool(box)}


def _ensure_notes_master(parts: dict[str, bytes | str], pres: ET.Element, prels: ET.Element, ct: ET.Element) -> str:
    for r in _rel_items(prels):
        if r.get("Type", "").endswith("/notesMaster"):
            return _resolve("ppt/presentation.xml", r.get("Target", ""))
    master = "ppt/notesMasters/notesMaster1.xml"
    parts[master] = _notes_master()
    parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _notes_master_rels()
    rid = _add_rel(prels, "notesMaster", "notesMasters/notesMaster1.xml")
    lst = pres.find("{%s}notesMasterIdLst" % P)
    if lst is None:
        lst = ET.Element("{%s}notesMasterIdLst" % P)
        pres.insert(1, lst)
    ET.SubElement(lst, "{%s}notesMasterId" % P, {"{%s}id" % R: rid})
    _set_override(ct, master, "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml")
    return master


def _set_notes(parts: dict[str, bytes | str], slide_part: str, slide: dict, master_part: str, ct: ET.Element) -> str:
    number = int(re.search(r"(\d+)", slide_part.rsplit("/", 1)[-1]).group(1))
    note = "ppt/notesSlides/notesSlide%d.xml" % number
    rel_name = "ppt/slides/_rels/" + slide_part.rsplit("/", 1)[-1] + ".rels"
    rels = _rels_root(parts.get(rel_name, '<?xml version="1.0"?><Relationships xmlns="%s"/>' % PR))
    for r in list(_rel_items(rels)):
        if r.get("Type", "").endswith("/notesSlide"):
            rels.remove(r)
    _add_rel(rels, "notesSlide", "../notesSlides/notesSlide%d.xml" % number)
    parts[rel_name] = _bytes(rels)
    parts[note] = _notes(slide)
    master_target = posixpath.relpath(master_part, "ppt/notesSlides")
    parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % number] = _notes_rels(number, master_target)
    _set_override(ct, note, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
    return note


def _strip_duplicate_samples(data: bytes | str) -> bytes:
    root = _xml(data)
    tree = root.find(".//{%s}spTree" % P)
    if tree is not None:
        for child in list(tree):
            if child.tag in {"{%s}pic" % P, "{%s}graphicFrame" % P}:
                tree.remove(child)
    return _bytes(root)


def adapt_template(template: Path, slides: list[dict], out_path: Path) -> dict:
    """Build exactly N pages from real layout placeholders; old slide samples are discarded."""
    template, out_path = Path(template), Path(out_path)
    inspection = inspect_template(template)
    if not inspection["usable"]:
        raise ValueError("input deck is not usable: " + inspection["note"])
    with zipfile.ZipFile(template) as zin:
        parts: dict[str, bytes | str] = {n: zin.read(n) for n in zin.namelist()}
    original_parts = dict(parts); catalog = layout_catalog(parts)
    if not catalog:
        raise ValueError("template has no slide layout for new pages")
    pres = _xml(parts["ppt/presentation.xml"]); prels = _rels_root(parts["ppt/_rels/presentation.xml.rels"])
    ct = _xml(parts["[Content_Types].xml"]); sld_lst = pres.find("{%s}sldIdLst" % P)
    if sld_lst is None:
        sld_lst = ET.SubElement(pres, "{%s}sldIdLst" % P)
    ordered = _ordered_slides(parts); warnings = []
    max_part = max([int(re.search(r"(\d+)", n.rsplit("/", 1)[-1]).group(1)) for n in parts
                    if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)] or [0])
    max_sid = max([int(e.get("id", "255")) for e in sld_lst.findall("{%s}sldId" % P)] or [255])
    while len(ordered) < len(slides):
        max_part += 1; max_sid += 1; new_part = "ppt/slides/slide%d.xml" % max_part
        rid = _add_rel(prels, "slide", "slides/slide%d.xml" % max_part)
        ET.SubElement(sld_lst, "{%s}sldId" % P, {"id": str(max_sid), "{%s}id" % R: rid})
        _set_override(ct, new_part, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
        ordered.append(new_part)
    while len(ordered) > len(slides):
        part = ordered[-1]; number = int(re.search(r"(\d+)", part.rsplit("/", 1)[-1]).group(1))
        for e in list(sld_lst.findall("{%s}sldId" % P)):
            rid = e.get("{%s}id" % R)
            rel = next((r for r in _rel_items(prels) if r.get("Id") == rid), None)
            if rel is not None and _resolve("ppt/presentation.xml", rel.get("Target", "")) == part:
                sld_lst.remove(e); prels.remove(rel)
        for name in (part, "ppt/slides/_rels/slide%d.xml.rels" % number,
                     "ppt/notesSlides/notesSlide%d.xml" % number,
                     "ppt/notesSlides/_rels/notesSlide%d.xml.rels" % number):
            parts.pop(name, None); _remove_override(ct, name)
        ordered.pop()
    width, height = _slide_size(parts); master = _ensure_notes_master(parts, pres, prels, ct); details = []
    for i, (part, slide) in enumerate(zip(ordered, slides), start=1):
        selection = select_layout(catalog, slide)
        # Re-instantiate even pre-existing pages so every old local text/picture/chart is cleared.
        parts[part] = _instantiate_layout(parts, selection, width, height)
        rel_name = _rels_name(part)
        rels = _xml('<?xml version="1.0"?><Relationships xmlns="%s"/>' % PR)
        _add_rel(rels, "slideLayout", posixpath.relpath(selection["layout_part"], "ppt/slides"))
        parts[rel_name] = _bytes(rels)
        picture = next((p for p in selection["layout_placeholders"] if p["type"] == "pic" and p.get("box")), None)
        data, w, fit = _fill_slide(parts[part], slide, width, height, bool(picture))
        parts[part] = data; warnings.extend("slide %d: %s" % (i, x) for x in w)
        media = (_add_picture(parts, part, Path(slide["image"]), width, height, tuple(picture["box"]) if picture else None)
                 if slide.get("image") else None)
        note = _set_notes(parts, part, slide, master, ct)
        public_selection = {k: v for k, v in selection.items() if k != "_layout"}
        details.append({"slide": part, "page": i, "role": slide.get("role", "body"),
                        "instantiated_from_layout": True, "old_slide_local_shapes_cleared": True,
                        "layout": public_selection, "placeholder_fallbacks": w, "display_fit": fit,
                        "display_shortened": slide.get("display_shortened", False), "notes": note, "media": media})
    parts["ppt/presentation.xml"] = _bytes(pres); parts["ppt/_rels/presentation.xml.rels"] = _bytes(prels)
    parts["[Content_Types].xml"] = _bytes(ct); _write_package(parts, out_path)
    preserved = preservation_report(original_parts, out_path)
    if preserved["missing"] or preserved["changed"]:
        raise ValueError("template preservation failed: %s" % preserved)
    return {"filled_slides": len(ordered), "requested": len(slides), "source_slides": inspection["slides"],
            "details": details, "layout_catalog": catalog, "template": str(template), "template_sha256": _file_sha(template),
            "output_sha256": _file_sha(out_path), "preservation": preserved,
            "warning": "; ".join(sorted(set(warnings)))}


def _file_sha(path: Path) -> str:
    h = hashlib.sha256()
    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def preservation_report(original_parts: dict[str, bytes | str], output: Path) -> dict:
    protected = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "ppt/media/")
    with zipfile.ZipFile(output) as zf:
        current = {n: zf.read(n) for n in zf.namelist()}
    names = [n for n, data in original_parts.items() if n.startswith(protected) and not n.endswith("/")]
    return {"protected_parts": len(names), "missing": [n for n in names if n not in current],
            "changed": [n for n in names if n in current and current[n] != original_parts[n]],
            "original_media_preserved": all(n in current and current[n] == original_parts[n]
                                             for n in names if n.startswith("ppt/media/"))}


def inspect_template(path: Path | None) -> dict:
    if path is None or not Path(path).is_file() or not zipfile.is_zipfile(path):
        return {"usable": False, "note": "template/deck missing or not a zip/pptx"}
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        parts = {n: zf.read(n) for n in names if n in {"ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"}}
    try:
        slide_count = len(_ordered_slides(parts))
    except Exception:
        slide_count = len([n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)])
    masters = [n for n in names if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", n)]
    layouts = [n for n in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)]
    themes = [n for n in names if re.fullmatch(r"ppt/theme/theme\d+\.xml", n)]
    media = [n for n in names if n.startswith("ppt/media/") and not n.endswith("/")]
    return {"usable": bool(masters and layouts), "slides": slide_count, "masters": len(masters),
            "layouts": len(layouts), "themes": len(themes), "media": len(media),
            "note": "inspected from actual package parts" if masters and layouts else "master/layout missing"}


def _rels_name(part: str) -> str:
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def validate(path: Path, expected_slides: int | None = None) -> dict:
    """Validate package XML, relationships, layout links and presentation slide count."""
    path = Path(path); errors = []
    if not path.is_file() or not zipfile.is_zipfile(path):
        return {"ok": False, "errors": ["not a zip/pptx"], "slides": 0}
    with zipfile.ZipFile(path) as zf:
        parts = {n: zf.read(n) for n in zf.namelist()}
    for required in ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
        if required not in parts:
            errors.append("missing " + required)
    if errors:
        return {"ok": False, "errors": errors, "slides": 0}
    for name, data in parts.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                ET.fromstring(data)
            except ET.ParseError as exc:
                errors.append("bad XML %s: %s" % (name, exc))
    try:
        ordered = _ordered_slides(parts)
    except Exception as exc:
        ordered = []; errors.append("invalid presentation slide list: %s" % exc)
    if expected_slides is not None and len(ordered) != expected_slides:
        errors.append("presentation has %d slides, expected %d" % (len(ordered), expected_slides))
    for rel_name, data in parts.items():
        if not rel_name.endswith(".rels"):
            continue
        if rel_name == "_rels/.rels":
            source = ""
        else:
            source = rel_name.replace("/_rels/", "/")[:-5]
        try:
            rr = _rels_root(data)
            for r in _rel_items(rr):
                if r.get("TargetMode") == "External":
                    continue
                target = _resolve(source, r.get("Target", ""))
                if target not in parts:
                    errors.append("unresolved %s -> %s" % (rel_name, target))
        except Exception as exc:
            errors.append("bad relationships %s: %s" % (rel_name, exc))
    for slide in ordered:
        rel_name = _rels_name(slide)
        rr = _rels_root(parts.get(rel_name, b"<Relationships xmlns='%s'/>" % PR.encode()))
        if not any(r.get("Type", "").endswith("/slideLayout") for r in _rel_items(rr)):
            errors.append("slide lacks layout relationship: " + slide)
    linked_notes = []
    for slide in ordered:
        rel_name = _rels_name(slide)
        rr = _rels_root(parts.get(rel_name, b"<Relationships xmlns='%s'/>" % PR.encode()))
        for r in _rel_items(rr):
            if r.get("Type", "").endswith("/notesSlide"):
                target = _resolve(slide, r.get("Target", ""))
                if target in parts:
                    linked_notes.append(target)
    notes = len(linked_notes)
    if notes != len(ordered):
        errors.append("linked notes count %d differs from slide count %d" % (notes, len(ordered)))
    return {"ok": not errors, "errors": errors, "slides": len(ordered), "notes": notes}


def slide_texts(path: Path) -> list[list[str]]:
    """Return visible text per presentation-ordered slide for real before/after diffs."""
    with zipfile.ZipFile(path) as zf:
        parts = {n: zf.read(n) for n in zf.namelist()}
    return [[t.text or "" for t in _xml(parts[name]).findall(".//{%s}t" % A)] for name in _ordered_slides(parts)]


def audit_layout(path: Path, expected_slides: int | None = None) -> dict:
    """Conservative geometry/overflow/minimum-font heuristic; never substitutes for rendering."""
    with zipfile.ZipFile(path) as zf:
        parts = {n: zf.read(n) for n in zf.namelist()}
    width, height = _slide_size(parts); ordered = _ordered_slides(parts); pages = []
    for idx, name in enumerate(ordered, start=1):
        root = _xml(parts[name]); shapes = []; layout_part = None
        rel_name = _rels_name(name)
        if rel_name in parts:
            for rel in _rel_items(_rels_root(parts[rel_name])):
                if rel.get("Type", "").endswith("/slideLayout"):
                    layout_part = _resolve(name, rel.get("Target", ""))
        for sp, typ, shape_name in _shape_records(root):
            texts = [t.text or "" for t in sp.findall(".//{%s}t" % A)]
            box = _shape_box(sp)
            sizes = [int(r.get("sz")) / 100 for r in sp.findall(".//{%s}rPr" % A) if r.get("sz", "").isdigit()]
            font = max(sizes or ([24] if typ in {"title", "ctrTitle"} else [18]))
            minimum = min(sizes) if sizes else font
            if box is None:
                shapes.append({"shape": shape_name, "geometry": "inherited/unresolved; overflow not measurable",
                               "font_pt_max": font, "font_pt_min": minimum, "below_16pt": minimum < 16})
                continue
            x, y, cx, cy = box; chars_per_line = max(1.0, cx / 12700 / font); lines = 0
            for para in sp.findall("./{%s}txBody/{%s}p" % (P, A)):
                text = "".join(t.text or "" for t in para.findall(".//{%s}t" % A))
                lines += _line_count(text, chars_per_line)
            lines = max(1, lines)
            needed = lines * font * 1.18 + 8; available = cy / 12700
            outside = x < 0 or y < 0 or x+cx > width or y+cy > height
            overflow = any(texts) and needed > available * 1.08
            shapes.append({"shape": shape_name, "outside_slide": outside, "overflow_risk": overflow,
                           "font_pt_max": font, "font_pt_min": minimum, "below_16pt": minimum < 16,
                           "estimated_height_pt": round(needed, 1), "available_height_pt": round(available, 1),
                           "estimated_lines": lines, "characters": sum(map(len, texts))})
        pages.append({"slide": idx, "part": name, "layout_part": layout_part, "shapes": shapes,
                      "overflow_risk": any(s.get("overflow_risk") for s in shapes),
                      "outside_slide": any(s.get("outside_slide") for s in shapes),
                      "below_16pt": any(s.get("below_16pt") for s in shapes)})
    return {"ok": len(ordered) == (expected_slides if expected_slides is not None else len(ordered))
            and not any(p["overflow_risk"] or p["outside_slide"] or p["below_16pt"] for p in pages),
            "slide_size": [width, height], "slides": pages,
            "overflow_slides": [p["slide"] for p in pages if p["overflow_risk"]],
            "outside_slides": [p["slide"] for p in pages if p["outside_slide"]],
            "below_16pt_slides": [p["slide"] for p in pages if p["below_16pt"]],
            "note": "heuristic only; shortening is attempted before audit; inspect actual PDF/PNG when available"}
