#!/usr/bin/env python3
"""
工业手册 DOCX 样式精修后处理脚本（零第三方依赖，纯 Python 标准库 OOXML 操作）
自动完成：
1. 统一中文字体（微软雅黑 / Arial）、标题层级（深蓝 + 章前自动分页）、中文目录标题；
2. 表格美化：100% 宽度、浅灰边框、深蓝白字表头、跨页自动重复表头（tblHeader）、斑马纹、防跨页断行；
3. 四级安全警示块（说明 / 注意 / 警告 / 危险）：彩色粗左边框 + 淡色底纹 + 连续段落合并成块；
4. 自动插入品牌封面页（首页无页眉页脚）、运行页眉、带自动页码的页脚、版权封底页；
5. 开启 Word 打开时自动更新目录域（updateFields）。
"""

import argparse
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

# 复用 render_cover.py 的 antora.yml 解析逻辑
sys.path.insert(0, str(Path(__file__).resolve().parent))
from render_cover import parse_antora_attributes

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"

# 预先注册常用 OOXML 命名空间，防止序列化时退化为 ns0/ns1
for prefix, uri in [
    ("w", W_NS),
    ("r", R_NS),
    ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
    ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
    ("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
    ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
    ("w14", "http://schemas.microsoft.com/office/word/2010/wordml"),
    ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"),
    ("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"),
    ("m", "http://schemas.openxmlformats.org/officeDocument/2006/math"),
    ("v", "urn:schemas-microsoft-com:vml"),
    ("o", "urn:schemas-microsoft-com:office:office"),
]:
    ET.register_namespace(prefix, uri)


def w_el(tag: str, attrib: dict[str, str] | None = None, text: str | None = None) -> ET.Element:
    el = ET.Element(W + tag, {W + k: v for k, v in (attrib or {}).items()})
    if text is not None:
        el.text = text
    return el


def set_fonts(rPr: ET.Element, east_asia: str = "Microsoft YaHei", ascii_font: str = "Arial") -> None:
    rf = rPr.find(W + "rFonts")
    if rf is None:
        rf = ET.SubElement(rPr, W + "rFonts")
    rf.attrib.clear()
    rf.set(W + "ascii", ascii_font)
    rf.set(W + "hAnsi", ascii_font)
    rf.set(W + "eastAsia", east_asia)
    rf.set(W + "cs", ascii_font)


def set_color(rPr: ET.Element, hex_color: str) -> None:
    c = rPr.find(W + "color")
    if c is None:
        c = ET.SubElement(rPr, W + "color")
    c.attrib.clear()
    c.set(W + "val", hex_color)


def set_size(rPr: ET.Element, half_pts: int) -> None:
    for tag in ("sz", "szCs"):
        el = rPr.find(W + tag)
        if el is None:
            el = ET.SubElement(rPr, W + tag)
        el.attrib.clear()
        el.set(W + "val", str(half_pts))


def set_bold(rPr: ET.Element, enabled: bool = True) -> None:
    for tag in ("b", "bCs"):
        el = rPr.find(W + tag)
        if enabled:
            if el is None:
                ET.SubElement(rPr, W + tag)
            else:
                el.attrib.clear()
        elif el is not None:
            rPr.remove(el)


def ensure_child(parent: ET.Element, tag: str) -> ET.Element:
    el = parent.find(W + tag)
    if el is None:
        el = ET.SubElement(parent, W + tag)
    return el


def update_styles_xml(raw_bytes: bytes) -> bytes:
    root = ET.fromstring(raw_bytes)
    styles_by_id = {st.get(W + "styleId"): st for st in root.findall(W + "style")}

    # 默认字体（docDefaults）设为中文微软雅黑 + Arial
    doc_defaults = ensure_child(root, "docDefaults")
    rPr_def = ensure_child(ensure_child(doc_defaults, "rPrDefault"), "rPr")
    set_fonts(rPr_def)
    set_size(rPr_def, 21)  # 10.5pt 五号
    set_color(rPr_def, "1F2937")

    # 正文类样式
    for sid in ("Normal", "BodyText", "FirstParagraph", "Compact"):
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "after", "100" if sid != "Compact" else "40")
        sp.set(W + "line", "320")  # ~1.33 倍行距
        sp.set(W + "lineRule", "auto")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 21)
        set_color(rPr, "1F2937")

    # 各级标题样式
    heading_cfg = {
        "Heading1": {"sz": 34, "color": "0F2B5B", "before": "240", "after": "160", "pageBreak": True, "underline": True},
        "Heading2": {"sz": 27, "color": "0F2B5B", "before": "260", "after": "120", "pageBreak": False, "underline": False},
        "Heading3": {"sz": 23, "color": "1E3A8A", "before": "200", "after": "80", "pageBreak": False, "underline": False},
        "TOCHeading": {"sz": 32, "color": "0F2B5B", "before": "120", "after": "180", "pageBreak": True, "underline": True},
    }
    for sid, cfg in heading_cfg.items():
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "keepNext")
        ensure_child(pPr, "keepLines")
        if cfg["pageBreak"]:
            ensure_child(pPr, "pageBreakBefore")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", cfg["before"])
        sp.set(W + "after", cfg["after"])
        if cfg["underline"]:
            pBdr = ensure_child(pPr, "pBdr")
            bot = ensure_child(pBdr, "bottom")
            bot.set(W + "val", "single")
            bot.set(W + "sz", "12")
            bot.set(W + "space", "4")
            bot.set(W + "color", "2563EB")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, cfg["sz"])
        set_color(rPr, cfg["color"])
        set_bold(rPr, True)

    # 图题与表题样式（居中灰色 9.5pt）
    for sid in ("ImageCaption", "TableCaption", "Caption"):
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        jc = ensure_child(pPr, "jc")
        jc.set(W + "val", "center")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "80")
        sp.set(W + "after", "140")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 19)
        set_color(rPr, "475569")

    # 四级安全警示块样式（说明 / 注意 / 警告 / 危险）
    admon_specs = {
        "AdmonitionNote":    ("1E3A8A", "EFF6FF"),
        "AdmonitionCaution": ("CA8A04", "FEFCE8"),
        "AdmonitionWarning": ("EA580C", "FFF7ED"),
        "AdmonitionDanger":  ("DC2626", "FEF2F2"),
    }
    for sid, (border_hex, fill_hex) in admon_specs.items():
        st = styles_by_id.get(sid)
        if st is None:
            st = ET.SubElement(root, W + "style", {W + "type": "paragraph", W + "styleId": sid})
            ET.SubElement(st, W + "name", {W + "val": sid})
            ET.SubElement(st, W + "basedOn", {W + "val": "Normal"})
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "keepLines")
        ensure_child(pPr, "contextualSpacing")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "120")
        sp.set(W + "after", "120")
        sp.set(W + "line", "300")
        sp.set(W + "lineRule", "auto")
        ind = ensure_child(pPr, "ind")
        ind.set(W + "left", "200")
        ind.set(W + "right", "160")
        pBdr = ensure_child(pPr, "pBdr")
        for side, sz, clr in [
            ("left", "24", border_hex),
            ("top", "4", "E2E8F0"),
            ("bottom", "4", "E2E8F0"),
            ("right", "4", "E2E8F0"),
        ]:
            b = ensure_child(pBdr, side)
            b.set(W + "val", "single")
            b.set(W + "sz", sz)
            b.set(W + "space", "8")
            b.set(W + "color", clr)
        shd = ensure_child(pPr, "shd")
        shd.set(W + "val", "clear")
        shd.set(W + "color", "auto")
        shd.set(W + "fill", fill_hex)
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 20)
        set_color(rPr, "1F2937")

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def make_para(
    text: str,
    *,
    sz: int = 21,
    color: str = "1F2937",
    bold: bool = False,
    align: str = "left",
    before: int = 0,
    after: int = 120,
    bottom_border: tuple[str, str] | None = None,
) -> ET.Element:
    p = w_el("p")
    pPr = ET.SubElement(p, W + "pPr")
    ET.SubElement(pPr, W + "jc", {W + "val": align})
    ET.SubElement(pPr, W + "spacing", {W + "before": str(before), W + "after": str(after), W + "line": "320", W + "lineRule": "auto"})
    if bottom_border:
        b_sz, b_clr = bottom_border
        pBdr = ET.SubElement(pPr, W + "pBdr")
        ET.SubElement(pBdr, W + "bottom", {W + "val": "single", W + "sz": b_sz, W + "space": "6", W + "color": b_clr})
    r = ET.SubElement(p, W + "r")
    rPr = ET.SubElement(r, W + "rPr")
    set_fonts(rPr)
    set_size(rPr, sz)
    set_color(rPr, color)
    if bold:
        set_bold(rPr, True)
    t = ET.SubElement(r, W + "t")
    t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    return p


def make_page_break() -> ET.Element:
    p = w_el("p")
    r = ET.SubElement(p, W + "r")
    ET.SubElement(r, W + "br", {W + "type": "page"})
    return p


def build_cover_paragraphs(attrs: dict[str, str]) -> list[ET.Element]:
    company = attrs.get("company-name", "")
    title = attrs.get("book-title", "")
    product = attrs.get("product-name", "")
    sys_code = attrs.get("system-code", "")
    sw_ver = attrs.get("sw-version", "")
    doc_ver = attrs.get("doc-version", "")
    website = attrs.get("company-website", "")

    return [
        make_para(company, sz=32, color="0F2B5B", bold=True, align="left", before=200, after=80, bottom_border=("18", "2563EB")),
        make_para("智能制造控制系统技术文档", sz=20, color="64748B", align="left", before=60, after=2200),
        make_para(product, sz=44, color="2563EB", bold=True, align="left", before=0, after=120),
        make_para(title, sz=42, color="0F2B5B", bold=True, align="left", before=0, after=480),
        make_para(f"系统代号：{sys_code}", sz=24, color="334155", align="left", before=0, after=100),
        make_para(f"软件版本号：{sw_ver}", sz=24, color="334155", align="left", before=0, after=100),
        make_para(f"文档版本：{doc_ver}", sz=24, color="334155", align="left", before=0, after=2600),
        make_para(website, sz=18, color="64748B", align="left", before=0, after=0, bottom_border=("6", "E2E8F0")),
    ]


def build_back_cover_paragraphs(attrs: dict[str, str]) -> list[ET.Element]:
    company = attrs.get("company-name", "")
    full_name = attrs.get("company-full-name", company)
    website = attrs.get("company-website", "")

    return [
        make_page_break(),
        make_para(f"{full_name} 版权所有", sz=18, color="64748B", align="left", before=200, after=3200),
        make_para(company, sz=48, color="0F2B5B", bold=True, align="center", before=0, after=3600),
        make_para(full_name, sz=22, color="0F2B5B", bold=True, align="left", before=0, after=80, bottom_border=("6", "E2E8F0")),
        make_para(f"官方网址：{website}", sz=19, color="475569", align="left", before=80, after=60),
        make_para("技术支持：400-000-0000", sz=19, color="475569", align="left", before=0, after=0),
    ]


def style_tables(body: ET.Element) -> None:
    for tbl in body.findall(".//" + W + "tbl"):
        tblPr = ensure_child(tbl, "tblPr")
        tblW = ensure_child(tblPr, "tblW")
        tblW.set(W + "w", "5000")
        tblW.set(W + "type", "pct")

        # 完整细边框
        bdr = ensure_child(tblPr, "tblBorders")
        bdr.clear()
        for side, clr in [
            ("top", "CBD5E1"),
            ("bottom", "CBD5E1"),
            ("left", "CBD5E1"),
            ("right", "CBD5E1"),
            ("insideH", "E2E8F0"),
            ("insideV", "E2E8F0"),
        ]:
            ET.SubElement(bdr, W + side, {W + "val": "single", W + "sz": "4", W + "space": "0", W + "color": clr})

        # 单元格内边距
        mar = ensure_child(tblPr, "tblCellMar")
        mar.clear()
        for side, val in [("top", "100"), ("bottom", "100"), ("left", "140"), ("right", "140")]:
            ET.SubElement(mar, W + side, {W + "w": val, W + "type": "dxa"})

        rows = tbl.findall(W + "tr")
        for idx, tr in enumerate(rows):
            trPr = ensure_child(tr, "trPr")
            ensure_child(trPr, "cantSplit")
            is_header = idx == 0
            if is_header:
                ensure_child(trPr, "tblHeader")

            for tc in tr.findall(W + "tc"):
                tcPr = ensure_child(tc, "tcPr")
                vAlign = ensure_child(tcPr, "vAlign")
                vAlign.set(W + "val", "center")
                if is_header:
                    shd = ensure_child(tcPr, "shd")
                    shd.set(W + "val", "clear")
                    shd.set(W + "color", "auto")
                    shd.set(W + "fill", "0F2B5B")
                    for p in tc.findall(".//" + W + "p"):
                        for r in p.findall(W + "r"):
                            rPr = ensure_child(r, "rPr")
                            set_fonts(rPr)
                            set_color(rPr, "FFFFFF")
                            set_bold(rPr, True)
                            set_size(rPr, 20)
                elif idx % 2 == 0:
                    shd = ensure_child(tcPr, "shd")
                    shd.set(W + "val", "clear")
                    shd.set(W + "color", "auto")
                    shd.set(W + "fill", "F8FAFC")


def build_header_xml(attrs: dict[str, str]) -> bytes:
    title = attrs.get("book-title", "")
    hdr = ET.Element(W + "hdr")
    p = make_para(title, sz=17, color="64748B", align="right", before=0, after=60, bottom_border=("4", "E2E8F0"))
    hdr.append(p)
    return ET.tostring(hdr, encoding="utf-8", xml_declaration=True)


def build_footer_xml(attrs: dict[str, str]) -> bytes:
    company = attrs.get("company-name", "")
    sys_code = attrs.get("system-code", "")
    doc_ver = attrs.get("doc-version", "")

    ftr = ET.Element(W + "ftr")
    p = w_el("p")
    pPr = ET.SubElement(p, W + "pPr")
    pBdr = ET.SubElement(pPr, W + "pBdr")
    ET.SubElement(pBdr, W + "top", {W + "val": "single", W + "sz": "4", W + "space": "6", W + "color": "E2E8F0"})
    tabs = ET.SubElement(pPr, W + "tabs")
    ET.SubElement(tabs, W + "tab", {W + "val": "right", W + "pos": "9866"})

    def add_run(text: str | None = None, fld: str | None = None) -> None:
        r = ET.SubElement(p, W + "r")
        rPr = ET.SubElement(r, W + "rPr")
        set_fonts(rPr)
        set_size(rPr, 17)
        set_color(rPr, "64748B")
        if text is not None:
            t = ET.SubElement(r, W + "t")
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = text
        elif fld is not None:
            ET.SubElement(r, W + "fldChar", {W + "fldCharType": "begin"})
            r2 = ET.SubElement(p, W + "r")
            instr = ET.SubElement(r2, W + "instrText")
            instr.set(f"{{{XML_NS}}}space", "preserve")
            instr.text = f" {fld} "
            r3 = ET.SubElement(p, W + "r")
            ET.SubElement(r3, W + "fldChar", {W + "fldCharType": "separate"})
            r_val = ET.SubElement(p, W + "r")
            r_val_pr = ET.SubElement(r_val, W + "rPr")
            set_fonts(r_val_pr)
            set_size(r_val_pr, 17)
            set_color(r_val_pr, "64748B")
            ET.SubElement(r_val, W + "t").text = "1"
            r4 = ET.SubElement(p, W + "r")
            ET.SubElement(r4, W + "fldChar", {W + "fldCharType": "end"})

    add_run(f"{company} | {sys_code} ({doc_ver})")
    r_tab = ET.SubElement(p, W + "r")
    ET.SubElement(r_tab, W + "tab")
    add_run("第 ")
    add_run(fld="PAGE")
    add_run(" 页 / 共 ")
    add_run(fld="NUMPAGES")
    add_run(" 页")

    ftr.append(p)
    return ET.tostring(ftr, encoding="utf-8", xml_declaration=True)


def add_rels_and_content_types(
    rels_bytes: bytes, ct_bytes: bytes
) -> tuple[bytes, bytes, str, str]:
    ET.register_namespace("", REL_NS)
    rels_root = ET.fromstring(rels_bytes)
    existing_ids = {rel.get("Id", "") for rel in rels_root}
    hdr_rid, ftr_rid = "rIdHdr1", "rIdFtr1"
    while hdr_rid in existing_ids:
        hdr_rid += "x"
    while ftr_rid in existing_ids:
        ftr_rid += "x"

    ET.SubElement(
        rels_root,
        f"{{{REL_NS}}}Relationship",
        {
            "Id": hdr_rid,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
            "Target": "header1.xml",
        },
    )
    ET.SubElement(
        rels_root,
        f"{{{REL_NS}}}Relationship",
        {
            "Id": ftr_rid,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
            "Target": "footer1.xml",
        },
    )
    new_rels = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    ET.register_namespace("", CT_NS)
    ct_root = ET.fromstring(ct_bytes)
    existing_parts = {el.get("PartName") for el in ct_root}
    for part, ctype in [
        ("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/footer1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
    ]:
        if part not in existing_parts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": part, "ContentType": ctype})
    new_ct = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    return new_rels, new_ct, hdr_rid, ftr_rid


def update_document_xml(raw_bytes: bytes, attrs: dict[str, str], hdr_rid: str, ftr_rid: str) -> bytes:
    root = ET.fromstring(raw_bytes)
    body = root.find(W + "body")
    if body is None:
        return raw_bytes

    # 1. 移除顶部多余的 Date 段落，并确保 TOC 标题为中文“目录”
    for p in list(body.findall(W + "p")):
        ps = p.find(f"{W}pPr/{W}pStyle")
        val = ps.get(W + "val") if ps is not None else None
        if val == "Date":
            body.remove(p)
        elif val == "TOCHeading":
            for t in p.findall(".//" + W + "t"):
                if t.text and "Table of Contents" in t.text:
                    t.text = "目录"

    # 2. 表格美化
    style_tables(body)

    # 3. 插入封面页
    cover_els = build_cover_paragraphs(attrs)
    for idx, el in enumerate(cover_els):
        body.insert(idx, el)

    # 4. 在 sectPr 前插入封底页，并配置 A4 页边距 + 首页不同 + 页眉页脚
    sectPr = body.find(W + "sectPr")
    if sectPr is None:
        sectPr = ET.SubElement(body, W + "sectPr")

    insert_pos = list(body).index(sectPr)
    for offset, el in enumerate(build_back_cover_paragraphs(attrs)):
        body.insert(insert_pos + offset, el)

    ensure_child(sectPr, "titlePg")
    pgSz = ensure_child(sectPr, "pgSz")
    pgSz.set(W + "w", "11906")   # A4 210mm
    pgSz.set(W + "h", "16838")   # A4 297mm
    pgMar = ensure_child(sectPr, "pgMar")
    pgMar.set(W + "top", "1247")     # ~22mm
    pgMar.set(W + "bottom", "1247")
    pgMar.set(W + "left", "1020")    # ~18mm
    pgMar.set(W + "right", "1020")
    pgMar.set(W + "header", "680")
    pgMar.set(W + "footer", "680")

    # 挂载页眉页脚引用（需位于 sectPr 最前面以符合 OOXML Schema 顺序）
    for old in list(sectPr):
        if old.tag in (W + "headerReference", W + "footerReference"):
            sectPr.remove(old)
    sectPr.insert(0, ET.Element(W + "footerReference", {W + "type": "default", R + "id": ftr_rid}))
    sectPr.insert(0, ET.Element(W + "headerReference", {W + "type": "default", R + "id": hdr_rid}))

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_settings_xml(raw_bytes: bytes) -> bytes:
    root = ET.fromstring(raw_bytes)
    uf = ensure_child(root, "updateFields")
    uf.set(W + "val", "true")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def polish(docx_path: Path, product: str) -> None:
    repo_root = Path(__file__).resolve().parents[2]
    antora_yml = repo_root / "products" / product / "antora.yml"
    attrs = parse_antora_attributes(antora_yml)

    tmp_path = docx_path.with_suffix(".polished.docx")
    with zipfile.ZipFile(docx_path, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    new_rels, new_ct, hdr_rid, ftr_rid = add_rels_and_content_types(
        items["word/_rels/document.xml.rels"], items["[Content_Types].xml"]
    )
    items["word/_rels/document.xml.rels"] = new_rels
    items["[Content_Types].xml"] = new_ct
    items["word/header1.xml"] = build_header_xml(attrs)
    items["word/footer1.xml"] = build_footer_xml(attrs)
    items["word/styles.xml"] = update_styles_xml(items["word/styles.xml"])
    items["word/document.xml"] = update_document_xml(items["word/document.xml"], attrs, hdr_rid, ftr_rid)
    if "word/settings.xml" in items:
        items["word/settings.xml"] = update_settings_xml(items["word/settings.xml"])

    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)

    tmp_path.replace(docx_path)


def preprocess_docbook(xml_path: Path) -> None:
    """将 AsciiDoc [discrete] 生成的 DocBook <bridgehead> 转为加粗小标题，避免在 Word 中退化为普通正文。"""
    text = xml_path.read_text(encoding="utf-8")
    text = re.sub(
        r"<bridgehead[^>]*>(.*?)</bridgehead>",
        r'<simpara><emphasis role="strong">\1</emphasis></simpara>',
        text,
        flags=re.DOTALL,
    )
    xml_path.write_text(text, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Polish Pandoc-generated DOCX into industrial manual layout.")
    parser.add_argument("--preprocess-docbook", type=Path, help="预处理 DocBook XML 中的离散标题")
    parser.add_argument("docx", nargs="?", type=Path, help="目标 DOCX 文件路径")
    parser.add_argument("product", nargs="?", help="产品线目录名，例如 fscut9300")
    args = parser.parse_args()
    if args.preprocess_docbook:
        preprocess_docbook(args.preprocess_docbook)
        return 0
    if not args.docx or not args.product:
        parser.error("需要提供 docx 与 product 参数")
    polish(args.docx, args.product)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
