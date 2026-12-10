#!/usr/bin/env python3
"""
工业手册 DOCX 样式精修后处理脚本（零第三方依赖，纯 Python 标准库 OOXML 操作）
严格对齐工业软硬件用户手册版式规范：
1. 4 个独立 Word 分节：
   - 节 1：封面页（无页眉页脚、无页码）
   - 节 2：前置页（法律及声明、前言、符号约定、修订历史）+ 目录页（位于前言之后、第1章之前；大写罗马页码 I, II…）
   - 节 3：正文（第1章起，页码重启为阿拉伯数字 1, 2…）
   - 节 4：封底页（无页眉页脚、无页码）
2. 统一中文字体（微软雅黑 / Arial）、章标题自动分页、图题/表题自动编号（图 1 / 表 1）与居中防拆分；
3. 表格按 A4 版心（9866 twips）满宽缩放、浅灰边框、深蓝白字表头、跨页自动重复表头（tblHeader）、斑马纹；
4. 四级安全警示块（说明 / 注意 / 警告 / 危险）彩色左边框 + 淡色底纹 + 连续段落合并；
5. 行内代码（VerbatimChar）等宽浅灰底纹；打开 Word 自动刷新目录域（updateFields）。
"""

import argparse
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from render_cover import parse_antora_attributes

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"

# A4 页面尺寸与版心宽度（twips：210mm = 11906，左右边距各 18mm = 1020，版心 = 9866）
A4_W = 11906
A4_H = 16838
MARGIN_TB = 1247
MARGIN_LR = 1020
CONTENT_W = A4_W - MARGIN_LR * 2  # 9866 twips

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

    # 默认字体（docDefaults）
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
        sp.set(W + "line", "320")
        sp.set(W + "lineRule", "auto")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 21)
        set_color(rPr, "1F2937")

    # 各级标题样式（章标题由分节或段前分页保证新页起）
    heading_cfg = {
        "Heading1": {"sz": 34, "color": "0F2B5B", "before": "200", "after": "160", "pageBreak": True, "underline": True},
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

    # 图片段落居中并防与图题分离
    fig_st = styles_by_id.get("CaptionedFigure")
    if fig_st is None:
        fig_st = ET.SubElement(root, W + "style", {W + "type": "paragraph", W + "styleId": "CaptionedFigure"})
        ET.SubElement(fig_st, W + "name", {W + "val": "Captioned Figure"})
        ET.SubElement(fig_st, W + "basedOn", {W + "val": "Normal"})
    fig_pPr = ensure_child(fig_st, "pPr")
    ensure_child(fig_pPr, "jc").set(W + "val", "center")
    ensure_child(fig_pPr, "keepNext")
    sp = ensure_child(fig_pPr, "spacing")
    sp.set(W + "before", "120")
    sp.set(W + "after", "60")

    # 图题与表题样式（居中灰色 9.5pt）
    for sid in ("ImageCaption", "TableCaption", "Caption"):
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "jc").set(W + "val", "center")
        if sid == "TableCaption":
            ensure_child(pPr, "keepNext")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "80")
        sp.set(W + "after", "120")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 19)
        set_color(rPr, "475569")

    # 行内代码样式（等宽字体 + 浅灰底纹 + 深色字）
    vc_st = styles_by_id.get("VerbatimChar")
    if vc_st is not None:
        vc_rPr = ensure_child(vc_st, "rPr")
        set_fonts(vc_rPr, east_asia="Microsoft YaHei", ascii_font="Consolas")
        set_size(vc_rPr, 19)
        set_color(vc_rPr, "B91C1C")
        shd = ensure_child(vc_rPr, "shd")
        shd.set(W + "val", "clear")
        shd.set(W + "color", "auto")
        shd.set(W + "fill", "F1F5F9")

    # 四级安全警示块样式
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


def build_sect_pr(
    hdr_rid: str,
    ftr_rid: str,
    *,
    pg_fmt: str | None = None,
    pg_start: int | None = None,
    section_type: str = "nextPage",
) -> ET.Element:
    """构建标准 A4 分节定义（严格遵守 OOXML sectPr 子元素顺序）。"""
    sectPr = w_el("sectPr")
    ET.SubElement(sectPr, W + "headerReference", {W + "type": "default", R + "id": hdr_rid})
    ET.SubElement(sectPr, W + "footerReference", {W + "type": "default", R + "id": ftr_rid})
    ET.SubElement(sectPr, W + "type", {W + "val": section_type})
    ET.SubElement(sectPr, W + "pgSz", {W + "w": str(A4_W), W + "h": str(A4_H)})
    ET.SubElement(
        sectPr,
        W + "pgMar",
        {
            W + "top": str(MARGIN_TB),
            W + "bottom": str(MARGIN_TB),
            W + "left": str(MARGIN_LR),
            W + "right": str(MARGIN_LR),
            W + "header": "680",
            W + "footer": "680",
            W + "gutter": "0",
        },
    )
    if pg_fmt:
        attrib = {W + "fmt": pg_fmt}
        if pg_start is not None:
            attrib[W + "start"] = str(pg_start)
        ET.SubElement(sectPr, W + "pgNumType", attrib)
    return sectPr


def make_section_break_para(sectPr: ET.Element) -> ET.Element:
    p = w_el("p")
    pPr = ET.SubElement(p, W + "pPr")
    pPr.append(sectPr)
    return p


def build_cover_paragraphs(attrs: dict[str, str], blank_hdr: str, blank_ftr: str) -> list[ET.Element]:
    company = attrs.get("company-name", "")
    title = attrs.get("book-title", "")
    product = attrs.get("product-name", "")
    sys_code = attrs.get("system-code", "")
    sw_ver = attrs.get("sw-version", "")
    doc_ver = attrs.get("doc-version", "")
    website = attrs.get("company-website", "")

    cover_sect = build_sect_pr(blank_hdr, blank_ftr)
    return [
        make_para(company, sz=32, color="0F2B5B", bold=True, align="left", before=200, after=80, bottom_border=("18", "2563EB")),
        make_para("智能制造控制系统技术文档", sz=20, color="64748B", align="left", before=60, after=2200),
        make_para(product, sz=44, color="2563EB", bold=True, align="left", before=0, after=120),
        make_para(title, sz=42, color="0F2B5B", bold=True, align="left", before=0, after=480),
        make_para(f"系统代号：{sys_code}", sz=24, color="334155", align="left", before=0, after=100),
        make_para(f"软件版本号：{sw_ver}", sz=24, color="334155", align="left", before=0, after=100),
        make_para(f"文档版本：{doc_ver}", sz=24, color="334155", align="left", before=0, after=2400),
        make_para(website, sz=18, color="64748B", align="left", before=0, after=0, bottom_border=("6", "E2E8F0")),
        make_section_break_para(cover_sect),
    ]


def build_back_cover_paragraphs(attrs: dict[str, str]) -> list[ET.Element]:
    company = attrs.get("company-name", "")
    full_name = attrs.get("company-full-name", company)
    website = attrs.get("company-website", "")

    return [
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
        tblW.set(W + "w", str(CONTENT_W))
        tblW.set(W + "type", "dxa")

        # 按比例将 Pandoc 默认 Letter 列宽（7920）拉伸铺满 A4 版心（9866）
        grid = tbl.find(W + "tblGrid")
        col_widths: list[int] = []
        if grid is not None:
            gcs = grid.findall(W + "gridCol")
            raw_ws = [int(gc.get(W + "w", "0")) for gc in gcs]
            total = sum(raw_ws)
            if total > 0:
                scaled = [round(w * CONTENT_W / total) for w in raw_ws]
                scaled[-1] += CONTENT_W - sum(scaled)
                for gc, nw in zip(gcs, scaled):
                    gc.set(W + "w", str(nw))
                col_widths = scaled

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

            tcs = tr.findall(W + "tc")
            for col_idx, tc in enumerate(tcs):
                tcPr = ensure_child(tc, "tcPr")
                if col_idx < len(col_widths):
                    tcW = ensure_child(tcPr, "tcW")
                    tcW.set(W + "w", str(col_widths[col_idx]))
                    tcW.set(W + "type", "dxa")
                ensure_child(tcPr, "vAlign").set(W + "val", "center")

                # 单元格内如果包含图片（如符号约定表的警示图标），自动居中对齐
                for p in tc.findall(".//" + W + "p"):
                    if p.find(".//" + W + "drawing") is not None:
                        ensure_child(ensure_child(p, "pPr"), "jc").set(W + "val", "center")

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
    hdr.append(make_para(title, sz=17, color="64748B", align="right", before=0, after=60, bottom_border=("4", "E2E8F0")))
    return ET.tostring(hdr, encoding="utf-8", xml_declaration=True)


def build_blank_hf_xml(tag: str) -> bytes:
    root = ET.Element(W + tag)
    root.append(w_el("p"))
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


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
    ET.SubElement(tabs, W + "tab", {W + "val": "right", W + "pos": str(CONTENT_W)})

    def styled_rPr() -> ET.Element:
        rPr = w_el("rPr")
        set_fonts(rPr)
        set_size(rPr, 17)
        set_color(rPr, "64748B")
        return rPr

    r_left = ET.SubElement(p, W + "r")
    r_left.append(styled_rPr())
    t_left = ET.SubElement(r_left, W + "t")
    t_left.set(f"{{{XML_NS}}}space", "preserve")
    t_left.text = f"{company} | {sys_code} ({doc_ver})"

    r_tab = ET.SubElement(p, W + "r")
    ET.SubElement(r_tab, W + "tab")

    # 简洁纯页码域 PAGE（前置节自动呈现罗马数字 I/II，正文节自动呈现阿拉伯数字 1/2…）
    r_beg = ET.SubElement(p, W + "r")
    r_beg.append(styled_rPr())
    ET.SubElement(r_beg, W + "fldChar", {W + "fldCharType": "begin"})
    r_ins = ET.SubElement(p, W + "r")
    instr = ET.SubElement(r_ins, W + "instrText")
    instr.set(f"{{{XML_NS}}}space", "preserve")
    instr.text = " PAGE "
    r_sep = ET.SubElement(p, W + "r")
    ET.SubElement(r_sep, W + "fldChar", {W + "fldCharType": "separate"})
    r_val = ET.SubElement(p, W + "r")
    r_val.append(styled_rPr())
    ET.SubElement(r_val, W + "t").text = "1"
    r_end = ET.SubElement(p, W + "r")
    ET.SubElement(r_end, W + "fldChar", {W + "fldCharType": "end"})

    ftr.append(p)
    return ET.tostring(ftr, encoding="utf-8", xml_declaration=True)


def add_rels_and_content_types(
    rels_bytes: bytes, ct_bytes: bytes
) -> tuple[bytes, bytes, dict[str, str]]:
    ET.register_namespace("", REL_NS)
    rels_root = ET.fromstring(rels_bytes)
    existing_ids = {rel.get("Id", "") for rel in rels_root}

    def next_rid(base: str) -> str:
        rid = base
        while rid in existing_ids:
            rid += "x"
        existing_ids.add(rid)
        return rid

    rids = {
        "hdr_main": next_rid("rIdHdrMain"),
        "ftr_main": next_rid("rIdFtrMain"),
        "hdr_blank": next_rid("rIdHdrBlank"),
        "ftr_blank": next_rid("rIdFtrBlank"),
    }

    rel_specs = [
        (rids["hdr_main"], "header", "header1.xml"),
        (rids["ftr_main"], "footer", "footer1.xml"),
        (rids["hdr_blank"], "header", "header2.xml"),
        (rids["ftr_blank"], "footer", "footer2.xml"),
    ]
    for rid, kind, target in rel_specs:
        ET.SubElement(
            rels_root,
            f"{{{REL_NS}}}Relationship",
            {
                "Id": rid,
                "Type": f"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}",
                "Target": target,
            },
        )
    new_rels = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    ET.register_namespace("", CT_NS)
    ct_root = ET.fromstring(ct_bytes)
    existing_parts = {el.get("PartName") for el in ct_root}
    for part, ctype in [
        ("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/footer1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
        ("/word/header2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/footer2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
    ]:
        if part not in existing_parts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": part, "ContentType": ctype})
    new_ct = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    return new_rels, new_ct, rids


def number_captions(body: ET.Element) -> None:
    """为正文图题/表题补齐“图 1 / 表 1”前缀，与 PDF 保持一致。"""
    fig_idx = 0
    tbl_idx = 0
    for p in body.findall(".//" + W + "p"):
        ps = p.find(f"{W}pPr/{W}pStyle")
        val = ps.get(W + "val") if ps is not None else None
        if val not in ("ImageCaption", "TableCaption"):
            continue
        t_first = p.find(".//" + W + "t")
        if t_first is None or not t_first.text:
            continue
        if val == "ImageCaption" and not re.match(r"^图\s*\d+", t_first.text):
            fig_idx += 1
            t_first.text = f"图 {fig_idx}. {t_first.text}"
        elif val == "TableCaption" and not re.match(r"^表\s*\d+", t_first.text):
            tbl_idx += 1
            t_first.text = f"表 {tbl_idx}. {t_first.text}"


def update_document_xml(raw_bytes: bytes, attrs: dict[str, str], rids: dict[str, str]) -> bytes:
    root = ET.fromstring(raw_bytes)
    body = root.find(W + "body")
    if body is None:
        return raw_bytes

    # 1. 移除多余 Date 段落，规范目录标题，给图/表题加编号
    toc_sdt = None
    for child in list(body):
        if child.tag == W + "p":
            ps = child.find(f"{W}pPr/{W}pStyle")
            val = ps.get(W + "val") if ps is not None else None
            if val == "Date":
                body.remove(child)
        elif child.tag == W + "sdt" and toc_sdt is None:
            for t in child.findall(".//" + W + "t"):
                if t.text and "Table of Contents" in t.text:
                    t.text = "目录"
            toc_sdt = child

    number_captions(body)
    style_tables(body)

    # 2. 找到正文“第1章”所在位置（连同其紧前方的 bookmarkStart），把目录移到“前言之后、第1章之前”
    ch1_idx = None
    children = list(body)
    for i, ch in enumerate(children):
        if ch.tag == W + "p":
            ps = ch.find(f"{W}pPr/{W}pStyle")
            val = ps.get(W + "val") if ps is not None else None
            txt = "".join(t.text or "" for t in ch.findall(".//" + W + "t"))
            if val == "Heading1" and txt.startswith("第1章"):
                ch1_idx = i
                # 如果前一个元素是该章的 bookmarkStart，把插入点前移到书签之前
                if ch1_idx > 0 and children[ch1_idx - 1].tag == W + "bookmarkStart":
                    ch1_idx -= 1
                break

    if ch1_idx is not None:
        # 把目录移动到第1章之前
        if toc_sdt is not None:
            body.remove(toc_sdt)
            # 重新定位 ch1_idx
            children = list(body)
            for i, ch in enumerate(children):
                if ch.tag == W + "p":
                    ps = ch.find(f"{W}pPr/{W}pStyle")
                    val = ps.get(W + "val") if ps is not None else None
                    txt = "".join(t.text or "" for t in ch.findall(".//" + W + "t"))
                    if val == "Heading1" and txt.startswith("第1章"):
                        ch1_idx = i - 1 if (i > 0 and children[i - 1].tag == W + "bookmarkStart") else i
                        break
            body.insert(ch1_idx, toc_sdt)
            ch1_idx += 1

        # 去掉第1章自身的 pageBreakBefore，避免与分节符 nextPage 叠加出空白页
        for ch in list(body)[ch1_idx : ch1_idx + 2]:
            if ch.tag == W + "p":
                pPr = ensure_child(ch, "pPr")
                pbb = ensure_child(pPr, "pageBreakBefore")
                pbb.set(W + "val", "0")
                break

        # 在第1章前插入【前置页+目录】分节符（罗马数字页码 I, II…），紧接着正文将重启为阿拉伯数字 1
        front_sect = build_sect_pr(rids["hdr_main"], rids["ftr_main"], pg_fmt="upperRoman", pg_start=1)
        body.insert(ch1_idx, make_section_break_para(front_sect))

    # 3. 去掉《法律及声明》自身的 pageBreakBefore（因为封面分节符已经换页，防止出现空页）
    for ch in list(body):
        if ch.tag == W + "p":
            ps = ch.find(f"{W}pPr/{W}pStyle")
            if ps is not None and ps.get(W + "val") == "Heading1":
                pPr = ensure_child(ch, "pPr")
                pbb = ensure_child(pPr, "pageBreakBefore")
                pbb.set(W + "val", "0")
                break

    # 4. 在最前方插入【节 1：封面页】（空白页眉页脚）
    cover_els = build_cover_paragraphs(attrs, rids["hdr_blank"], rids["ftr_blank"])
    for idx, el in enumerate(cover_els):
        body.insert(idx, el)

    # 5. 正文结束处插入【节 3：正文分节符】（阿拉伯数字从 1 开始），再附【节 4：封底页】（空白页眉页脚）
    old_sect = body.find(W + "sectPr")
    if old_sect is not None:
        body.remove(old_sect)

    body_sect = build_sect_pr(rids["hdr_main"], rids["ftr_main"], pg_fmt="decimal", pg_start=1)
    body.append(make_section_break_para(body_sect))

    for el in build_back_cover_paragraphs(attrs):
        body.append(el)

    back_sect = build_sect_pr(rids["hdr_blank"], rids["ftr_blank"])
    body.append(back_sect)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_settings_xml(raw_bytes: bytes) -> bytes:
    root = ET.fromstring(raw_bytes)
    ensure_child(root, "updateFields").set(W + "val", "true")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def polish(docx_path: Path, product: str) -> None:
    repo_root = Path(__file__).resolve().parents[2]
    antora_yml = repo_root / "products" / product / "antora.yml"
    attrs = parse_antora_attributes(antora_yml)

    tmp_path = docx_path.with_suffix(".polished.docx")
    with zipfile.ZipFile(docx_path, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    new_rels, new_ct, rids = add_rels_and_content_types(
        items["word/_rels/document.xml.rels"], items["[Content_Types].xml"]
    )
    items["word/_rels/document.xml.rels"] = new_rels
    items["[Content_Types].xml"] = new_ct
    items["word/header1.xml"] = build_header_xml(attrs)
    items["word/footer1.xml"] = build_footer_xml(attrs)
    items["word/header2.xml"] = build_blank_hf_xml("hdr")
    items["word/footer2.xml"] = build_blank_hf_xml("ftr")
    items["word/styles.xml"] = update_styles_xml(items["word/styles.xml"])
    items["word/document.xml"] = update_document_xml(items["word/document.xml"], attrs, rids)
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
