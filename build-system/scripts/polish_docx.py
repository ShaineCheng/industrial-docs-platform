#!/usr/bin/env python3
"""
工业手册 DOCX 样式精修后处理脚本（零第三方依赖，纯 Python 标准库 OOXML 操作）
严格 1:1 对齐用户上传的原版 BOCHU 文档规范：
1. 4 个独立 Word 分节：
   - 节 1：封面页（无页眉页脚；全出血原版底图 cover-bg.jpg + 上方软件展示图插槽 + 下方书名与版本信息）
   - 节 2：前置页（法律及声明、前言与符号约定、修订历史）+ 目录页（位于前言之后、第1章之前；无横线页脚，左侧 www.bochu.com，罗马数字页码居中）
   - 节 3：正文（第1章起；无横线页眉页脚，左侧 www.bochu.com，阿拉伯页码从 1 重新编号）
   - 节 4：封底页（无页眉页脚；全出血原版封底图 back-cover.jpg）
2. 原版字体与字号/颜色体系：
   - 字体：阿里巴巴普惠体 2.0 55 Regular + Roboto（系统未安装时自动回退微软雅黑/黑体）
   - 正文：11pt（sz=22），深黑 #1C1C1C
   - 各级标题：全部深黑 #1C1C1C，无下横线；一级 22pt 粗体，二级 14pt 粗体，三级 14pt 常规
3. 说明/注意/警告/危险样式：上下黑色细横线、无底纹、正红色（#FF0000）加粗关键词与正文同行
4. 图注与图片绑定（keepNext）、表注与表格绑定（keepNext），图表标题显式关闭斜体（i=0）
5. 表格全部无底纹、干净灰细边框（#BFBFBF）、深黑粗体表头、跨页续表头、A4 满宽固定列宽、符号图标 10mm 居中
"""

import argparse
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from render_cover import find_product_cover_image, get_image_dimensions, parse_antora_attributes

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
WP = f"{{{WP_NS}}}"
A = f"{{{A_NS}}}"
PIC = f"{{{PIC_NS}}}"

# 原版字体与色值
FONT_EA = "阿里巴巴普惠体 2.0 55 Regular"
FONT_LATIN = "Roboto"
COLOR_TEXT = "1C1C1C"
COLOR_MUTED = "64748B"
COLOR_RED = "FF0000"
COLOR_HEADER_BG = "1D2D6B"
COLOR_PAGE_BADGE = "002060"
COLOR_BORDER = "BEBEBE"

# A4 页面尺寸与页边距（对齐原版 BOCHU 文档：上 20mm、下 15mm、左右 22.5mm，正文宽 9354 twips）
A4_W = 11906
A4_H = 16838
A4_W_EMU = 7560000    # 210mm
A4_H_EMU = 10692000   # 297mm
MARGIN_TOP = 1134     # 20mm
MARGIN_BOTTOM = 850   # 15mm
MARGIN_LR = 1276      # 22.5mm
CONTENT_W = A4_W - MARGIN_LR * 2  # 9354 twips

for prefix, uri in [
    ("w", W_NS),
    ("r", R_NS),
    ("wp", WP_NS),
    ("a", A_NS),
    ("pic", PIC_NS),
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


def set_fonts(rPr: ET.Element, east_asia: str = FONT_EA, ascii_font: str = FONT_LATIN) -> None:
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


def set_bold(rPr: ET.Element, enabled: bool) -> None:
    for tag in ("b", "bCs"):
        el = rPr.find(W + tag)
        if el is None:
            el = ET.SubElement(rPr, W + tag)
        el.attrib.clear()
        if not enabled:
            el.set(W + "val", "0")


def set_italic(rPr: ET.Element, enabled: bool = False) -> None:
    for tag in ("i", "iCs"):
        el = rPr.find(W + tag)
        if el is None:
            el = ET.SubElement(rPr, W + tag)
        el.attrib.clear()
        if not enabled:
            el.set(W + "val", "0")


def ensure_child(parent: ET.Element, tag: str) -> ET.Element:
    el = parent.find(W + tag)
    if el is None:
        el = ET.SubElement(parent, W + tag)
    return el


def remove_child(parent: ET.Element, tag: str) -> None:
    el = parent.find(W + tag)
    if el is not None:
        parent.remove(el)


# 严格遵循 ECMA-376 OOXML Schema 子元素顺序（Word / WPS 对 tblPr / tcPr 顺序敏感，顺序错位会导致边框被忽略）
_TBL_PR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription", "tblPrChange",
]
_TC_PR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
    "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
    "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
]


def _sort_children_by_order(el: ET.Element, order: list[str]) -> None:
    rank = {W + name: idx for idx, name in enumerate(order)}
    children = list(el)
    children.sort(key=lambda c: rank.get(c.tag, len(order)))
    el[:] = children


def sort_tbl_pr(tblPr: ET.Element) -> None:
    _sort_children_by_order(tblPr, _TBL_PR_ORDER)


def sort_tc_pr(tcPr: ET.Element) -> None:
    _sort_children_by_order(tcPr, _TC_PR_ORDER)


def make_anchored_image_run(
    rid: str,
    *,
    doc_pr_id: int,
    name: str,
    cx: int,
    cy: int,
    pos_x: int,
    pos_y: int,
    behind_doc: bool,
    rel_height: int,
) -> ET.Element:
    r = w_el("r")
    drawing = ET.SubElement(r, W + "drawing")
    anchor = ET.SubElement(
        drawing,
        WP + "anchor",
        {
            "distT": "0",
            "distB": "0",
            "distL": "0",
            "distR": "0",
            "simplePos": "0",
            "relativeHeight": str(rel_height),
            "behindDoc": "1" if behind_doc else "0",
            "locked": "0",
            "layoutInCell": "1",
            "allowOverlap": "1",
        },
    )
    ET.SubElement(anchor, WP + "simplePos", {"x": "0", "y": "0"})
    posH = ET.SubElement(anchor, WP + "positionH", {"relativeFrom": "page"})
    ET.SubElement(posH, WP + "posOffset").text = str(pos_x)
    posV = ET.SubElement(anchor, WP + "positionV", {"relativeFrom": "page"})
    ET.SubElement(posV, WP + "posOffset").text = str(pos_y)
    ET.SubElement(anchor, WP + "extent", {"cx": str(cx), "cy": str(cy)})
    ET.SubElement(anchor, WP + "effectExtent", {"l": "0", "t": "0", "r": "0", "b": "0"})
    ET.SubElement(anchor, WP + "wrapNone")
    ET.SubElement(anchor, WP + "docPr", {"id": str(doc_pr_id), "name": name})
    cNvGf = ET.SubElement(anchor, WP + "cNvGraphicFramePr")
    ET.SubElement(cNvGf, A + "graphicFrameLocks", {"noChangeAspect": "1"})

    graphic = ET.SubElement(anchor, A + "graphic")
    gdata = ET.SubElement(graphic, A + "graphicData", {"uri": PIC_NS})
    pic = ET.SubElement(gdata, PIC + "pic")
    nvPicPr = ET.SubElement(pic, PIC + "nvPicPr")
    ET.SubElement(nvPicPr, PIC + "cNvPr", {"id": str(doc_pr_id), "name": name})
    ET.SubElement(nvPicPr, PIC + "cNvPicPr")

    blipFill = ET.SubElement(pic, PIC + "blipFill")
    ET.SubElement(blipFill, A + "blip", {R + "embed": rid})
    stretch = ET.SubElement(blipFill, A + "stretch")
    ET.SubElement(stretch, A + "fillRect")

    spPr = ET.SubElement(pic, PIC + "spPr")
    xfrm = ET.SubElement(spPr, A + "xfrm")
    ET.SubElement(xfrm, A + "off", {"x": "0", "y": "0"})
    ET.SubElement(xfrm, A + "ext", {"cx": str(cx), "cy": str(cy)})
    prstGeom = ET.SubElement(spPr, A + "prstGeom", {"prst": "rect"})
    ET.SubElement(prstGeom, A + "avLst")
    return r


def make_inline_image_run(rid: str, *, doc_pr_id: int, name: str, cx: int, cy: int) -> ET.Element:
    """构建标准 OOXML 内联小图标 Run（用于说明/注意/警告/危险段首原版三角图标）。"""
    r = w_el("r")
    drawing = ET.SubElement(r, W + "drawing")
    inline = ET.SubElement(drawing, WP + "inline", {"distT": "0", "distB": "0", "distL": "0", "distR": "0"})
    ET.SubElement(inline, WP + "extent", {"cx": str(cx), "cy": str(cy)})
    ET.SubElement(inline, WP + "effectExtent", {"l": "0", "t": "0", "r": "0", "b": "0"})
    ET.SubElement(inline, WP + "docPr", {"id": str(doc_pr_id), "name": name})
    cNvGf = ET.SubElement(inline, WP + "cNvGraphicFramePr")
    ET.SubElement(cNvGf, A + "graphicFrameLocks", {"noChangeAspect": "1"})

    graphic = ET.SubElement(inline, A + "graphic")
    gdata = ET.SubElement(graphic, A + "graphicData", {"uri": PIC_NS})
    pic = ET.SubElement(gdata, PIC + "pic")
    nvPicPr = ET.SubElement(pic, PIC + "nvPicPr")
    ET.SubElement(nvPicPr, PIC + "cNvPr", {"id": str(doc_pr_id), "name": name})
    ET.SubElement(nvPicPr, PIC + "cNvPicPr")

    blipFill = ET.SubElement(pic, PIC + "blipFill")
    ET.SubElement(blipFill, A + "blip", {R + "embed": rid})
    stretch = ET.SubElement(blipFill, A + "stretch")
    ET.SubElement(stretch, A + "fillRect")

    spPr = ET.SubElement(pic, PIC + "spPr")
    xfrm = ET.SubElement(spPr, A + "xfrm")
    ET.SubElement(xfrm, A + "off", {"x": "0", "y": "0"})
    ET.SubElement(xfrm, A + "ext", {"cx": str(cx), "cy": str(cy)})
    prstGeom = ET.SubElement(spPr, A + "prstGeom", {"prst": "rect"})
    ET.SubElement(prstGeom, A + "avLst")
    return r


def update_styles_xml(raw_bytes: bytes) -> bytes:
    root = ET.fromstring(raw_bytes)
    styles_by_id = {st.get(W + "styleId"): st for st in root.findall(W + "style")}

    # 默认字体与正文基准（原版 Normal：11pt / #1C1C1C）
    doc_defaults = ensure_child(root, "docDefaults")
    rPr_def = ensure_child(ensure_child(doc_defaults, "rPrDefault"), "rPr")
    set_fonts(rPr_def)
    set_size(rPr_def, 22)
    set_color(rPr_def, COLOR_TEXT)

    # Normal 作为全文档基类，保持无首行缩进（避免污染标题/表格/图注/目录/页眉页脚）
    st_norm = styles_by_id.get("Normal")
    if st_norm is not None:
        pPr = ensure_child(st_norm, "pPr")
        ensure_child(pPr, "widowControl").set(W + "val", "0")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "after", "100")
        sp.set(W + "line", "400")
        sp.set(W + "lineRule", "atLeast")
        rPr = ensure_child(st_norm, "rPr")
        set_fonts(rPr)
        set_size(rPr, 22)
        set_color(rPr, COLOR_TEXT)
        set_italic(rPr, False)

    # 正文段落（BodyText / FirstParagraph）：严格对齐原版 BOCHU 文档——首行缩进 2 字符、两端对齐、段后 0.5 行、宽松行距
    for sid in ("BodyText", "FirstParagraph"):
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "widowControl").set(W + "val", "0")
        ensure_child(pPr, "jc").set(W + "val", "both")
        ind = ensure_child(pPr, "ind")
        ind.attrib.clear()
        ind.set(W + "firstLine", "440")
        ind.set(W + "firstLineChars", "200")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "0")
        sp.set(W + "after", "100")
        sp.set(W + "afterLines", "50")
        sp.set(W + "line", "400")
        sp.set(W + "lineRule", "atLeast")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 22)
        set_color(rPr, COLOR_TEXT)
        set_italic(rPr, False)

    # Compact（表格单元格/紧凑列表，基于 BodyText，必须显式取消首行缩进）
    st_compact = styles_by_id.get("Compact")
    if st_compact is not None:
        pPr = ensure_child(st_compact, "pPr")
        ensure_child(pPr, "jc").set(W + "val", "left")
        ind = ensure_child(pPr, "ind")
        ind.attrib.clear()
        ind.set(W + "firstLine", "0")
        ind.set(W + "firstLineChars", "0")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "0")
        sp.set(W + "after", "40")
        sp.set(W + "afterLines", "0")
        sp.set(W + "line", "300")
        sp.set(W + "lineRule", "auto")
        rPr = ensure_child(st_compact, "rPr")
        set_fonts(rPr)
        set_size(rPr, 22)
        set_color(rPr, COLOR_TEXT)
        set_italic(rPr, False)

    # 各级标题颜色全部对齐原版深黑 #1C1C1C、无横线、无斜体、无首行缩进
    heading_cfg = {
        "Heading1":   {"sz": 44, "bold": True,  "before": "200", "after": "180", "pageBreak": True},
        "Heading2":   {"sz": 28, "bold": True,  "before": "240", "after": "120", "pageBreak": False},
        "Heading3":   {"sz": 28, "bold": False, "before": "180", "after": "80",  "pageBreak": False},
        "TOCHeading": {"sz": 44, "bold": True,  "before": "160", "after": "200", "pageBreak": True},
    }
    for sid, cfg in heading_cfg.items():
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "keepNext")
        ensure_child(pPr, "keepLines")
        ensure_child(pPr, "jc").set(W + "val", "left")
        ind = ensure_child(pPr, "ind")
        ind.attrib.clear()
        ind.set(W + "firstLine", "0")
        ind.set(W + "firstLineChars", "0")
        if cfg["pageBreak"]:
            ensure_child(pPr, "pageBreakBefore")
        remove_child(pPr, "pBdr")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", cfg["before"])
        sp.set(W + "after", cfg["after"])
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, cfg["sz"])
        set_color(rPr, COLOR_TEXT)
        set_bold(rPr, cfg["bold"])
        set_italic(rPr, False)

    # 图片段落居中 + keepNext 绑定下方图注 + 无首行缩进
    fig_st = styles_by_id.get("CaptionedFigure")
    if fig_st is None:
        fig_st = ET.SubElement(root, W + "style", {W + "type": "paragraph", W + "styleId": "CaptionedFigure"})
        ET.SubElement(fig_st, W + "name", {W + "val": "Captioned Figure"})
        ET.SubElement(fig_st, W + "basedOn", {W + "val": "Normal"})
    fig_pPr = ensure_child(fig_st, "pPr")
    ensure_child(fig_pPr, "jc").set(W + "val", "center")
    ensure_child(fig_pPr, "keepNext")
    ensure_child(fig_pPr, "keepLines")
    fig_ind = ensure_child(fig_pPr, "ind")
    fig_ind.attrib.clear()
    fig_ind.set(W + "firstLine", "0")
    fig_ind.set(W + "firstLineChars", "0")
    sp = ensure_child(fig_pPr, "spacing")
    sp.set(W + "before", "120")
    sp.set(W + "after", "40")
    sp.set(W + "line", "240")
    sp.set(W + "lineRule", "auto")

    # 图表标题：显式关闭斜体（i=0）、深黑 #1C1C1C、居中、无首行缩进；表注加 keepNext 绑定下方表格
    caption_cfg = {
        "Caption":      {"sz": 20, "bold": False, "keepNext": False},
        "ImageCaption": {"sz": 20, "bold": False, "keepNext": False},
        "TableCaption": {"sz": 21, "bold": True,  "keepNext": True},
    }
    for sid, cfg in caption_cfg.items():
        st = styles_by_id.get(sid)
        if st is None:
            continue
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "jc").set(W + "val", "center")
        ensure_child(pPr, "keepLines")
        cap_ind = ensure_child(pPr, "ind")
        cap_ind.attrib.clear()
        cap_ind.set(W + "firstLine", "0")
        cap_ind.set(W + "firstLineChars", "0")
        if cfg["keepNext"]:
            ensure_child(pPr, "keepNext")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "80")
        sp.set(W + "after", "100")
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, cfg["sz"])
        set_color(rPr, COLOR_TEXT)
        set_bold(rPr, cfg["bold"])
        set_italic(rPr, False)

    # 目录条目样式（TOC1 / TOC2 / TOC3，字号与原 BOCHU 文档一致：1级11pt加粗，2/3级10pt常规）
    toc_level_cfg = {
        "TOC1": {"sz": 22, "bold": True,  "indent": "0",   "before": "80", "after": "40"},
        "TOC2": {"sz": 20, "bold": False, "indent": "280", "before": "40", "after": "30"},
        "TOC3": {"sz": 20, "bold": False, "indent": "560", "before": "20", "after": "20"},
    }
    for sid, cfg in toc_level_cfg.items():
        st = styles_by_id.get(sid)
        if st is None:
            st = ET.SubElement(root, W + "style", {W + "type": "paragraph", W + "styleId": sid})
            ET.SubElement(st, W + "name", {W + "val": sid.lower().replace("toc", "toc ")})
            ET.SubElement(st, W + "basedOn", {W + "val": "Normal"})
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "jc").set(W + "val", "left")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", cfg["before"])
        sp.set(W + "after", cfg["after"])
        sp.set(W + "line", "320")
        sp.set(W + "lineRule", "auto")
        ind = ensure_child(pPr, "ind")
        ind.attrib.clear()
        ind.set(W + "left", cfg["indent"])
        ind.set(W + "firstLine", "0")
        ind.set(W + "firstLineChars", "0")
        tabs = ensure_child(pPr, "tabs")
        tabs.clear()
        ET.SubElement(tabs, W + "tab", {W + "val": "right", W + "leader": "dot", W + "pos": str(CONTENT_W)})
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, cfg["sz"])
        set_color(rPr, COLOR_TEXT)
        set_bold(rPr, cfg["bold"])
        set_italic(rPr, False)

    # 代码块样式（取消首行缩进、左对齐）
    sc_st = styles_by_id.get("SourceCode")
    if sc_st is not None:
        sc_pPr = ensure_child(sc_st, "pPr")
        ensure_child(sc_pPr, "jc").set(W + "val", "left")
        sc_ind = ensure_child(sc_pPr, "ind")
        sc_ind.attrib.clear()
        sc_ind.set(W + "firstLine", "0")
        sc_ind.set(W + "firstLineChars", "0")

    # 行内代码样式
    vc_st = styles_by_id.get("VerbatimChar")
    if vc_st is not None:
        vc_rPr = ensure_child(vc_st, "rPr")
        set_fonts(vc_rPr, east_asia=FONT_EA, ascii_font="Consolas")
        set_size(vc_rPr, 20)
        set_color(vc_rPr, COLOR_TEXT)
        set_italic(vc_rPr, False)
        remove_child(vc_rPr, "shd")

    # 警示关键词字符样式（原版：正红 #FF0000 加粗非斜体）
    lbl_st = styles_by_id.get("AdmonitionLabel")
    if lbl_st is None:
        lbl_st = ET.SubElement(root, W + "style", {W + "type": "character", W + "styleId": "AdmonitionLabel"})
        ET.SubElement(lbl_st, W + "name", {W + "val": "AdmonitionLabel"})
    lbl_rPr = ensure_child(lbl_st, "rPr")
    set_fonts(lbl_rPr)
    set_size(lbl_rPr, 22)
    set_color(lbl_rPr, COLOR_RED)
    set_bold(lbl_rPr, True)
    set_italic(lbl_rPr, False)

    # 说明/注意/警告/危险段落样式（原版：上下黑色细横线、无底纹、无左右边框）
    for sid in ("AdmonitionNote", "AdmonitionCaution", "AdmonitionWarning", "AdmonitionDanger"):
        st = styles_by_id.get(sid)
        if st is None:
            st = ET.SubElement(root, W + "style", {W + "type": "paragraph", W + "styleId": sid})
            ET.SubElement(st, W + "name", {W + "val": sid})
            ET.SubElement(st, W + "basedOn", {W + "val": "Normal"})
        pPr = ensure_child(st, "pPr")
        ensure_child(pPr, "keepLines")
        ensure_child(pPr, "contextualSpacing")
        ensure_child(pPr, "jc").set(W + "val", "both")
        remove_child(pPr, "shd")
        ind = ensure_child(pPr, "ind")
        ind.attrib.clear()
        ind.set(W + "firstLine", "0")
        ind.set(W + "firstLineChars", "0")
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", "160")
        sp.set(W + "after", "160")
        sp.set(W + "line", "360")
        sp.set(W + "lineRule", "auto")
        pBdr = ensure_child(pPr, "pBdr")
        pBdr.clear()
        for side in ("top", "bottom"):
            b = ET.SubElement(pBdr, W + side)
            b.set(W + "val", "single")
            b.set(W + "sz", "6")
            b.set(W + "space", "6")
            b.set(W + "color", COLOR_TEXT)
        rPr = ensure_child(st, "rPr")
        set_fonts(rPr)
        set_size(rPr, 22)
        set_color(rPr, COLOR_TEXT)
        set_italic(rPr, False)

    # 清理 Pandoc 默认 Table 样式（移除首行黑色下边框覆盖，统一原版 BOCHU #BEBEBE 0.5pt 全网格细框）
    tbl_st = styles_by_id.get("Table")
    if tbl_st is not None:
        for tsp in list(tbl_st.findall(W + "tblStylePr")):
            tbl_st.remove(tsp)
        st_tblPr = ensure_child(tbl_st, "tblPr")
        st_bdr = ensure_child(st_tblPr, "tblBorders")
        st_bdr.clear()
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            ET.SubElement(st_bdr, W + side, {W + "val": "single", W + "sz": "4", W + "space": "0", W + "color": COLOR_BORDER})
        sort_tbl_pr(st_tblPr)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def make_para(
    text: str,
    *,
    sz: int = 22,
    color: str = COLOR_TEXT,
    bold: bool = False,
    align: str = "left",
    before: int = 0,
    after: int = 120,
) -> ET.Element:
    p = w_el("p")
    pPr = ET.SubElement(p, W + "pPr")
    ET.SubElement(pPr, W + "jc", {W + "val": align})
    ET.SubElement(pPr, W + "ind", {W + "firstLine": "0", W + "firstLineChars": "0"})
    ET.SubElement(pPr, W + "spacing", {W + "before": str(before), W + "after": str(after), W + "line": "340", W + "lineRule": "auto"})
    r = ET.SubElement(p, W + "r")
    rPr = ET.SubElement(r, W + "rPr")
    set_fonts(rPr)
    set_size(rPr, sz)
    set_color(rPr, color)
    set_bold(rPr, bold)
    set_italic(rPr, False)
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
    sectPr = w_el("sectPr")
    ET.SubElement(sectPr, W + "headerReference", {W + "type": "default", R + "id": hdr_rid})
    ET.SubElement(sectPr, W + "footerReference", {W + "type": "default", R + "id": ftr_rid})
    ET.SubElement(sectPr, W + "type", {W + "val": section_type})
    ET.SubElement(sectPr, W + "pgSz", {W + "w": str(A4_W), W + "h": str(A4_H)})
    ET.SubElement(
        sectPr,
        W + "pgMar",
        {
            W + "top": str(MARGIN_TOP),
            W + "bottom": str(MARGIN_BOTTOM),
            W + "left": str(MARGIN_LR),
            W + "right": str(MARGIN_LR),
            W + "header": "680",
            W + "footer": "520",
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


def build_cover_paragraphs(
    attrs: dict[str, str],
    rids: dict[str, str],
    product_img_dims: tuple[int, int] | None,
) -> list[ET.Element]:
    title = attrs.get("book-title", "")
    sys_code = attrs.get("system-code", "")
    sw_ver = attrs.get("sw-version", "")
    doc_ver = attrs.get("doc-version", "")

    p_bg = w_el("p")
    pPr_bg = ET.SubElement(p_bg, W + "pPr")
    ET.SubElement(pPr_bg, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "240", W + "lineRule": "exact"})

    p_bg.append(
        make_anchored_image_run(
            rids["img_cover_bg"],
            doc_pr_id=90001,
            name="CoverBackground",
            cx=A4_W_EMU,
            cy=A4_H_EMU,
            pos_x=0,
            pos_y=0,
            behind_doc=True,
            rel_height=251658240,
        )
    )

    if "img_cover_product" in rids and product_img_dims is not None:
        pw, ph = product_img_dims
        box_w, box_h = 4896000, 4608000
        box_top = 1620000
        scale = min(box_w / pw, box_h / ph)
        cx, cy = int(pw * scale), int(ph * scale)
        pos_x = (A4_W_EMU - cx) // 2
        pos_y = box_top + (box_h - cy) // 2
        p_bg.append(
            make_anchored_image_run(
                rids["img_cover_product"],
                doc_pr_id=90002,
                name="CoverProductSoftware",
                cx=cx,
                cy=cy,
                pos_x=pos_x,
                pos_y=pos_y,
                behind_doc=False,
                rel_height=251659264,
            )
        )

    cover_sect = build_sect_pr(rids["hdr_blank"], rids["ftr_blank"])
    return [
        p_bg,
        make_para(title, sz=44, color=COLOR_TEXT, bold=True, align="left", before=9860, after=260),
        make_para(f"系统代号：{sys_code}", sz=22, color=COLOR_TEXT, align="left", before=0, after=100),
        make_para(f"软件版本号：{sw_ver}", sz=22, color=COLOR_TEXT, align="left", before=0, after=100),
        make_para(f"文档版本：{doc_ver}", sz=22, color=COLOR_TEXT, align="left", before=0, after=0),
        make_section_break_para(cover_sect),
    ]


def build_back_cover_paragraphs(rids: dict[str, str]) -> list[ET.Element]:
    p = w_el("p")
    p.append(
        make_anchored_image_run(
            rids["img_back_cover"],
            doc_pr_id=90003,
            name="BackCoverBackground",
            cx=A4_W_EMU,
            cy=A4_H_EMU,
            pos_x=0,
            pos_y=0,
            behind_doc=True,
            rel_height=251660288,
        )
    )
    return [p]


def clamp_drawing_width(el: ET.Element, max_w_emu: int) -> None:
    for container in list(el.findall(".//" + WP + "inline")) + list(el.findall(".//" + WP + "anchor")):
        ext = container.find(WP + "extent")
        if ext is None:
            continue
        cx = int(ext.get("cx", "0"))
        cy = int(ext.get("cy", "0"))
        if cx > max_w_emu and cx > 0:
            scale = max_w_emu / cx
            new_cx = int(cx * scale)
            new_cy = int(cy * scale)
            ext.set("cx", str(new_cx))
            ext.set("cy", str(new_cy))
            for a_ext in container.findall(".//" + A + "xfrm/" + A + "ext"):
                a_ext.set("cx", str(new_cx))
                a_ext.set("cy", str(new_cy))


def style_tables(body: ET.Element) -> None:
    """表格全部无底纹、全网格浅灰细框、深黑粗体表头、跨页续表头、固定满宽列宽、符号图标 10mm 居中。"""
    for tbl in body.findall(".//" + W + "tbl"):
        tblPr = ensure_child(tbl, "tblPr")
        tblW = ensure_child(tblPr, "tblW")
        tblW.set(W + "w", str(CONTENT_W))
        tblW.set(W + "type", "dxa")
        ensure_child(tblPr, "jc").set(W + "val", "center")
        ensure_child(tblPr, "tblLayout").set(W + "type", "fixed")
        remove_child(tblPr, "shd")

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

        bdr = ensure_child(tblPr, "tblBorders")
        bdr.clear()
        # 严格遵循 OOXML 顺序：top, left, bottom, right, insideH, insideV
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            ET.SubElement(bdr, W + side, {W + "val": "single", W + "sz": "4", W + "space": "0", W + "color": COLOR_BORDER})

        mar = ensure_child(tblPr, "tblCellMar")
        mar.clear()
        for side, val in [("top", "75"), ("left", "120"), ("bottom", "75"), ("right", "120")]:
            ET.SubElement(mar, W + side, {W + "w": val, W + "type": "dxa"})

        sort_tbl_pr(tblPr)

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
                remove_child(tcPr, "tcBorders")
                remove_child(tcPr, "shd")
                if is_header:
                    # 标题行使用原版柏楚深蓝底色 #1D2D6B；数据行保持全部无底纹
                    shd = ET.SubElement(tcPr, W + "shd")
                    shd.set(W + "val", "clear")
                    shd.set(W + "color", "auto")
                    shd.set(W + "fill", COLOR_HEADER_BG)

                col_w = col_widths[col_idx] if col_idx < len(col_widths) else CONTENT_W // max(len(tcs), 1)
                tcW = ensure_child(tcPr, "tcW")
                tcW.set(W + "w", str(col_w))
                tcW.set(W + "type", "dxa")
                ensure_child(tcPr, "vAlign").set(W + "val", "center")
                sort_tc_pr(tcPr)

                for p in tc.findall(".//" + W + "p"):
                    pPr = ensure_child(p, "pPr")
                    remove_child(pPr, "shd")
                    ind = ensure_child(pPr, "ind")
                    ind.attrib.clear()
                    ind.set(W + "left", "0")
                    ind.set(W + "firstLine", "0")
                    ind.set(W + "firstLineChars", "0")
                    sp = ensure_child(pPr, "spacing")
                    sp.set(W + "before", "20")
                    sp.set(W + "after", "20")
                    sp.set(W + "line", "280")
                    sp.set(W + "lineRule", "auto")
                    if p.find(".//" + W + "drawing") is not None:
                        ensure_child(pPr, "jc").set(W + "val", "center")
                        max_emu = 360000 if col_w <= 2200 else int(col_w * 635 * 0.8)  # 10mm = 360000 EMU
                        clamp_drawing_width(p, max_emu)
                    for r in p.findall(W + "r"):
                        rPr = ensure_child(r, "rPr")
                        set_fonts(rPr)
                        set_color(rPr, "FFFFFF" if is_header else COLOR_TEXT)
                        set_size(rPr, 20)
                        set_italic(rPr, False)
                        if is_header:
                            set_bold(rPr, True)


def build_header_xml(attrs: dict[str, str]) -> bytes:
    title = attrs.get("book-title", "")
    hdr = ET.Element(W + "hdr")
    hdr.append(make_para(title, sz=17, color=COLOR_MUTED, align="right", before=0, after=0))
    return ET.tostring(hdr, encoding="utf-8", xml_declaration=True)


def build_blank_hf_xml(tag: str) -> bytes:
    root = ET.Element(W + tag)
    root.append(w_el("p"))
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def build_footer_xml(website: str, *, page_align: str = "right", shaded_page_num: bool = False) -> bytes:
    ftr = ET.Element(W + "ftr")

    def styled_rPr(*, sz: int = 17, color: str = COLOR_MUTED, bold: bool = False) -> ET.Element:
        rPr = w_el("rPr")
        set_fonts(rPr)
        set_size(rPr, sz)
        set_color(rPr, color)
        set_bold(rPr, bold)
        set_italic(rPr, False)
        return rPr

    def append_page_field(p: ET.Element, *, sz: int, color: str, bold: bool, placeholder: str) -> None:
        r_beg = ET.SubElement(p, W + "r")
        r_beg.append(styled_rPr(sz=sz, color=color, bold=bold))
        ET.SubElement(r_beg, W + "fldChar", {W + "fldCharType": "begin"})
        r_ins = ET.SubElement(p, W + "r")
        r_ins.append(styled_rPr(sz=sz, color=color, bold=bold))
        instr = ET.SubElement(r_ins, W + "instrText")
        instr.set(f"{{{XML_NS}}}space", "preserve")
        instr.text = " PAGE "
        r_sep = ET.SubElement(p, W + "r")
        r_sep.append(styled_rPr(sz=sz, color=color, bold=bold))
        ET.SubElement(r_sep, W + "fldChar", {W + "fldCharType": "separate"})
        r_val = ET.SubElement(p, W + "r")
        r_val.append(styled_rPr(sz=sz, color=color, bold=bold))
        ET.SubElement(r_val, W + "t").text = placeholder
        r_end = ET.SubElement(p, W + "r")
        r_end.append(styled_rPr(sz=sz, color=color, bold=bold))
        ET.SubElement(r_end, W + "fldChar", {W + "fldCharType": "end"})

    # 正文页脚：对齐原版 BOCHU 文档——左侧 www.bochu.com，右侧深蓝底色(#002060)+白色页码方块（无边框两列表格实现，跨软件 100% 稳定对齐）
    if shaded_page_num:
        badge_w = 707  # ~12.5mm，对齐原版 448945 EMU
        left_w = CONTENT_W - badge_w
        tbl = w_el("tbl")
        tblPr = ET.SubElement(tbl, W + "tblPr")
        ET.SubElement(tblPr, W + "tblW", {W + "w": str(CONTENT_W), W + "type": "dxa"})
        bdr = ET.SubElement(tblPr, W + "tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            ET.SubElement(bdr, W + side, {W + "val": "none", W + "sz": "0", W + "space": "0", W + "color": "auto"})
        ET.SubElement(tblPr, W + "tblLayout", {W + "type": "fixed"})
        mar = ET.SubElement(tblPr, W + "tblCellMar")
        for side, val in [("top", "0"), ("left", "0"), ("bottom", "0"), ("right", "0")]:
            ET.SubElement(mar, W + side, {W + "w": val, W + "type": "dxa"})

        grid = ET.SubElement(tbl, W + "tblGrid")
        ET.SubElement(grid, W + "gridCol", {W + "w": str(left_w)})
        ET.SubElement(grid, W + "gridCol", {W + "w": str(badge_w)})

        tr = ET.SubElement(tbl, W + "tr")
        trPr = ET.SubElement(tr, W + "trPr")
        ET.SubElement(trPr, W + "trHeight", {W + "val": "480", W + "hRule": "atLeast"})

        # 左单元格：官网网址
        tc_left = ET.SubElement(tr, W + "tc")
        tcPr_l = ET.SubElement(tc_left, W + "tcPr")
        ET.SubElement(tcPr_l, W + "tcW", {W + "w": str(left_w), W + "type": "dxa"})
        ET.SubElement(tcPr_l, W + "vAlign", {W + "val": "center"})
        p_l = ET.SubElement(tc_left, W + "p")
        pPr_l = ET.SubElement(p_l, W + "pPr")
        ET.SubElement(pPr_l, W + "jc", {W + "val": "left"})
        ET.SubElement(pPr_l, W + "ind", {W + "firstLine": "0", W + "firstLineChars": "0"})
        ET.SubElement(pPr_l, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "240", W + "lineRule": "auto"})
        r_l = ET.SubElement(p_l, W + "r")
        r_l.append(styled_rPr(sz=17, color=COLOR_MUTED))
        t_l = ET.SubElement(r_l, W + "t")
        t_l.set(f"{{{XML_NS}}}space", "preserve")
        t_l.text = website

        # 右单元格：原版深蓝底色 #002060 + 白色居中页码
        tc_right = ET.SubElement(tr, W + "tc")
        tcPr_r = ET.SubElement(tc_right, W + "tcPr")
        ET.SubElement(tcPr_r, W + "tcW", {W + "w": str(badge_w), W + "type": "dxa"})
        ET.SubElement(tcPr_r, W + "shd", {W + "val": "clear", W + "color": "auto", W + "fill": COLOR_PAGE_BADGE})
        ET.SubElement(tcPr_r, W + "vAlign", {W + "val": "center"})
        p_r = ET.SubElement(tc_right, W + "p")
        pPr_r = ET.SubElement(p_r, W + "pPr")
        ET.SubElement(pPr_r, W + "jc", {W + "val": "center"})
        ET.SubElement(pPr_r, W + "ind", {W + "firstLine": "0", W + "firstLineChars": "0"})
        ET.SubElement(pPr_r, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "240", W + "lineRule": "auto"})
        append_page_field(p_r, sz=20, color="FFFFFF", bold=False, placeholder="1")

        ftr.append(tbl)
        # OOXML 规范要求表格后跟一个尾随段落
        p_tail = w_el("p")
        pPr_t = ET.SubElement(p_tail, W + "pPr")
        ET.SubElement(pPr_t, W + "ind", {W + "firstLine": "0", W + "firstLineChars": "0"})
        ET.SubElement(pPr_t, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "20", W + "lineRule": "exact"})
        ftr.append(p_tail)
        return ET.tostring(ftr, encoding="utf-8", xml_declaration=True)

    # 前置页/目录页页脚：左侧 www.bochu.com，中间无底色居中罗马数字页码
    p = w_el("p")
    pPr = ET.SubElement(p, W + "pPr")
    ET.SubElement(pPr, W + "ind", {W + "firstLine": "0", W + "firstLineChars": "0"})
    tabs = ET.SubElement(pPr, W + "tabs")
    if page_align == "center":
        ET.SubElement(tabs, W + "tab", {W + "val": "center", W + "pos": str(CONTENT_W // 2)})
    else:
        ET.SubElement(tabs, W + "tab", {W + "val": "right", W + "pos": str(CONTENT_W)})

    r_left = ET.SubElement(p, W + "r")
    r_left.append(styled_rPr())
    t_left = ET.SubElement(r_left, W + "t")
    t_left.set(f"{{{XML_NS}}}space", "preserve")
    t_left.text = website

    r_tab = ET.SubElement(p, W + "r")
    ET.SubElement(r_tab, W + "tab")

    append_page_field(p, sz=17, color=COLOR_MUTED, bold=False, placeholder="I" if page_align == "center" else "1")

    ftr.append(p)
    return ET.tostring(ftr, encoding="utf-8", xml_declaration=True)


def add_rels_and_content_types(
    rels_bytes: bytes, ct_bytes: bytes, product_img_ext: str | None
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
        "ftr_roman": next_rid("rIdFtrRoman"),
        "ftr_body": next_rid("rIdFtrBody"),
        "hdr_blank": next_rid("rIdHdrBlank"),
        "ftr_blank": next_rid("rIdFtrBlank"),
        "img_cover_bg": next_rid("rIdCoverBg"),
        "img_back_cover": next_rid("rIdBackCover"),
        "img_admon_icon": next_rid("rIdAdmonIcon"),
    }
    if product_img_ext:
        rids["img_cover_product"] = next_rid("rIdCoverProd")

    rel_specs = [
        (rids["hdr_main"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "header1.xml"),
        (rids["ftr_roman"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", "footer1.xml"),
        (rids["ftr_body"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", "footer2.xml"),
        (rids["hdr_blank"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", "header2.xml"),
        (rids["ftr_blank"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", "footer3.xml"),
        (rids["img_cover_bg"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "media/cover_bg.jpg"),
        (rids["img_back_cover"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "media/back_cover.jpg"),
        (rids["img_admon_icon"], "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "media/admon_icon.png"),
    ]
    if product_img_ext:
        rel_specs.append(
            (
                rids["img_cover_product"],
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                f"media/cover_product.{product_img_ext}",
            )
        )

    for rid, rel_type, target in rel_specs:
        ET.SubElement(rels_root, f"{{{REL_NS}}}Relationship", {"Id": rid, "Type": rel_type, "Target": target})
    new_rels = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    ET.register_namespace("", CT_NS)
    ct_root = ET.fromstring(ct_bytes)
    existing_exts = {el.get("Extension", "").lower() for el in ct_root if el.tag.endswith("Default")}
    for ext, mime in [("jpg", "image/jpeg"), ("jpeg", "image/jpeg"), ("png", "image/png")]:
        if ext not in existing_exts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": ext, "ContentType": mime})

    existing_parts = {el.get("PartName") for el in ct_root}
    for part, ctype in [
        ("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/header2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
        ("/word/footer1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
        ("/word/footer2.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
        ("/word/footer3.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"),
    ]:
        if part not in existing_parts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Override", {"PartName": part, "ContentType": ctype})
    new_ct = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    return new_rels, new_ct, rids


def polish_captions_and_bindings(body: ET.Element, admon_icon_rid: str) -> None:
    """
    1. 按章号为图题/表题补齐“图1-1 / 表1-1”原版编号格式，并显式关闭所有 run 的斜体；
    2. 图注与上方图片段落绑定（图片段落强制 keepNext + keepLines + 居中）；
    3. 表注与下方表格绑定（表注段落强制 keepNext + keepLines + 居中）；
    4. 警示块首段最前插入原版黄色三角小图标（4.2mm × 4.2mm）+ 正红 #FF0000 加粗“说明：/注意：/警告：/危险：”。
    """
    current_chapter = 0
    fig_idx = 0
    tbl_idx = 0
    icon_pr_id = 91000
    children = list(body)
    for i, el in enumerate(children):
        if el.tag != W + "p":
            continue
        pPr = el.find(W + "pPr")
        ps = pPr.find(W + "pStyle") if pPr is not None else None
        val = ps.get(W + "val") if ps is not None else None

        # 追踪当前章号（第N章）以实现 图N-M / 表N-M 按章编号
        if val == "Heading1":
            txt = "".join(t.text or "" for t in el.findall(".//" + W + "t"))
            m = re.match(r"^第\s*(\d+)\s*章", txt)
            if m:
                current_chapter = int(m.group(1))
                fig_idx = 0
                tbl_idx = 0

        # 强化警示块：段首插入原版黄色三角小图标 + 正红加粗关键词
        if val in ("AdmonitionNote", "AdmonitionCaution", "AdmonitionWarning", "AdmonitionDanger"):
            has_label = False
            for r in el.findall(W + "r"):
                rPr = r.find(W + "rPr")
                rs = rPr.find(W + "rStyle") if rPr is not None else None
                if rs is not None and rs.get(W + "val") == "AdmonitionLabel":
                    has_label = True
                    set_fonts(rPr)
                    set_color(rPr, COLOR_RED)
                    set_bold(rPr, True)
                    set_italic(rPr, False)
                    set_size(rPr, 22)
            if has_label:
                icon_pr_id += 1
                # 4.2mm × 4.2mm（151200 EMU）与 11pt 正文行高和谐匹配
                icon_run = make_inline_image_run(
                    admon_icon_rid, doc_pr_id=icon_pr_id, name=f"AdmonIcon{icon_pr_id}", cx=151200, cy=151200
                )
                sp_run = w_el("r")
                sp_t = ET.SubElement(sp_run, W + "t")
                sp_t.set(f"{{{XML_NS}}}space", "preserve")
                sp_t.text = " "
                insert_at = 1 if (len(el) > 0 and el[0].tag == W + "pPr") else 0
                el.insert(insert_at, sp_run)
                el.insert(insert_at, icon_run)

        # 图注处理（图1-1 格式）+ 与前一个图片段落绑定
        if val == "ImageCaption":
            pPr = ensure_child(el, "pPr")
            ensure_child(pPr, "jc").set(W + "val", "center")
            ensure_child(pPr, "keepLines")
            t_first = el.find(".//" + W + "t")
            if t_first is not None and t_first.text and not re.match(r"^图\s*\d+", t_first.text):
                fig_idx += 1
                prefix = f"图{current_chapter}-{fig_idx} " if current_chapter > 0 else f"图{fig_idx} "
                t_first.text = prefix + t_first.text
            for r in el.findall(W + "r"):
                rPr = ensure_child(r, "rPr")
                set_fonts(rPr)
                set_color(rPr, COLOR_TEXT)
                set_size(rPr, 20)
                set_bold(rPr, False)
                set_italic(rPr, False)
            for back in range(i - 1, max(-1, i - 4), -1):
                prev = children[back]
                if prev.tag == W + "p":
                    prev_pPr = ensure_child(prev, "pPr")
                    ensure_child(prev_pPr, "jc").set(W + "val", "center")
                    ensure_child(prev_pPr, "keepNext")
                    ensure_child(prev_pPr, "keepLines")
                    break

        # 表注处理（表1-1 格式）+ 与下方表格绑定
        elif val == "TableCaption":
            pPr = ensure_child(el, "pPr")
            ensure_child(pPr, "jc").set(W + "val", "center")
            ensure_child(pPr, "keepNext")
            ensure_child(pPr, "keepLines")
            t_first = el.find(".//" + W + "t")
            if t_first is not None and t_first.text and not re.match(r"^表\s*\d+", t_first.text):
                tbl_idx += 1
                prefix = f"表{current_chapter}-{tbl_idx} " if current_chapter > 0 else f"表{tbl_idx} "
                t_first.text = prefix + t_first.text
            for r in el.findall(W + "r"):
                rPr = ensure_child(r, "rPr")
                set_fonts(rPr)
                set_color(rPr, COLOR_TEXT)
                set_size(rPr, 21)
                set_bold(rPr, True)
                set_italic(rPr, False)


def polish_body_paragraphs(body: ET.Element) -> None:
    """
    精细校正正文段落与列表段落：
    1. 普通正文（FirstParagraph / BodyText）保留 2 字符首行缩进 + 两端对齐；
    2. 纯加粗短小标题（如“关于本文档”“关于本产品”“免责声明”）取消首行缩进并加 keepNext 绑定下方正文；
    3. 项目符号/编号列表项对齐原版：两端对齐、无首行缩进、宽松行距与段后间距。
    """
    for p in body.findall(W + "p"):
        pPr = p.find(W + "pPr")
        ps = pPr.find(W + "pStyle") if pPr is not None else None
        val = ps.get(W + "val") if ps is not None else None
        has_num = pPr is not None and pPr.find(W + "numPr") is not None

        # 列表项段落
        if has_num:
            pPr = ensure_child(p, "pPr")
            ensure_child(pPr, "widowControl").set(W + "val", "0")
            ensure_child(pPr, "jc").set(W + "val", "both")
            sp = ensure_child(pPr, "spacing")
            sp.set(W + "before", "0")
            sp.set(W + "after", "60")
            sp.set(W + "line", "380")
            sp.set(W + "lineRule", "atLeast")
            continue

        # 正文段落中的纯加粗短小标题（如法律及声明中的小节标题）
        if val in ("FirstParagraph", "BodyText"):
            if p.find(".//" + W + "drawing") is not None:
                continue
            runs = [r for r in p.findall(W + "r") if "".join(t.text or "" for t in r.findall(W + "t")).strip()]
            full_txt = "".join(t.text or "" for t in p.findall(".//" + W + "t")).strip()
            if not full_txt or not runs:
                continue
            all_bold = all(
                (r.find(f"{W}rPr/{W}b") is not None and r.find(f"{W}rPr/{W}b").get(W + "val") != "0")
                for r in runs
            )
            if all_bold and len(full_txt) <= 20 and not re.search(r"[。；！？：:.;!?]$", full_txt):
                pPr = ensure_child(p, "pPr")
                ensure_child(pPr, "keepNext")
                ensure_child(pPr, "jc").set(W + "val", "left")
                ind = ensure_child(pPr, "ind")
                ind.attrib.clear()
                ind.set(W + "left", "0")
                ind.set(W + "leftChars", "0")
                ind.set(W + "firstLine", "0")
                ind.set(W + "firstLineChars", "0")
                sp = ensure_child(pPr, "spacing")
                sp.set(W + "before", "160")
                sp.set(W + "after", "60")
                sp.set(W + "afterLines", "0")
                sp.set(W + "line", "360")
                sp.set(W + "lineRule", "auto")


def update_numbering_xml(raw_bytes: bytes) -> bytes:
    """对齐原版 BOCHU 列表缩进：一级 left=440 hanging=440（符号顶格、文字与正文首行 2 字符齐平），二级 left=880 hanging=440。"""
    root = ET.fromstring(raw_bytes)
    lvl_ind = {"0": ("440", "440"), "1": ("880", "440"), "2": ("1320", "440")}
    for abs_num in root.findall(W + "abstractNum"):
        for lvl in abs_num.findall(W + "lvl"):
            ilvl = lvl.get(W + "ilvl", "")
            if ilvl not in lvl_ind:
                continue
            left_v, hang_v = lvl_ind[ilvl]
            pPr = ensure_child(lvl, "pPr")
            ind = ensure_child(pPr, "ind")
            ind.attrib.clear()
            ind.set(W + "left", left_v)
            ind.set(W + "hanging", hang_v)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def populate_toc_sdt(body: ET.Element, toc_sdt: ET.Element) -> None:
    """
    将全书 Heading1/2/3 与书签锚点预填充进 Word TOC 域（带点状引导线、可点击跳转和 PAGEREF 域），
    确保在任意查看器/Word 中直接打开即完整显示目录，同时保留原生 Word 自动更新域能力。
    """
    entries: list[tuple[int, str, str | None]] = []
    children = list(body)
    for i, ch in enumerate(children):
        if ch.tag != W + "p":
            continue
        ps = ch.find(f"{W}pPr/{W}pStyle")
        val = ps.get(W + "val") if ps is not None else None
        if val not in ("Heading1", "Heading2", "Heading3"):
            continue
        txt = "".join(t.text or "" for t in ch.findall(".//" + W + "t")).strip()
        if not txt:
            continue
        lvl = int(val[-1])
        bm = None
        if i > 0 and children[i - 1].tag == W + "bookmarkStart":
            bm = children[i - 1].get(W + "name")
        else:
            b_in = ch.find(W + "bookmarkStart")
            if b_in is not None:
                bm = b_in.get(W + "name")
        entries.append((lvl, txt, bm))

    if not entries:
        return

    # 预估初始占位页码（前置页罗马数字 I/II，正文从 1 起；Word 打开更新域后自动替换为精确页码）
    roman_map = ["I", "II", "III", "IV", "V", "VI"]
    front_pg = 0
    body_pg = 0
    in_body = False
    entry_pages: list[str] = []
    for lvl, txt, _ in entries:
        if lvl == 1 and re.match(r"^第\s*\d+\s*章", txt):
            in_body = True
            body_pg = 1 if body_pg == 0 else body_pg + 2
        elif not in_body and lvl == 1:
            front_pg += 1
        if in_body:
            entry_pages.append(str(body_pg))
        else:
            entry_pages.append(roman_map[min(max(front_pg - 1, 0), len(roman_map) - 1)])

    sdt_content = ensure_child(toc_sdt, "sdtContent")
    sdt_content.clear()

    # 1. 目录大标题
    p_hdr = w_el("p")
    p_hdr_pr = ET.SubElement(p_hdr, W + "pPr")
    ET.SubElement(p_hdr_pr, W + "pStyle", {W + "val": "TOCHeading"})
    r_hdr = ET.SubElement(p_hdr, W + "r")
    r_hdr_pr = ET.SubElement(r_hdr, W + "rPr")
    set_fonts(r_hdr_pr)
    set_size(r_hdr_pr, 44)
    set_color(r_hdr_pr, COLOR_TEXT)
    set_bold(r_hdr_pr, True)
    set_italic(r_hdr_pr, False)
    ET.SubElement(r_hdr, W + "t").text = "目录"
    sdt_content.append(p_hdr)

    # 2. 逐条写入目录项（首条开启 Word 原生 TOC 域，末尾独立段落闭合 TOC 域，与 Word/WPS 原生结构一致）
    lvl_sz = {1: 22, 2: 20, 3: 20}
    lvl_ind = {1: "0", 2: "280", 3: "560"}

    for idx, ((lvl, txt, bm), pg_label) in enumerate(zip(entries, entry_pages)):
        p = w_el("p")
        pPr = ET.SubElement(p, W + "pPr")
        ET.SubElement(pPr, W + "pStyle", {W + "val": f"TOC{lvl}"})
        ET.SubElement(pPr, W + "ind", {W + "left": lvl_ind[lvl]})
        tabs = ET.SubElement(pPr, W + "tabs")
        ET.SubElement(tabs, W + "tab", {W + "val": "right", W + "leader": "dot", W + "pos": str(CONTENT_W)})

        # 首条开启 Word 原生 TOC 域
        if idx == 0:
            r_b = ET.SubElement(p, W + "r")
            ET.SubElement(r_b, W + "fldChar", {W + "fldCharType": "begin", W + "dirty": "true"})
            r_i = ET.SubElement(p, W + "r")
            ins = ET.SubElement(r_i, W + "instrText")
            ins.set(f"{{{XML_NS}}}space", "preserve")
            ins.text = ' TOC \\o "1-3" \\h \\z \\u '
            r_s = ET.SubElement(p, W + "r")
            ET.SubElement(r_s, W + "fldChar", {W + "fldCharType": "separate"})

        container = ET.SubElement(p, W + "hyperlink", {W + "anchor": bm, W + "history": "1"}) if bm else p

        def make_toc_rPr(bold: bool) -> ET.Element:
            rPr = w_el("rPr")
            set_fonts(rPr)
            set_size(rPr, lvl_sz[lvl])
            set_color(rPr, COLOR_TEXT)
            set_bold(rPr, bold)
            set_italic(rPr, False)
            return rPr

        # 目录标题文字
        r_txt = ET.SubElement(container, W + "r")
        r_txt.append(make_toc_rPr(lvl == 1))
        t_el = ET.SubElement(r_txt, W + "t")
        t_el.set(f"{{{XML_NS}}}space", "preserve")
        t_el.text = txt

        # 右对齐点状引导线 Tab
        r_tab = ET.SubElement(container, W + "r")
        r_tab.append(make_toc_rPr(False))
        ET.SubElement(r_tab, W + "tab")

        # 页码（带 PAGEREF 域，支持自动刷新）
        if bm:
            r_pb = ET.SubElement(container, W + "r")
            ET.SubElement(r_pb, W + "fldChar", {W + "fldCharType": "begin"})
            r_pi = ET.SubElement(container, W + "r")
            pins = ET.SubElement(r_pi, W + "instrText")
            pins.set(f"{{{XML_NS}}}space", "preserve")
            pins.text = f" PAGEREF {bm} \\h "
            r_ps = ET.SubElement(container, W + "r")
            ET.SubElement(r_ps, W + "fldChar", {W + "fldCharType": "separate"})
            r_pv = ET.SubElement(container, W + "r")
            r_pv.append(make_toc_rPr(False))
            ET.SubElement(r_pv, W + "t").text = pg_label
            r_pe = ET.SubElement(container, W + "r")
            ET.SubElement(r_pe, W + "fldChar", {W + "fldCharType": "end"})
        else:
            r_pv = ET.SubElement(container, W + "r")
            r_pv.append(make_toc_rPr(False))
            ET.SubElement(r_pv, W + "t").text = pg_label

        sdt_content.append(p)

    # 3. 独立末尾段落闭合外层 TOC 域（与 Word / WPS 原生生成结构一致）
    p_end = w_el("p")
    p_end_pr = ET.SubElement(p_end, W + "pPr")
    ET.SubElement(p_end_pr, W + "spacing", {W + "before": "0", W + "after": "0"})
    r_end = ET.SubElement(p_end, W + "r")
    ET.SubElement(r_end, W + "fldChar", {W + "fldCharType": "end"})
    sdt_content.append(p_end)


def update_document_xml(
    raw_bytes: bytes,
    attrs: dict[str, str],
    rids: dict[str, str],
    product_img_dims: tuple[int, int] | None,
) -> bytes:
    root = ET.fromstring(raw_bytes)
    body = root.find(W + "body")
    if body is None:
        return raw_bytes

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

    polish_captions_and_bindings(body, rids["img_admon_icon"])
    polish_body_paragraphs(body)
    style_tables(body)
    if toc_sdt is not None:
        populate_toc_sdt(body, toc_sdt)

    ch1_idx = None
    children = list(body)
    for i, ch in enumerate(children):
        if ch.tag == W + "p":
            ps = ch.find(f"{W}pPr/{W}pStyle")
            val = ps.get(W + "val") if ps is not None else None
            txt = "".join(t.text or "" for t in ch.findall(".//" + W + "t"))
            if val == "Heading1" and txt.startswith("第1章"):
                ch1_idx = i - 1 if (i > 0 and children[i - 1].tag == W + "bookmarkStart") else i
                break

    if ch1_idx is not None:
        if toc_sdt is not None:
            body.remove(toc_sdt)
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

        for ch in list(body)[ch1_idx : ch1_idx + 2]:
            if ch.tag == W + "p":
                ensure_child(ensure_child(ch, "pPr"), "pageBreakBefore").set(W + "val", "0")
                break

        front_sect = build_sect_pr(rids["hdr_main"], rids["ftr_roman"], pg_fmt="upperRoman", pg_start=1)
        body.insert(ch1_idx, make_section_break_para(front_sect))

    for ch in list(body):
        if ch.tag == W + "p":
            ps = ch.find(f"{W}pPr/{W}pStyle")
            if ps is not None and ps.get(W + "val") == "Heading1":
                ensure_child(ensure_child(ch, "pPr"), "pageBreakBefore").set(W + "val", "0")
                break

    for idx, el in enumerate(build_cover_paragraphs(attrs, rids, product_img_dims)):
        body.insert(idx, el)

    old_sect = body.find(W + "sectPr")
    if old_sect is not None:
        body.remove(old_sect)

    body_sect = build_sect_pr(rids["hdr_main"], rids["ftr_body"], pg_fmt="decimal", pg_start=1)
    body.append(make_section_break_para(body_sect))

    for el in build_back_cover_paragraphs(rids):
        body.append(el)

    body.append(build_sect_pr(rids["hdr_blank"], rids["ftr_blank"]))
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_settings_xml(raw_bytes: bytes) -> bytes:
    root = ET.fromstring(raw_bytes)
    ensure_child(root, "updateFields").set(W + "val", "true")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def polish(docx_path: Path, product: str) -> None:
    repo_root = Path(__file__).resolve().parents[2]
    antora_yml = repo_root / "products" / product / "antora.yml"
    attrs = parse_antora_attributes(antora_yml)
    website = attrs.get("company-website", "www.bochu.com")

    cover_bg_path = repo_root / "build-system" / "assets" / "cover-bg.jpg"
    back_cover_path = repo_root / "build-system" / "assets" / "back-cover.jpg"
    admon_icon_path = repo_root / "build-system" / "assets" / "icon-warn.png"
    product_img_path = find_product_cover_image(repo_root, product)
    product_img_ext = product_img_path.suffix.lstrip(".").lower() if product_img_path else None
    product_img_dims = get_image_dimensions(product_img_path) if product_img_path else None

    tmp_path = docx_path.with_suffix(".polished.docx")
    with zipfile.ZipFile(docx_path, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    new_rels, new_ct, rids = add_rels_and_content_types(
        items["word/_rels/document.xml.rels"], items["[Content_Types].xml"], product_img_ext
    )
    items["word/_rels/document.xml.rels"] = new_rels
    items["[Content_Types].xml"] = new_ct
    items["word/media/cover_bg.jpg"] = cover_bg_path.read_bytes()
    items["word/media/back_cover.jpg"] = back_cover_path.read_bytes()
    items["word/media/admon_icon.png"] = admon_icon_path.read_bytes()
    if product_img_path and product_img_ext:
        items[f"word/media/cover_product.{product_img_ext}"] = product_img_path.read_bytes()

    items["word/header1.xml"] = build_header_xml(attrs)
    items["word/header2.xml"] = build_blank_hf_xml("hdr")
    items["word/footer1.xml"] = build_footer_xml(website, page_align="center", shaded_page_num=False)
    items["word/footer2.xml"] = build_footer_xml(website, page_align="right", shaded_page_num=True)
    items["word/footer3.xml"] = build_blank_hf_xml("ftr")
    items["word/styles.xml"] = update_styles_xml(items["word/styles.xml"])
    if "word/numbering.xml" in items:
        items["word/numbering.xml"] = update_numbering_xml(items["word/numbering.xml"])
    items["word/document.xml"] = update_document_xml(items["word/document.xml"], attrs, rids, product_img_dims)
    if "word/settings.xml" in items:
        items["word/settings.xml"] = update_settings_xml(items["word/settings.xml"])

    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            zout.writestr(name, data)

    tmp_path.replace(docx_path)


def preprocess_docbook(xml_path: Path) -> None:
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
