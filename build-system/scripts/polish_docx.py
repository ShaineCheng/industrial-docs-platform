#!/usr/bin/env python3
"""
工业手册 DOCX 样式精修后处理脚本（零第三方依赖，纯 Python 标准库 OOXML 操作）
严格对齐原版 BOCHU 工业手册版式规范：
1. 4 个独立 Word 分节：
   - 节 1：封面页（无页眉页脚；全出血原版封面底图 cover-bg.jpg + 上方预留产品软件展示图空间 + 下方白色区书名与版本信息）
   - 节 2：前置页（法律及声明、前言与符号约定、修订历史）+ 目录页（位于前言之后、第1章之前；页脚左侧 www.bochu.com，罗马数字页码 I/II/III 居中）
   - 节 3：正文（第1章起；页脚左侧 www.bochu.com，阿拉伯页码从 1 重新编号）
   - 节 4：封底页（无页眉页脚；全出血原版封底图 back-cover.jpg）
2. 统一中文字体（微软雅黑 / Arial）、干净无横线标题、图题/表题自动编号与居中防拆分；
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

# A4 页面尺寸（twips 与 EMU）
A4_W = 11906
A4_H = 16838
A4_W_EMU = 7560000    # 210mm
A4_H_EMU = 10692000   # 297mm
MARGIN_TB = 1247      # ~22mm
MARGIN_LR = 1020      # ~18mm
CONTENT_W = A4_W - MARGIN_LR * 2  # 9866 twips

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
    """构建标准 OOXML 绝对定位图片 Run（支持全出血背景图 behindDoc=1 与前景叠图 behindDoc=0）。"""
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


def update_styles_xml(raw_bytes: bytes) -> bytes:
    root = ET.fromstring(raw_bytes)
    styles_by_id = {st.get(W + "styleId"): st for st in root.findall(W + "style")}

    doc_defaults = ensure_child(root, "docDefaults")
    rPr_def = ensure_child(ensure_child(doc_defaults, "rPrDefault"), "rPr")
    set_fonts(rPr_def)
    set_size(rPr_def, 21)
    set_color(rPr_def, "1F2937")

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

    # 各级标题样式（干净无下横线）
    heading_cfg = {
        "Heading1": {"sz": 34, "color": "0F2B5B", "before": "200", "after": "160", "pageBreak": True},
        "Heading2": {"sz": 27, "color": "0F2B5B", "before": "260", "after": "120", "pageBreak": False},
        "Heading3": {"sz": 23, "color": "1E3A8A", "before": "200", "after": "80", "pageBreak": False},
        "TOCHeading": {"sz": 32, "color": "0F2B5B", "before": "120", "after": "180", "pageBreak": True},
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
        old_bdr = pPr.find(W + "pBdr")
        if old_bdr is not None:
            pPr.remove(old_bdr)
        sp = ensure_child(pPr, "spacing")
        sp.set(W + "before", cfg["before"])
        sp.set(W + "after", cfg["after"])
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


def build_cover_paragraphs(
    attrs: dict[str, str],
    rids: dict[str, str],
    product_img_dims: tuple[int, int] | None,
) -> list[ET.Element]:
    """
    封面页结构：
    - 全出血背景图（cover-bg.jpg，behindDoc=1，自带 BOCHU Logo、标语、底部 www.bochu.com 与双二维码）
    - 上方展示台区（距页顶 45mm~172mm）留出软件图空间；若产品提供了 cover-product.png 则自动居中叠放
    - 下方白色区（距页顶约 196mm）排布书名、系统代号、软件版本号、文档版本（不写多余公司名与网址）
    """
    title = attrs.get("book-title", "")
    sys_code = attrs.get("system-code", "")
    sw_ver = attrs.get("sw-version", "")
    doc_ver = attrs.get("doc-version", "")

    # 段落 1：承载封面全出血背景图 + 可选的产品软件图，同时用空行/间距为上方展示台预留约 173mm 空间
    p_bg = w_el("p")
    pPr_bg = ET.SubElement(p_bg, W + "pPr")
    ET.SubElement(pPr_bg, W + "spacing", {W + "before": "0", W + "after": "0", W + "line": "240", W + "lineRule": "exact"})

    # 1) 全出血封面底图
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

    # 2) 上方产品软件展示图（如有）
    if "img_cover_product" in rids and product_img_dims is not None:
        pw, ph = product_img_dims
        # 展示台区域：宽 136mm(4896000 EMU)，高 128mm(4608000 EMU)，顶部起于 45mm(1620000 EMU)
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

    # 3) 撑开上方展示台预留区，使下方书名稳稳落在背景图下半部分的纯白区域（距页顶 ~198mm，远高于底图二维码区 ~256mm）
    # 顶边距 22mm(1247 twips) + 段落1(240 twips) + 书名段前 9750 twips(~172mm) ≈ 198mm
    cover_sect = build_sect_pr(rids["hdr_blank"], rids["ftr_blank"])
    return [
        p_bg,
        make_para(title, sz=42, color="0F2B5B", bold=True, align="left", before=9750, after=260),
        make_para(f"系统代号：{sys_code}", sz=23, color="334155", align="left", before=0, after=100),
        make_para(f"软件版本号：{sw_ver}", sz=23, color="334155", align="left", before=0, after=100),
        make_para(f"文档版本：{doc_ver}", sz=23, color="334155", align="left", before=0, after=0),
        make_section_break_para(cover_sect),
    ]


def build_back_cover_paragraphs(rids: dict[str, str]) -> list[ET.Element]:
    """封底页：直接使用全出血原版封底图 back-cover.jpg（不叠加多余文字）。"""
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
    """若单元格内图片超出列宽或图标上限，按原宽高比等比缩放，防止撑爆表格。"""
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
    for tbl in body.findall(".//" + W + "tbl"):
        tblPr = ensure_child(tbl, "tblPr")
        tblW = ensure_child(tblPr, "tblW")
        tblW.set(W + "w", str(CONTENT_W))
        tblW.set(W + "type", "dxa")
        ensure_child(tblPr, "jc").set(W + "val", "center")
        ensure_child(tblPr, "tblLayout").set(W + "type", "fixed")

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
        for side, clr in [
            ("top", "CBD5E1"),
            ("bottom", "CBD5E1"),
            ("left", "CBD5E1"),
            ("right", "CBD5E1"),
            ("insideH", "E2E8F0"),
            ("insideV", "E2E8F0"),
        ]:
            ET.SubElement(bdr, W + side, {W + "val": "single", W + "sz": "4", W + "space": "0", W + "color": clr})

        mar = ensure_child(tblPr, "tblCellMar")
        mar.clear()
        for side, val in [("top", "75"), ("bottom", "75"), ("left", "120"), ("right", "120")]:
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
                col_w = col_widths[col_idx] if col_idx < len(col_widths) else CONTENT_W // max(len(tcs), 1)
                tcW = ensure_child(tcPr, "tcW")
                tcW.set(W + "w", str(col_w))
                tcW.set(W + "type", "dxa")
                ensure_child(tcPr, "vAlign").set(W + "val", "center")

                # 单元格内段落保持紧凑行距；若含图片（如符号约定表图标），居中并限制最大宽度（窄列图标 <= 10.5mm）
                for p in tc.findall(".//" + W + "p"):
                    pPr = ensure_child(p, "pPr")
                    sp = ensure_child(pPr, "spacing")
                    sp.set(W + "before", "20")
                    sp.set(W + "after", "20")
                    sp.set(W + "line", "260")
                    sp.set(W + "lineRule", "auto")
                    if p.find(".//" + W + "drawing") is not None:
                        ensure_child(pPr, "jc").set(W + "val", "center")
                        # 窄列（< 2200 twips ≈ 38mm）按原版符号图标 10.5mm(378000 EMU) 钳制；宽列按列宽 80% 钳制
                        max_emu = 378000 if col_w <= 2200 else int(col_w * 635 * 0.8)
                        clamp_drawing_width(p, max_emu)

                if is_header:
                    shd = ensure_child(tcPr, "shd")
                    shd.set(W + "val", "clear")
                    shd.set(W + "color", "auto")
                    shd.set(W + "fill", "1D2D6B")
                    for p in tc.findall(".//" + W + "p"):
                        for r in p.findall(W + "r"):
                            rPr = ensure_child(r, "rPr")
                            set_fonts(rPr)
                            set_color(rPr, "FFFFFF")
                            set_bold(rPr, True)
                            set_size(rPr, 19)
                else:
                    if idx % 2 == 0:
                        shd = ensure_child(tcPr, "shd")
                        shd.set(W + "val", "clear")
                        shd.set(W + "color", "auto")
                        shd.set(W + "fill", "F8FAFC")
                    for p in tc.findall(".//" + W + "p"):
                        for r in p.findall(W + "r"):
                            rPr = ensure_child(r, "rPr")
                            set_fonts(rPr)
                            set_size(rPr, 19)


def build_header_xml(attrs: dict[str, str]) -> bytes:
    """页眉干净无底边横线。"""
    title = attrs.get("book-title", "")
    hdr = ET.Element(W + "hdr")
    hdr.append(make_para(title, sz=17, color="64748B", align="right", before=0, after=0))
    return ET.tostring(hdr, encoding="utf-8", xml_declaration=True)


def build_blank_hf_xml(tag: str) -> bytes:
    root = ET.Element(W + tag)
    root.append(w_el("p"))
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def build_footer_xml(website: str, *, page_align: str = "right") -> bytes:
    """
    页脚干净无顶边横线，左侧显示官网网址（www.bochu.com）：
    - page_align='center'：罗马数字前置页，页码居中；
    - page_align='right' ：正文阿拉伯页，页码居右。
    """
    ftr = ET.Element(W + "ftr")
    p = w_el("p")
    pPr = ET.SubElement(p, W + "pPr")
    tabs = ET.SubElement(pPr, W + "tabs")
    if page_align == "center":
        ET.SubElement(tabs, W + "tab", {W + "val": "center", W + "pos": str(CONTENT_W // 2)})
    else:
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
    t_left.text = website

    r_tab = ET.SubElement(p, W + "r")
    ET.SubElement(r_tab, W + "tab")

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
    ET.SubElement(r_val, W + "t").text = "I" if page_align == "center" else "1"
    r_end = ET.SubElement(p, W + "r")
    ET.SubElement(r_end, W + "fldChar", {W + "fldCharType": "end"})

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


def number_captions(body: ET.Element) -> None:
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

    number_captions(body)
    style_tables(body)

    # 把目录移到“前言与修订历史之后、第1章之前”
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

        # 节 2（前置页 + 目录）：页脚左侧 www.bochu.com，罗马数字页码 I, II, III 居中
        front_sect = build_sect_pr(rids["hdr_main"], rids["ftr_roman"], pg_fmt="upperRoman", pg_start=1)
        body.insert(ch1_idx, make_section_break_para(front_sect))

    for ch in list(body):
        if ch.tag == W + "p":
            ps = ch.find(f"{W}pPr/{W}pStyle")
            if ps is not None and ps.get(W + "val") == "Heading1":
                ensure_child(ensure_child(ch, "pPr"), "pageBreakBefore").set(W + "val", "0")
                break

    # 节 1（封面页）：全出血原版底图 + 上方软件图空间 + 下方书名与版本号
    for idx, el in enumerate(build_cover_paragraphs(attrs, rids, product_img_dims)):
        body.insert(idx, el)

    old_sect = body.find(W + "sectPr")
    if old_sect is not None:
        body.remove(old_sect)

    # 节 3（正文第1章起）：页脚左侧 www.bochu.com，阿拉伯数字页码从 1 开始
    body_sect = build_sect_pr(rids["hdr_main"], rids["ftr_body"], pg_fmt="decimal", pg_start=1)
    body.append(make_section_break_para(body_sect))

    # 节 4（封底页）：全出血原版封底图，无页眉页脚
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
    if product_img_path and product_img_ext:
        items[f"word/media/cover_product.{product_img_ext}"] = product_img_path.read_bytes()

    items["word/header1.xml"] = build_header_xml(attrs)
    items["word/header2.xml"] = build_blank_hf_xml("hdr")
    items["word/footer1.xml"] = build_footer_xml(website, page_align="center")  # 罗马数字页：页码居中
    items["word/footer2.xml"] = build_footer_xml(website, page_align="right")   # 正文阿拉伯页：页码居右
    items["word/footer3.xml"] = build_blank_hf_xml("ftr")                       # 封面/封底：无页脚
    items["word/styles.xml"] = update_styles_xml(items["word/styles.xml"])
    items["word/document.xml"] = update_document_xml(items["word/document.xml"], attrs, rids, product_img_dims)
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
