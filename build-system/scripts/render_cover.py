#!/usr/bin/env python3
"""
从产品线的 antora.yml 读取元数据：
1) 使用 build-system/assets/cover-bg.jpg 作为全出血底图、自动嵌入产品专属软件图（cover-product.png，可选），
   生成对应产品线的 PDF 动态封面 SVG；
2) 使用 build-system/assets/back-cover.jpg 作为 PDF 封底图；
3) 输出 asciidoctor -a 属性参数供 PDF/DOCX 构建脚本复用（单一数据源）。
零第三方依赖（仅使用 Python 标准库）。
"""

import argparse
import base64
import html
import re
import struct
import sys
from pathlib import Path


def parse_antora_attributes(antora_yml: Path) -> dict[str, str]:
    """轻量解析 antora.yml 中的 asciidoc.attributes 键值对。"""
    attrs: dict[str, str] = {}
    in_attrs = False
    attrs_indent = None

    for raw_line in antora_yml.read_text(encoding="utf-8").splitlines():
        stripped = raw_line.strip()
        if not stripped or stripped.startswith("#"):
            continue

        indent = len(raw_line) - len(raw_line.lstrip(" "))
        if re.match(r"^attributes\s*:\s*$", stripped):
            in_attrs = True
            attrs_indent = indent
            continue

        if in_attrs:
            if indent <= (attrs_indent or 0):
                in_attrs = False
                continue
            m = re.match(r"^([A-Za-z0-9_-]+)\s*:\s*(.*)$", stripped)
            if m:
                key = m.group(1)
                val = m.group(2).strip()
                if (val.startswith("'") and val.endswith("'")) or (
                    val.startswith('"') and val.endswith('"')
                ):
                    val = val[1:-1]
                attrs[key] = val

    return attrs


def get_image_dimensions(path: Path) -> tuple[int, int]:
    """无需 Pillow 获取 PNG / JPEG 像素宽高。"""
    data = path.read_bytes()
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return w, h
    i = 2
    while i < len(data):
        while i < len(data) and data[i] == 0xFF:
            i += 1
        if i >= len(data):
            break
        marker = data[i]
        i += 1
        if marker in (0xC0, 0xC1, 0xC2):
            h, w = struct.unpack(">HH", data[i + 3 : i + 7])
            return w, h
        length = struct.unpack(">H", data[i : i + 2])[0]
        i += length
    return (1440, 1440)


def file_to_data_uri(path: Path) -> str:
    ext = path.suffix.lower()
    mime = "image/png" if ext == ".png" else "image/jpeg"
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def find_product_cover_image(repo_root: Path, product: str) -> Path | None:
    img_dir = repo_root / "products" / product / "modules" / "ROOT" / "images"
    for name in ("cover-product.png", "cover-product.jpg", "cover-product.jpeg"):
        p = img_dir / name
        if p.exists():
            return p
    return None


def build_product_image_svg_tag(img_path: Path | None) -> str:
    """在封面展示台区域（box: x=107..487, y=130..490）按原图比例居中嵌入软件展示图。"""
    if img_path is None:
        return ""
    pw, ph = get_image_dimensions(img_path)
    box_x, box_y, box_w, box_h = 107.5, 130.0, 380.0, 360.0
    scale = min(box_w / pw, box_h / ph)
    w, h = pw * scale, ph * scale
    x = box_x + (box_w - w) / 2.0
    y = box_y + (box_h - h) / 2.0
    uri = file_to_data_uri(img_path)
    return f'<image href="{uri}" x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" preserveAspectRatio="xMidYMid meet"/>'


def render_cover_svg(repo_root: Path, product: str, out_path: Path, attrs: dict[str, str]) -> None:
    template_path = repo_root / "build-system" / "pdf-theme" / "cover.svg.tmpl"
    cover_bg = repo_root / "build-system" / "assets" / "cover-bg.jpg"
    product_img = find_product_cover_image(repo_root, product)

    content = template_path.read_text(encoding="utf-8")
    content = content.replace("{{COVER_BG_DATA_URI}}", file_to_data_uri(cover_bg))
    content = content.replace("{{PRODUCT_IMAGE_TAG}}", build_product_image_svg_tag(product_img))

    mapping = {
        "{{BOOK_TITLE}}": attrs.get("book-title", ""),
        "{{SYSTEM_CODE}}": attrs.get("system-code", ""),
        "{{SW_VERSION}}": attrs.get("sw-version", ""),
        "{{DOC_VERSION}}": attrs.get("doc-version", ""),
    }
    for placeholder, value in mapping.items():
        content = content.replace(placeholder, html.escape(value))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Render product cover SVG and export AsciiDoc attrs.")
    parser.add_argument("product", help="产品线目录名，例如 fscut9300")
    parser.add_argument("--print-attrs", action="store_true", help="输出供 asciidoctor 使用的 -a 参数列表")
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parents[2]
    antora_yml = repo_root / "products" / args.product / "antora.yml"
    if not antora_yml.exists():
        print(f"错误：找不到产品线配置文件 {antora_yml}", file=sys.stderr)
        return 1

    attrs = parse_antora_attributes(antora_yml)
    gen_dir = repo_root / "build-system" / "pdf-theme" / ".generated"
    cover_out = gen_dir / f"{args.product}-cover.svg"
    back_img = repo_root / "build-system" / "assets" / "back-cover.jpg"

    render_cover_svg(repo_root, args.product, cover_out, attrs)

    if args.print_attrs:
        skip = {"common-partials", "common-images"}
        for k, v in attrs.items():
            if k in skip:
                continue
            print(f"-a\t{k}={v}")
        print(f"-a\tfront-cover-image=image:{cover_out}[]")
        print(f"-a\tback-cover-image=image:{back_img}[]")
        print("-a\t!title-page")
    else:
        print(f"Generated: {cover_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
