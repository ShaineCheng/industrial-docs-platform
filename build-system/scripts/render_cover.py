#!/usr/bin/env python3
"""
从产品线的 antora.yml 读取元数据（支持命令行或环境变量 OEM 换皮覆盖），
1) 动态生成对应产品线的 PDF 封面/封底 SVG；
2) 输出 asciidoctor -a 属性参数供 PDF/DOCX 构建脚本复用（单一数据源）。
零第三方依赖（仅使用 Python 标准库）。
"""

import argparse
import html
import os
import re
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


def apply_oem_overrides(attrs: dict[str, str], cli_overrides: list[str]) -> dict[str, str]:
    env_map = {
        "OEM_COMPANY": "company-name",
        "OEM_COMPANY_FULL": "company-full-name",
        "OEM_WEBSITE": "company-website",
        "OEM_PRODUCT": "product-name",
        "OEM_SYSTEM_CODE": "system-code",
        "OEM_SW_VERSION": "sw-version",
        "OEM_DOC_VERSION": "doc-version",
    }
    for env_key, attr_key in env_map.items():
        if os.environ.get(env_key):
            attrs[attr_key] = os.environ[env_key]

    for item in cli_overrides:
        if "=" in item:
            k, v = item.split("=", 1)
            attrs[k.strip()] = v.strip()
    return attrs


def render_svg(template_path: Path, out_path: Path, attrs: dict[str, str]) -> None:
    content = template_path.read_text(encoding="utf-8")
    mapping = {
        "{{COMPANY_NAME}}": attrs.get("company-name", ""),
        "{{COMPANY_FULL_NAME}}": attrs.get("company-full-name", attrs.get("company-name", "")),
        "{{COMPANY_WEBSITE}}": attrs.get("company-website", ""),
        "{{PRODUCT_NAME}}": attrs.get("product-name", ""),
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
    parser.add_argument("--override", action="append", default=[], help="覆盖属性，格式 key=value")
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parents[2]
    antora_yml = repo_root / "products" / args.product / "antora.yml"
    if not antora_yml.exists():
        print(f"错误：找不到产品线配置文件 {antora_yml}", file=sys.stderr)
        return 1

    attrs = apply_oem_overrides(parse_antora_attributes(antora_yml), args.override)
    gen_dir = repo_root / "build-system" / "pdf-theme" / ".generated"
    cover_out = gen_dir / f"{args.product}-cover.svg"
    back_out = gen_dir / f"{args.product}-back-cover.svg"

    render_svg(repo_root / "build-system" / "pdf-theme" / "cover.svg.tmpl", cover_out, attrs)
    render_svg(repo_root / "build-system" / "pdf-theme" / "back-cover.svg.tmpl", back_out, attrs)

    if args.print_attrs:
        # 忽略 Antora 专用的路径属性，其余统一传给 asciidoctor
        skip = {"common-partials", "common-images"}
        for k, v in attrs.items():
            if k in skip:
                continue
            print(f"-a\t{k}={v}")
        print(f"-a\tfront-cover-image=image:{cover_out}[]")
        print(f"-a\tback-cover-image=image:{back_out}[]")
        print("-a\t!title-page")
    else:
        print(f"Generated: {cover_out}")
        print(f"Generated: {back_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
