#!/usr/bin/env bash
set -euo pipefail
export LANG="${LANG:-en_US.UTF-8}"
export LC_ALL="${LC_ALL:-en_US.UTF-8}"

# 多产品线 AsciiDoc 三端构建脚本（Web / PDF / DOCX）
# 用法：
#   ./build-system/scripts/build.sh web
#   ./build-system/scripts/build.sh pdf [产品线名，省略则构建全部]
#   ./build-system/scripts/build.sh docx [产品线名，省略则构建全部]
#   ./build-system/scripts/build.sh all
#
# OEM 换皮示例：
#   OEM_COMPANY="某设备厂" OEM_PRODUCT="LaserPro" ./build-system/scripts/build.sh pdf fscut9300

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
DIST_DIR="${ROOT_DIR}/dist"
TARGET="${1:-all}"
PRODUCT_FILTER="${2:-}"

list_products() {
  if [[ -n "${PRODUCT_FILTER}" ]]; then
    echo "${PRODUCT_FILTER}"
  else
    for dir in "${ROOT_DIR}"/products/*/; do
      [[ -f "${dir}/antora.yml" ]] && basename "${dir}"
    done
  fi
}

build_web() {
  echo "==> [Web] 构建多产品线文档中心（Antora + Pagefind）..."
  local antora_cmd=()
  if [[ -x "${ROOT_DIR}/node_modules/.bin/antora" ]]; then
    antora_cmd=("${ROOT_DIR}/node_modules/.bin/antora")
  elif command -v antora >/dev/null 2>&1; then
    antora_cmd=(antora)
  else
    echo "错误：未找到 antora，请在本地执行 npm install 或使用 Docker / build.bat 构建。" >&2
    exit 1
  fi

  (cd "${ROOT_DIR}" && "${antora_cmd[@]}" build-system/antora-playbook.yml)

  local pagefind_cmd=()
  if [[ -x "${ROOT_DIR}/node_modules/.bin/pagefind" ]]; then
    pagefind_cmd=("${ROOT_DIR}/node_modules/.bin/pagefind")
  elif command -v pagefind >/dev/null 2>&1; then
    pagefind_cmd=(pagefind)
  fi

  if [[ ${#pagefind_cmd[@]} -gt 0 ]]; then
    echo "==> [Web] 生成中文离线全文索引（Pagefind）..."
    (cd "${ROOT_DIR}" && "${pagefind_cmd[@]}" --site dist/web --force-language zh)
  fi
  echo "✔ Web 构建完成：${DIST_DIR}/web/index.html"
}

detect_fonts() {
  if [[ -f "${ROOT_DIR}/build-system/fonts/NotoSansSC-Regular.ttf" ]]; then
    FONTS_DIR="${ROOT_DIR}/build-system/fonts"
    CJK_NORMAL="NotoSansSC-Regular.ttf"
    CJK_BOLD="NotoSansSC-Bold.ttf"
  elif [[ -f "/System/Library/Fonts/STHeiti Light.ttc" ]]; then
    FONTS_DIR="/System/Library/Fonts"
    CJK_NORMAL="STHeiti Light.ttc"
    CJK_BOLD="STHeiti Medium.ttc"
  elif [[ -f "/System/Library/Fonts/Supplemental/Arial Unicode.ttf" ]]; then
    FONTS_DIR="/System/Library/Fonts/Supplemental"
    CJK_NORMAL="Arial Unicode.ttf"
    CJK_BOLD="Arial Unicode.ttf"
  elif [[ -f "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc" ]]; then
    FONTS_DIR="/usr/share/fonts/truetype/wqy"
    CJK_NORMAL="wqy-zenhei.ttc"
    CJK_BOLD="wqy-zenhei.ttc"
  elif [[ -d "/usr/share/fonts/truetype/noto" ]]; then
    FONTS_DIR="/usr/share/fonts/truetype/noto"
    CJK_NORMAL="NotoSansSC-Regular.ttf"
    CJK_BOLD="NotoSansSC-Bold.ttf"
  else
    FONTS_DIR="${ROOT_DIR}/build-system/fonts"
    CJK_NORMAL="NotoSansSC-Regular.ttf"
    CJK_BOLD="NotoSansSC-Bold.ttf"
  fi
}

build_pdf_one() {
  local product="$1"
  local book_adoc="${ROOT_DIR}/products/${product}/modules/ROOT/book.adoc"
  local out_pdf="${DIST_DIR}/pdf/${product}-manual.pdf"
  mkdir -p "${DIST_DIR}/pdf"

  if ! command -v asciidoctor-pdf >/dev/null 2>&1; then
    echo "错误：未检测到 asciidoctor-pdf，请执行 brew install asciidoctor 或使用 Dockerfile 构建。" >&2
    exit 1
  fi

  echo "==> [PDF] 构建产品线：${product} ..."
  local attrs=()
  while IFS=$'\t' read -r flag kv; do
    attrs+=("${flag}" "${kv}")
  done < <(python3 "${ROOT_DIR}/build-system/scripts/render_cover.py" "${product}" --print-attrs)

  detect_fonts

  local runtime_theme="${ROOT_DIR}/build-system/pdf-theme/.generated/runtime-theme.yml"
  mkdir -p "$(dirname "${runtime_theme}")"
  cat > "${runtime_theme}" <<EOF
extends: ../industrial-theme.yml
font:
  catalog:
    merge: true
    CJK:
      normal: "${CJK_NORMAL}"
      bold: "${CJK_BOLD}"
      italic: "${CJK_NORMAL}"
      bold_italic: "${CJK_BOLD}"
EOF

  asciidoctor-pdf \
    -a scripts=cjk \
    -a pdf-theme="${runtime_theme}" \
    -a pdf-fontsdir="${FONTS_DIR};GEM_FONTS_DIR" \
    "${attrs[@]}" \
    -o "${out_pdf}" \
    "${book_adoc}"

  echo "✔ PDF 构建完成：${out_pdf}"
}

build_docx_one() {
  local product="$1"
  local book_adoc="${ROOT_DIR}/products/${product}/modules/ROOT/book.adoc"
  local tmp_xml="${DIST_DIR}/docx/.tmp-${product}.xml"
  local out_docx="${DIST_DIR}/docx/${product}-manual.docx"
  mkdir -p "${DIST_DIR}/docx"

  for cmd in asciidoctor pandoc; do
    if ! command -v "${cmd}" >/dev/null 2>&1; then
      echo "错误：未检测到 ${cmd}，请安装后重试（或使用 Dockerfile 构建）。" >&2
      exit 1
    fi
  done

  echo "==> [DOCX] 构建产品线：${product} ..."
  local attrs=()
  while IFS=$'\t' read -r flag kv; do
    attrs+=("${flag}" "${kv}")
  done < <(python3 "${ROOT_DIR}/build-system/scripts/render_cover.py" "${product}" --print-attrs)

  asciidoctor \
    -b docbook5 \
    "${attrs[@]}" \
    -o "${tmp_xml}" \
    "${book_adoc}"

  # 将 AsciiDoc [discrete] 生成的 DocBook <bridgehead> 转为加粗小标题，避免在 Word 中退化为普通正文
  python3 "${ROOT_DIR}/build-system/scripts/polish_docx.py" --preprocess-docbook "${tmp_xml}"

  local ref_args=()
  if [[ -f "${ROOT_DIR}/build-system/docx-theme/reference.docx" ]]; then
    ref_args=(--reference-doc="${ROOT_DIR}/build-system/docx-theme/reference.docx")
  fi

  pandoc \
    -f docbook \
    -t docx \
    --toc \
    -M toc-title="目录" \
    --resource-path="${ROOT_DIR}/products/${product}/modules/ROOT:${ROOT_DIR}/products/${product}/modules/ROOT/images:${ROOT_DIR}/docs-common/modules/ROOT/images" \
    --lua-filter="${ROOT_DIR}/build-system/docx-theme/filters/admonitions.lua" \
    "${ref_args[@]}" \
    -o "${out_docx}" \
    "${tmp_xml}"

  python3 "${ROOT_DIR}/build-system/scripts/polish_docx.py" "${out_docx}" "${product}"

  rm -f "${tmp_xml}"
  echo "✔ DOCX 构建完成：${out_docx}"
}

case "${TARGET}" in
  web)
    build_web
    ;;
  pdf)
    for p in $(list_products); do build_pdf_one "${p}"; done
    ;;
  docx)
    for p in $(list_products); do build_docx_one "${p}"; done
    ;;
  all)
    build_web
    for p in $(list_products); do
      build_pdf_one "${p}"
      build_docx_one "${p}"
    done
    ;;
  *)
    echo "用法: $0 {web|pdf|docx|all} [product_name]" >&2
    exit 1
    ;;
esac
