# 多产品线工业手册 AsciiDoc 三端发布工程

基于 **AsciiDoc** 的单一数据源（Single Source of Truth）文档平台，面向多产品线与多版本管理，一键输出 **网页（Web）+ PDF + DOCX** 三条交付链路。

## 快速开始（Windows / macOS / Linux 通用）

只需安装 [Docker Desktop](https://www.docker.com/products/docker-desktop/)，**无需单独安装 Node、Ruby、Pandoc、Python 或中文字体**。在项目根目录直接运行以下统一命令：

```bash
# 1. 一键构建全部产品线的 Web + PDF + DOCX
docker compose run --rm docs

# 2. 按需单独构建某一端或指定产品线
docker compose run --rm docs web
docker compose run --rm docs pdf fscut9300
docker compose run --rm docs docx fscut9300

# 3. 启动本地网页预览（打开 http://localhost:8765）
docker compose up preview
```

构建产物统一输出在 `dist/` 目录：
- **网页文档中心**：`dist/web/index.html`（含 Pagefind 中文搜索）
- **PDF 印刷版**：`dist/pdf/<产品线>-manual.pdf`
- **Word 交付版**：`dist/docx/<产品线>-manual.docx`

> 首次运行会自动拉取或构建工具链镜像；如需手动更新本地镜像，执行 `docker compose build`。

## 目录结构

```text
.
├── docs-common/                    # 全公司公共资产库（法律声明、符号约定、可复用模块与图标）
├── products/                       # 各产品线独立手册
│   ├── fscut9300/                  # 示例产品线 A：三维五轴（启用 feat-rtcp）
│   └── fscut8000/                  # 示例产品线 B：高功率平面（自动裁剪五轴内容）
├── build-system/
│   ├── antora-playbook.yml         # 网页门户总控配置
│   ├── pdf-theme/                  # PDF 中文主题与动态封面/封底模板
│   ├── docx-theme/                 # Word 基准模板与 Pandoc Lua Filter
│   ├── fonts/                      # 可选：放入自定义思源黑体 TTF 覆盖默认字体
│   ├── vale/                       # 术语与错别字检查规则
│   └── scripts/                    # build.sh / render_cover.py / polish_docx.py
├── compose.yaml                    # 全平台统一构建与预览入口
├── Dockerfile                      # 跨平台工具链镜像定义
└── .github/workflows/              # 推送 main 自动部署网页与 PDF/DOCX，推送 v* 自动发布 Release
```

## 新增一条产品线

1. 复制 `products/fscut9300` 为 `products/<新产品代号>`；
2. 修改新目录下的 `antora.yml`（产品名、系统代号、版本号与特性开关 `feat-*`）；
3. 在 `build-system/antora-playbook.yml` 的 `start_paths` 中追加 `products/<新产品代号>`；
4. 提交 Git 后运行 `docker compose run --rm docs`（或直接 `git push` 由 GitHub Actions 自动上线）。
