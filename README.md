# 多产品线工业手册 AsciiDoc 三端发布工程

基于 **AsciiDoc** 的单一数据源（Single Source of Truth）文档平台，面向多产品线与多版本管理，推送代码即由云端全自动输出 **网页（Web）+ PDF + DOCX** 三条交付链路。

> 📘 新手详细图文操作指南请看：[使用手册.md](使用手册.md)

## 快速开始（Windows / macOS / Linux 通用，免 Docker、零本地构建依赖）

**无需安装 Docker Desktop，也无需安装 Node、Ruby、Pandoc、Python 或中文字体。** 本地只需安装 [VS Code](https://code.visualstudio.com/)（推荐装 `AsciiDoc` 预览插件）和 [Git](https://git-scm.com/downloads)（临时改错别字甚至可直接在 GitHub 仓库页面按 `.` 键在线编辑）：

```bash
# 1. 拉取仓库（首次执行）
git clone https://github.com/ShaineCheng/industrial-docs-platform.git
cd industrial-docs-platform

# 2. 在 products/ 或 docs-common/ 中编辑 .adoc 文档并保存

# 3. 推送到 GitHub，云端自动构建并发布三端成品
git add .
git commit -m "docs: 更新用户手册内容"
git push
```

推送后等待约 1~2 分钟，GitHub Actions 会自动生成全部产品线的三端文档并上线：
- **在线文档中心（含中文搜索）**：https://shainecheng.github.io/industrial-docs-platform/
- **PDF 印刷版下载**：`https://shainecheng.github.io/industrial-docs-platform/downloads/<产品线>-manual.pdf`
- **Word 交付版下载**：`https://shainecheng.github.io/industrial-docs-platform/downloads/<产品线>-manual.docx`

如需正式发版并生成客户交付归档包，推送版本号标签即可自动创建 GitHub Release（附带全部 PDF 和 DOCX）：

```bash
git tag v1.1.0
git push --tags
```

## 目录结构

```text
.
├── docs-common/                    # 全公司公共资产库（法律声明、符号约定、可复用模块与图标）
├── products/                       # 各产品线独立手册
│   ├── fscut9300/                  # 示例产品线 A：三维五轴（启用 feat-rtcp）
│   └── fscut8000/                  # 示例产品线 B：高功率平面（自动裁剪五轴内容）
├── build-system/
│   ├── antora-playbook.yml         # 网页门户总控配置
│   ├── assets/                     # 封面/封底底图与警示小图标等统一视觉资产
│   ├── pdf-theme/                  # PDF 中文主题与动态封面/封底模板
│   ├── docx-theme/                 # Word 基准模板与 Pandoc Lua Filter
│   ├── fonts/                      # 可选：放入自定义中文字体 TTF 覆盖云端默认字体
│   ├── vale/                       # 术语与错别字检查规则
│   └── scripts/                    # build.sh / render_cover.py / polish_docx.py
└── .github/workflows/              # 推送 main 自动构建发布网页+PDF+DOCX；推送 v* 自动发 Release
```

## 新增一条产品线

1. 复制 `products/fscut9300` 为 `products/<新产品代号>`；
2. 修改新目录下的 `antora.yml`（产品名、系统代号、版本号与特性开关 `feat-*`），按需替换 `modules/ROOT/images/cover-product.png` 封面产品图；
3. 在 `build-system/antora-playbook.yml` 的 `start_paths` 中追加 `products/<新产品代号>`；
4. 执行 `git add . && git commit -m "feat: 新增产品线文档" && git push`，等待云端自动上线即可。
