# 多产品线工业手册 AsciiDoc 三端发布工程

基于 **AsciiDoc** 的单一数据源（Single Source of Truth）文档平台骨架，面向多产品线、多版本与 OEM 换皮场景，一键输出 **网页（Web）+ PDF + DOCX** 三条交付链路。

## 目录结构

```text
.
├── docs-common/                    # 全公司公共资产库（Antora 组件：common）
│   └── modules/ROOT/
│       ├── partials/
│       │   ├── legal.adoc          # 公共《法律及声明》
│       │   ├── symbols.adoc        # 公共《四级安全符号约定表》
│       │   └── modules/
│       │       └── calibration.adoc # 公共章节切片（含 tag::[] 与 ifdef::[] 条件编译）
│       └── images/
│           ├── icons/              # 说明 / 注意 / 警告 / 危险 SVG 图标
│           └── diagram-workflow.svg
├── products/                       # 各产品线独立手册（新增产品线只需复制一份）
│   ├── fscut9300/                  # 示例产品线 A：三维五轴（启用 feat-rtcp）
│   └── fscut8000/                  # 示例产品线 B：高功率平面（自动裁剪五轴内容）
├── build-system/
│   ├── antora-playbook.yml         # 网页门户总控配置
│   ├── pdf-theme/                  # PDF 主题、动态 SVG 封面/封底模板
│   ├── docx-theme/                 # Word 样式模板（reference.docx）与 Pandoc Lua Filter
│   ├── fonts/                      # 放置思源黑体 TTF 字体文件
│   ├── vale/                       # 术语与错别字自动检查规则
│   └── scripts/
│       ├── build.sh                # 一键构建脚本（web / pdf / docx / all）
│       └── render_cover.py         # 从 antora.yml 生成动态封面 SVG 与属性参数
├── package.json                    # Antora + Pagefind 依赖
├── Gemfile                         # Ruby Asciidoctor + Asciidoctor PDF 依赖
└── Dockerfile                      # 统一构建镜像（团队与 CI 零环境差异）
```

## 快速开始

### 方式 A：Windows 一键运行（无需单独安装 Node / Ruby / Pandoc / Python / 字体）

只需安装 [Docker Desktop for Windows](https://www.docker.com/products/docker-desktop/)，拉取仓库后直接执行根目录脚本（首次自动拉取预构建好的工具链镜像）：

```powershell
# PowerShell（或直接双击 build.bat）
.\build.ps1                # 一键构建全部产品线的 Web + PDF + DOCX
.\build.ps1 pdf fscut9300  # 仅构建指定产品线 PDF
.\build.ps1 docx           # 仅构建全部产品线 DOCX
.\build.ps1 preview        # 启动本地网页预览（http://localhost:8765）
```

> **如果公司电脑无法安装 Docker（纯零安装方案）**：
> - 直接在 GitHub 仓库页面点击 **Code → Codespaces → Create codespace on main**，在浏览器 VS Code 中直接写文档、预览和执行 `npm run build:all`；
> - 或者本地仅安装 VS Code + `AsciiDoc` 插件编写 `.adoc`，推送 Git 后由 GitHub Actions 自动产出网页、PDF 和 DOCX。

### 方式 B：VS Code Dev Containers（Windows / macOS 通用）

安装了 Docker Desktop 与 VS Code 的 **Dev Containers** 插件后，打开本目录并在右下角点击 **Reopen in Container**，即可在统一容器内写作与一键构建。

### 方式 C：macOS 本地原生安装工具链

```bash
# 1. 安装 Node 依赖（Antora + Pagefind 中文搜索）
npm install

# 2. 安装 PDF 与 DOCX 转换工具
brew install asciidoctor pandoc
gem install asciidoctor-pdf rouge

# 3. 放入思源黑体 TTF 到 build-system/fonts/（见该目录 README）
```

### 方式 B：Docker 一键构建（推荐用于团队与 CI/CD）

```bash
docker build -t industrial-docs-builder .
docker run --rm -v "$PWD:/workspace" industrial-docs-builder
```

## 三端构建命令

```bash
# 1. 构建多产品线网页文档中心（含 Pagefind 中文搜索）
npm run build:web
# 产物：dist/web/index.html

# 2. 构建指定产品线（或全部产品线）PDF
./build-system/scripts/build.sh pdf fscut9300
# 产物：dist/pdf/fscut9300-manual.pdf

# 3. 构建指定产品线（或全部产品线）DOCX
./build-system/scripts/build.sh docx fscut9300
# 产物：dist/docx/fscut9300-manual.docx

# 4. 一键构建全部产品线的 Web + PDF + DOCX
npm run build:all
```

## OEM 客户换皮（零修改源文件）

通过环境变量覆盖品牌名、型号与版本号即可为不同客户输出专属 PDF / DOCX：

```bash
OEM_COMPANY="华智激光" \
OEM_PRODUCT="HZCut-5X" \
OEM_SYSTEM_CODE="HZ9300" \
OEM_DOC_VERSION="V1.1.0-OEM" \
./build-system/scripts/build.sh pdf fscut9300
```

## 自定义 Word 样式模板（DOCX）

首次安装 Pandoc 后，可导出默认模板并在 Word 中调整企业标准标题/表格/页眉页脚样式，保存至 `build-system/docx-theme/reference.docx`：

```bash
pandoc -o build-system/docx-theme/reference.docx --print-default-data-file reference.docx
```

`build.sh` 会自动识别并使用该模板。

## 新增一条产品线

1. 复制 `products/fscut9300` 为 `products/<新产品代号>`；
2. 修改新目录下的 `antora.yml`（产品名、系统代号、版本号与特性开关 `feat-*`）；
3. 在 `build-system/antora-playbook.yml` 的 `start_paths` 中追加 `products/<新产品代号>`；
4. 提交 Git 后执行 `npm run build:all`。
