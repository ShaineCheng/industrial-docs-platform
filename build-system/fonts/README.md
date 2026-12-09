# 中文字体放置目录

请将以下静态 TTF 中文字体文件放入本目录，供 `asciidoctor-pdf` 渲染中文 PDF 使用（推荐开源可商用的 **思源黑体 Noto Sans SC**）：

- `NotoSansSC-Regular.ttf`
- `NotoSansSC-Bold.ttf`

下载地址：https://fonts.google.com/noto/specimen/Noto+Sans+SC （下载解压后取 `static/` 目录下的 Regular 与 Bold TTF 文件）。

> 如使用其他中文字体，同步修改 `build-system/pdf-theme/industrial-theme.yml` 中的 `font.catalog.CJK` 文件名即可。
