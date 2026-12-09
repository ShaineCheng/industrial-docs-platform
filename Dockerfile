# 多产品线 AsciiDoc 三端统一构建镜像（支持 linux/amd64 Windows/Linux 与 linux/arm64 Mac）
# 内置：Node 22 + Antora + Pagefind + Ruby + Asciidoctor PDF + Pandoc + librsvg + Python3 + 中文字体
FROM node:22-bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8 \
    PATH="/opt/docs-tools/node_modules/.bin:${PATH}"

RUN apt-get update && apt-get install -y --no-install-recommends \
      git \
      ruby-full \
      build-essential \
      pandoc \
      librsvg2-bin \
      python3 \
      fonts-wqy-zenhei \
      ca-certificates \
      curl \
    && rm -rf /var/lib/apt/lists/*

RUN gem install --no-document asciidoctor asciidoctor-pdf rouge

# 将 Antora 与 Pagefind 安装在 /opt/docs-tools，防止 Windows 挂载 /workspace 时覆盖 node_modules
WORKDIR /opt/docs-tools
COPY package.json package-lock.json* ./
RUN npm ci

# 允许在 Windows / macOS 挂载卷中执行 Git 与 Antora 操作
RUN git config --global --add safe.directory '*'

WORKDIR /workspace

CMD ["bash", "build-system/scripts/build.sh", "all"]
