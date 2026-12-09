# 三端文档构建统一镜像（Antora Web + Asciidoctor PDF + Pandoc DOCX + 中文思源字体 + Pagefind）
FROM node:22-bookworm-slim

ENV DEBIAN_FRONTEND=noninteractive \
    LANG=C.UTF-8 \
    LC_ALL=C.UTF-8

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

WORKDIR /workspace

COPY package.json ./
RUN npm install

CMD ["bash", "build-system/scripts/build.sh", "all"]
