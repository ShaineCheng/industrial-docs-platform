<#
.SYNOPSIS
  Windows PowerShell 一键三端文档构建脚本（基于 Docker，无需本地安装任何语言或字体依赖）

.EXAMPLE
  .\build.ps1
  .\build.ps1 web
  .\build.ps1 pdf fscut9300
  .\build.ps1 docx
  .\build.ps1 preview
#>

param(
  [ValidateSet("all", "web", "pdf", "docx", "preview")]
  [string]$Target = "all",
  [string]$Product = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$RemoteImage = "ghcr.io/shainecheng/industrial-docs-platform-builder:latest"
$LocalImage = "industrial-docs-builder:local"

if (-not (Get-Command docker -ErrorAction SilentlyContinue)) {
  Write-Error "未检测到 Docker。请先安装并启动 Docker Desktop for Windows（或直接在 GitHub 仓库使用 Codespaces）。"
}

docker info *> $null
if ($LASTEXITCODE -ne 0) {
  Write-Error "Docker Desktop 尚未启动，请先打开 Docker Desktop 后重试。"
}

$RunImage = $RemoteImage
docker image inspect $RemoteImage *> $null
if ($LASTEXITCODE -ne 0) {
  Write-Host "==> 首次运行，正在拉取预构建工具链镜像：$RemoteImage ..." -ForegroundColor Cyan
  docker pull $RemoteImage
  if ($LASTEXITCODE -ne 0) {
    Write-Host "==> 拉取失败，改为本地构建镜像（仅首次需要）..." -ForegroundColor Yellow
    docker build -t $LocalImage $RepoRoot
    if ($LASTEXITCODE -ne 0) { exit 1 }
    $RunImage = $LocalImage
  }
}

if ($Target -eq "preview") {
  Write-Host "==> 启动本地网页预览：http://localhost:8765 （按 Ctrl+C 停止）" -ForegroundColor Green
  docker run --rm -it -p 8765:8765 -v "${RepoRoot}:/workspace" $RunImage python3 -m http.server 8765 --directory dist/web
  exit $LASTEXITCODE
}

$CmdArgs = @("bash", "build-system/scripts/build.sh", $Target)
if ($Product) { $CmdArgs += $Product }

Write-Host "==> 正在容器内构建（$Target $Product）..." -ForegroundColor Cyan
docker run --rm -v "${RepoRoot}:/workspace" $RunImage @CmdArgs
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "`n✔ 构建完成！输出目录：$RepoRoot\dist\" -ForegroundColor Green
