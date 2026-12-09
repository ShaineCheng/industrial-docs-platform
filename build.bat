@echo off
chcp 65001 >nul
setlocal

REM Windows 一键三端构建脚本（无需单独安装 Node / Ruby / Pandoc / Python / 字体）
REM 用法：
REM   双击运行              -> 构建全部产品线的 Web + PDF + DOCX
REM   build.bat web         -> 仅构建网页文档中心
REM   build.bat pdf         -> 构建全部产品线 PDF
REM   build.bat docx        -> 构建全部产品线 DOCX
REM   build.bat pdf fscut9300 -> 仅构建指定产品线 PDF
REM   build.bat preview     -> 启动本地网页预览（http://localhost:8765）

set "REPO_DIR=%~dp0"
if "%REPO_DIR:~-1%"=="\" set "REPO_DIR=%REPO_DIR:~0,-1%"
set "IMAGE=ghcr.io/shainecheng/industrial-docs-platform-builder:latest"
set "LOCAL_IMAGE=industrial-docs-builder:local"
set "TARGET=%~1"
set "PRODUCT=%~2"
if "%TARGET%"=="" set "TARGET=all"

where docker >nul 2>&1
if errorlevel 1 (
  echo [错误] 未检测到 Docker。请先安装 Docker Desktop for Windows 并启动。
  echo        如受限无法安装 Docker，可直接在 GitHub 仓库点击 Code -^> Codespaces 在浏览器中零安装使用。
  pause
  exit /b 1
)

docker info >nul 2>&1
if errorlevel 1 (
  echo [错误] Docker Desktop 尚未启动，请先打开 Docker Desktop 后重试。
  pause
  exit /b 1
)

set "RUN_IMAGE=%IMAGE%"
docker image inspect "%IMAGE%" >nul 2>&1
if errorlevel 1 (
  echo ==^> 首次运行，正在拉取预构建文档工具链镜像：%IMAGE% ...
  docker pull "%IMAGE%" >nul 2>&1
  if errorlevel 1 (
    echo ==^> 预构建镜像暂不可用，改为本地构建镜像（仅首次需要，约 2~3 分钟）...
    docker build -t "%LOCAL_IMAGE%" "%REPO_DIR%"
    if errorlevel 1 (
      echo [错误] 本地构建镜像失败。
      pause
      exit /b 1
    )
    set "RUN_IMAGE=%LOCAL_IMAGE%"
  )
)

if /i "%TARGET%"=="preview" (
  echo ==^> 正在启动网页预览服务：http://localhost:8765 （按 Ctrl+C 停止）
  docker run --rm -it -p 8765:8765 -v "%REPO_DIR%:/workspace" "%RUN_IMAGE%" python3 -m http.server 8765 --directory dist/web
  exit /b %errorlevel%
)

echo ==^> 正在容器内执行三端构建（%TARGET% %PRODUCT%）...
docker run --rm -v "%REPO_DIR%:/workspace" "%RUN_IMAGE%" bash build-system/scripts/build.sh %TARGET% %PRODUCT%
if errorlevel 1 (
  echo [错误] 构建失败，请查看上方日志。
  pause
  exit /b 1
)

echo.
echo [完成] 构建产物已输出至：%CD%\dist\
echo        网页：dist\web\index.html
echo        PDF ：dist\pdf\
echo        Word：dist\docx\
if "%~1"=="" pause
endlocal
