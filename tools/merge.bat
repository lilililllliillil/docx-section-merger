@echo off
REM 统一合并启动器（Windows）
REM 封装 Apache POI 合并器的 classpath / JDK / 路径坑，供 GUI 与 MCP 复用。
REM 用法同 tools/merge.sh。环境变量 MERGER_JAVA / MERGER_REPO / MERGER_CP 可覆盖默认值。
setlocal EnableExtensions

if "%MERGER_JAVA%"=="" set "MERGER_JAVA=java.exe"
if "%MERGER_REPO%"=="" set "MERGER_REPO=%USERPROFILE%\.m2\repository"
if "%MERGER_CP%"=="" (
  echo 错误：请用环境变量 MERGER_CP 指定 classpath 文件（可由主模块 mvn compile 生成）。 1>&2
  exit /b 1
)

if not exist "%MERGER_JAVA%" (
  echo 错误：找不到 java（%MERGER_JAVA%）。请用 MERGER_JAVA 指定 JDK 17 的 java.exe 路径。 1>&2
  exit /b 1
)
if not exist "%MERGER_CP%" (
  echo 错误：找不到 classpath 文件（%MERGER_CP%）。请用 MERGER_CP 指定。 1>&2
  exit /b 1
)

REM 用 PowerShell 组装 classpath：已编译类 -> poi-ooxml-full -> cp.txt（反斜杠转正斜杠）
for /f "delims=" %%c in ('
  powershell -NoProfile -Command ^
    "$pd=(Resolve-Path (Join-Path ''%~dp0'' ''..'')).Path.Replace([char]92,[char]47);" ^
    "$f=(Get-Content ''%MERGER_CP%'' -Raw).Replace([char]92,[char]47);" ^
    "$full=(Get-ChildItem ''%MERGER_REPO%\org\apache\poi\poi-ooxml-full\5.2.5\poi-ooxml-full-5.2.5.jar' | Select-Object -First 1).FullName.Replace([char]92,[char]47);" ^
    "Write-Output ($pd+'/target/classes'+';'+$full+';'+$f)"
') do set "FULL_CP=%%c"

if "%FULL_CP%"=="" (
  echo 错误：组装 classpath 失败。 1>&2
  exit /b 1
)

if "%~1"=="" (
  echo 用法: merge.bat [选项] 1>&2
  echo   --target ^<file^>        目标 .docx 1>&2
  echo   --output ^<file^>        输出 .docx 1>&2
  echo   --rules ^<rules^>        合并规则 source:sec-^>target[:mode]，逗号分隔，支持区间 3.1-3.8 1>&2
  echo   --list-sections ^<file^> 打印章节树 1>&2
  echo   --normalize ^<file^>     独立规范化（需配合 --output） 1>&2
  echo   --normalize-sources      合并前在内存规范化各源 1>&2
  echo   --dry-run                试运行 1>&2
  echo   --help                   帮助 1>&2
  exit /b 1
)

"%MERGER_JAVA%" -cp "%FULL_CP%" com.docxmerger.DocxMergerApp %*
endlocal
