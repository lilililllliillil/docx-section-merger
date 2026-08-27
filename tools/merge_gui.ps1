# Docx section merger GUI launcher (PowerShell, UTF-8 safe)
# 参数（或环境变量）：-Java <JDK java>、-Classes <target/classes>、-CpFile <classpath 文件>
param(
    [string]$Java = $env:MERGER_JAVA,
    [string]$Classes = $env:MERGER_CLASSES,
    [string]$CpFile = $env:MERGER_CP
)

if (-not $Java) { $Java = "java" }
if (-not $Classes) { $Classes = Join-Path (Split-Path $PSScriptRoot -Parent) "target\classes" }
if (-not $CpFile) {
    Write-Host "ERROR: 请设置 MERGER_CP（主模块依赖 classpath 文件，可由 mvn compile 生成）" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

if (-not (Test-Path $Classes)) {
    Write-Host "ERROR: compiled classes not found: $Classes" -ForegroundColor Red
    Write-Host "Please compile the project first (bash tools/mvn.sh compile or javac)."
    Read-Host "Press Enter to exit"
    exit 1
}
if (-not (Test-Path $CpFile)) {
    Write-Host "ERROR: classpath file not found: $CpFile" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

$DEPS = Get-Content $CpFile -Raw
$FULLCP = "$Classes;$DEPS"

& $Java -Xmx8g -cp $FULLCP com.docxmerger.gui.MergeGuiApp
if ($LASTEXITCODE -ne 0) {
    Read-Host "Press Enter to exit"
}
