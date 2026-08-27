@echo off
setlocal
REM Docx section merger GUI launcher (double-click to run)
REM 环境变量 MERGER_JAVA / MERGER_CLASSES / MERGER_CP 可覆盖默认值。
if "%MERGER_JAVA%"=="" set "MERGER_JAVA=java.exe"
if "%MERGER_CLASSES%"=="" set "MERGER_CLASSES=%~dp0..\target\classes"
if "%MERGER_CP%"=="" (
  echo ERROR: please set MERGER_CP (classpath file from mvn compile).
  pause
  exit /b 1
)
set JAVA=%MERGER_JAVA%
set CLASSES=%MERGER_CLASSES%
set CP_FILE=%MERGER_CP%

if not exist "%CLASSES%" (
  echo ERROR: compiled classes not found: %CLASSES%
  echo Please compile the project first (bash tools/mvn.sh compile or javac).
  pause
  exit /b 1
)
if not exist "%CP_FILE%" (
  echo ERROR: classpath file not found: %CP_FILE%
  pause
  exit /b 1
)

set /p DEPS=<%CP_FILE%
set FULLCP=%CLASSES%;%DEPS%

"%JAVA%" -Xmx8g -cp "%FULLCP%" com.docxmerger.gui.MergeGuiApp
if errorlevel 1 pause
endlocal
