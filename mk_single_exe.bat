@echo off
setlocal EnableExtensions
pushd "%~dp0"

set "NO_PAUSE=0"
set "EXTRA_ARGS="

:parse_args
if "%~1"=="" goto args_done
if /I "%~1"=="--no-pause" (
    set "NO_PAUSE=1"
) else (
    set "EXTRA_ARGS=%EXTRA_ARGS% %1"
)
shift
goto parse_args

:args_done
echo ========================================================================
echo  Building DocxLinter (DocxLinter.App) Single-File Executable
echo ========================================================================

if exist "publish" (
    echo Cleaning existing publish folder...
    rmdir /s /q "publish"
)

dotnet publish "src\DocxLinter.App\DocxLinter.App.csproj" ^
  -c Release ^
  -r win-x64 ^
  --self-contained true ^
  --configfile "NuGet.config" ^
  -p:PublishSingleFile=true ^
  -p:IncludeNativeLibrariesForSelfExtract=true ^
  -p:EnableCompressionInSingleFile=true ^
  -p:DebugType=none ^
  -p:DebugSymbols=false ^
  -m:1 ^
  --disable-build-servers ^
  -o "publish" %EXTRA_ARGS%

set "EXIT_CODE=%ERRORLEVEL%"
if not "%EXIT_CODE%"=="0" (
    echo.
    echo [ERROR] Single-file publish failed ^(exit code: %EXIT_CODE%^).
    goto finish
)

if not exist "publish\DocxLinter.App.exe" (
    echo [ERROR] publish\DocxLinter.App.exe was not created.
    set "EXIT_CODE=1"
    goto finish
)

if not exist "publish\docs\USER_MANUAL.md" (
    echo [ERROR] publish\docs\USER_MANUAL.md was not created.
    set "EXIT_CODE=1"
    goto finish
)

echo.
echo [SUCCESS] Single-file executable created:
echo   - Executable : publish\DocxLinter.App.exe
echo   - User Manual: publish\docs\USER_MANUAL.md
echo   - Presets    : publish\presets\

:finish
popd
if "%NO_PAUSE%"=="0" (
    echo %cmdcmdline% | find /I "/c" >nul && pause
)
exit /b %EXIT_CODE%
