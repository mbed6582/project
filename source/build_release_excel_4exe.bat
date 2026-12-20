@echo off
setlocal

REM ============================================================
REM Excel release build / 4 exe package
REM
REM Required output:
REM   MergeToolGUI.exe
REM   merge_main_excel_release.exe
REM   ConflictViewer.exe
REM   ExcelDiffViewer.exe
REM ============================================================

cd /d "%~dp0"

python build_release_excel_4exe.py --profile release_profile_current_excel_4exe.json

echo.
echo [DONE] Excel 4-exe build finished.
pause
exit /b %ERRORLEVEL%
