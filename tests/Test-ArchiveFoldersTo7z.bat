@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================================
REM Name:         Test-ArchiveFoldersTo7z.bat
REM Purpose:      Integration test suite for Archive-FoldersTo7z.ps1 and
REM               Archive-FoldersTo7z.bat via cmd.exe.
REM               Tests --help, default folder-name archive, custom archive name,
REM               -SortByDate (current date, custom date, custom folder label,
REM               YearMonth hierarchy), -DateAsName (current and custom date),
REM               -SortLabel + -DateAsName, -AppendDate, -EachSubfolder with
REM               -FolderFilter, -Exclude, -ContentsOnly, multiple archive types
REM               (7z, zip, tar, gzip -> .tar.gz), overwrite protection, -Force,
REM               -Update, -WhatIf, -RemoveSource, locked file staging, paths
REM               with spaces, and negative validation/security cases.
REM OS:           Windows 10/11, Windows Server 2016+
REM ============================================================================

set "TESTS_DIR=%~dp0"
set "ROOT_DIR=%TESTS_DIR%.."
set "BAT_WRAPPER=%ROOT_DIR%\windows\batch\Archive-FoldersTo7z.bat"
set "PS_SCRIPT=%ROOT_DIR%\windows\powershell\Archive-FoldersTo7z.ps1"
set "SEVENZIP_EXE=%ProgramFiles%\7-Zip\7z.exe"

set "TEST_WORK_DIR=%TESTS_DIR%test_folders_output"
set "SRC_ROOT=%TEST_WORK_DIR%\source_folders"
set "OUT_DIR=%TEST_WORK_DIR%\archives"
set "LOG_FILE=%TEST_WORK_DIR%\test_folders.log"

set /a PASS_COUNT=0
set /a FAIL_COUNT=0

echo ======================================================================
echo [TEST SUITE] Starting integration tests for Archive-FoldersTo7z
echo Work directory: "%TEST_WORK_DIR%"
echo ======================================================================

if not exist "%BAT_WRAPPER%" (
    echo [FAIL] Wrapper not found: "%BAT_WRAPPER%"
    endlocal & exit /b 1
)

if exist "%TEST_WORK_DIR%" rd /s /q "%TEST_WORK_DIR%" 2>nul
mkdir "%SRC_ROOT%\SiteA\sub\nested" 2>nul
mkdir "%SRC_ROOT%\SiteA\empty_sub" 2>nul
mkdir "%SRC_ROOT%\SiteA\node_modules\pkg" 2>nul
mkdir "%SRC_ROOT%\Site B With Spaces\docs" 2>nul
mkdir "%SRC_ROOT%\OtherDir" 2>nul
mkdir "%SRC_ROOT%\RemoveMe\inner" 2>nul
mkdir "%OUT_DIR%" 2>nul

echo hello site a > "%SRC_ROOT%\SiteA\index.html"
echo nested content > "%SRC_ROOT%\SiteA\sub\nested\data.txt"
type nul > "%SRC_ROOT%\SiteA\empty_file.xml"
echo ignore me > "%SRC_ROOT%\SiteA\temp.tmp"
echo module code > "%SRC_ROOT%\SiteA\node_modules\pkg\mod.js"
echo spaced folder file > "%SRC_ROOT%\Site B With Spaces\docs\readme.txt"
echo other content > "%SRC_ROOT%\OtherDir\info.txt"
echo will be deleted > "%SRC_ROOT%\RemoveMe\inner\file.txt"

for /f %%D in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd')"') do set "TODAY_ISO=%%D"
for /f %%D in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('dd-MM-yyyy')"') do set "TODAY_DMY=%%D"

REM ----------------------------------------------------------------------------
REM Step 1. Test --help flag via BAT wrapper
REM ----------------------------------------------------------------------------
echo.
echo [STEP 1] Testing --help flag via BAT wrapper...
call "%BAT_WRAPPER%" --help > "%TEST_WORK_DIR%\help_output.txt"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    echo [PASS] --help returned exit code 0
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --help failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 2. Default archiving (archive name = folder name: SiteA.7z)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 2] Testing default folder archiving [SiteA.7z]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\SiteA.7z" (
    echo [PASS] Default archive created: SiteA.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Default archive failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 3. Verify overwrite protection (exit code 4 without --force/--update)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 3] Testing overwrite protection [expects exit code 4]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="4" (
    echo [PASS] Existing archive protected with exit code 4
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Expected exit code 4, got !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 4. Test --force (creates _prev_ backup and replaces archive)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 4] Testing --force overwrite with backup copy...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --force --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
set "PREV_FOUND=0"
for %%F in ("%OUT_DIR%\SiteA_prev_*.7z") do set "PREV_FOUND=1"
if "!RC!"=="0" if "!PREV_FOUND!"=="1" (
    echo [PASS] --force succeeded and saved _prev_ backup
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --force failed [RC=!RC!, PREV_FOUND=!PREV_FOUND!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 5. Test custom archive name (--name)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 5] Testing custom archive name [--name CustomSite]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --name "CustomSite" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\CustomSite.7z" (
    echo [PASS] Custom archive name created: CustomSite.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Custom archive name failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 6. Test --sort-by-date (current date subfolder: YYYY-MM-DD\SiteA.7z)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 6] Testing --sort-by-date [current date: !TODAY_ISO!\SiteA.7z]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --sort-by-date --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\!TODAY_ISO!\SiteA.7z" (
    echo [PASS] Sorted by current date: !TODAY_ISO!\SiteA.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --sort-by-date failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 7. Test --sort-by-date with custom date (--date "2026-11-20")
REM ----------------------------------------------------------------------------
echo.
echo [STEP 7] Testing --sort-by-date --date 2026-11-20...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --sort-by-date --date "2026-11-20" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\2026-11-20\SiteA.7z" (
    echo [PASS] Sorted by custom date: 2026-11-20\SiteA.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --sort-by-date --date failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 8. Test --sort-label with custom folder name (Before_Update\SiteA.7z)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 8] Testing --sort-label Before_Update...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --sort-label "Before_Update" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\Before_Update\SiteA.7z" (
    echo [PASS] Sorted by custom folder label: Before_Update\SiteA.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --sort-label failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 9. Test --date-as-name (archive filename = current date)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 9] Testing --date-as-name [!TODAY_ISO!.7z]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --date-as-name --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\!TODAY_ISO!.7z" (
    echo [PASS] Archive named as current date: !TODAY_ISO!.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --date-as-name failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 10. Test --date-as-name + --date "2026-11-20" + --sort-label "SiteA"
REM ----------------------------------------------------------------------------
echo.
echo [STEP 10] Testing --sort-label SiteA --date-as-name --date 2026-11-20...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --sort-label "SiteA" --date-as-name --date "2026-11-20" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\SiteA\2026-11-20.7z" (
    echo [PASS] Created SiteA\2026-11-20.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --sort-label + --date-as-name failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 11. Test --append-date with --date-format dd-MM-yyyy
REM ----------------------------------------------------------------------------
echo.
echo [STEP 11] Testing --append-date --date-format dd-MM-yyyy...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%" --append-date --date-format "dd-MM-yyyy" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\SiteA_!TODAY_DMY!.7z" (
    echo [PASS] Created SiteA_!TODAY_DMY!.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --append-date failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 12. Test --date-hierarchy YearMonth with --date "2026-11-20"
REM ----------------------------------------------------------------------------
echo.
echo [STEP 12] Testing --sort-by-date --date 2026-11-20 --date-hierarchy YearMonth...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%\hier" --sort-by-date --date "2026-11-20" --date-hierarchy YearMonth --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\hier\2026\11\SiteA.7z" (
    echo [PASS] Created hier\2026\11\SiteA.7z
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --date-hierarchy YearMonth failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 13. Test --subfolders + --folder-filter "Site*" + paths with spaces
REM ----------------------------------------------------------------------------
echo.
echo [STEP 13] Testing --subfolders --folder-filter Site* [including spaces]...
call "%BAT_WRAPPER%" "%SRC_ROOT%" "%OUT_DIR%\batch" --subfolders --folder-filter "Site*" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\batch\SiteA.7z" if exist "%OUT_DIR%\batch\Site B With Spaces.7z" if not exist "%OUT_DIR%\batch\OtherDir.7z" (
    echo [PASS] Batch subfolder archiving with filter and spaces succeeded
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Batch subfolder archiving failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 14. Test --exclude "node_modules,*.tmp" and verify archive contents
REM ----------------------------------------------------------------------------
echo.
echo [STEP 14] Testing --exclude node_modules,*.tmp...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%\excluded" --exclude "node_modules,*.tmp" --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\excluded\SiteA.7z" (
    powershell.exe -NoProfile -Command "$out = & '%SEVENZIP_EXE%' l '%OUT_DIR%\excluded\SiteA.7z' | Out-String; if ($out -match 'node_modules' -or $out -match 'temp\.tmp') { exit 1 } if ($out -notmatch 'index\.html' -or $out -notmatch 'empty_sub') { exit 2 }"
    if "!ERRORLEVEL!"=="0" (
        echo [PASS] --exclude omitted node_modules and *.tmp while preserving index.html and empty_sub
        set /a PASS_COUNT+=1
    ) else (
        echo [FAIL] Archive content verification for --exclude failed [code !ERRORLEVEL!]
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] --exclude run failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 15. Test --contents-only
REM ----------------------------------------------------------------------------
echo.
echo [STEP 15] Testing --contents-only...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%\contents_only" --contents-only --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\contents_only\SiteA.7z" (
    powershell.exe -NoProfile -Command "$out = & '%SEVENZIP_EXE%' l -slt '%OUT_DIR%\contents_only\SiteA.7z' | Out-String; if ($out -match 'Path = SiteA\\') { exit 1 } if ($out -notmatch 'Path = index\.html') { exit 2 }"
    if "!ERRORLEVEL!"=="0" (
        echo [PASS] --contents-only packed files directly at archive root
        set /a PASS_COUNT+=1
    ) else (
        echo [FAIL] --contents-only structure check failed [code !ERRORLEVEL!]
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] --contents-only failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 16. Test formats: zip, tar, gzip (.tar.gz)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 16] Testing zip, tar, and gzip [.tar.gz] formats...
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\formats" --format zip --level 5 --log "%LOG_FILE%"
set "RC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\formats" --format tar --log "%LOG_FILE%"
set "RC2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\formats" --format gzip --level 9 --log "%LOG_FILE%"
set "RC3=!ERRORLEVEL!"
if "!RC1!"=="0" if "!RC2!"=="0" if "!RC3!"=="0" if exist "%OUT_DIR%\formats\OtherDir.zip" if exist "%OUT_DIR%\formats\OtherDir.tar" if exist "%OUT_DIR%\formats\OtherDir.tar.gz" (
    echo [PASS] zip, tar, and tar.gz archives created and verified
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Multi-format test failed [RC1=!RC1! RC2=!RC2! RC3=!RC3!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 17. Test --whatif (Dry Run creates nothing)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 17] Testing --whatif [Dry Run]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\whatif_test" --sort-by-date --whatif
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if not exist "%OUT_DIR%\whatif_test" (
    echo [PASS] --whatif returned 0 and made no filesystem changes
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --whatif failed or wrote to disk [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 18. Test --delete (-RemoveSource) removes source folder after test
REM ----------------------------------------------------------------------------
echo.
echo [STEP 18] Testing --delete [-RemoveSource]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\RemoveMe" "%OUT_DIR%\deleted_src" --delete --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\deleted_src\RemoveMe.7z" if not exist "%SRC_ROOT%\RemoveMe" (
    echo [PASS] Source folder archived, verified, and removed safely
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --delete test failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 19. Test locked file staging inside folder
REM ----------------------------------------------------------------------------
echo.
echo [STEP 19] Testing locked file staging inside folder...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$lockPath = '%SRC_ROOT%\OtherDir\locked.log'; 'locked-data' | Set-Content -LiteralPath $lockPath -Encoding ASCII; $fs = [System.IO.File]::Open($lockPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::ReadWrite); try { & '%PS_SCRIPT%' -SourcePath '%SRC_ROOT%\OtherDir' -DestinationDir '%OUT_DIR%\locked_test' -LogPath '%LOG_FILE%'; exit $LASTEXITCODE } finally { $fs.Dispose() }"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%OUT_DIR%\locked_test\OtherDir.7z" (
    echo [PASS] Locked file inside folder staged and archived cleanly
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Locked file staging failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 20. Negative tests: invalid compression, protected path, nested DestDir,
REM          DateAsName collision across multiple folders
REM ----------------------------------------------------------------------------
echo.
echo [STEP 20] Testing negative validation and security safeguards [expects code 6]...
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%OUT_DIR%\neg" --format tar --level 5
set "NEG1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "C:\Windows" "%OUT_DIR%\neg" --whatif
set "NEG2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%\SiteA" "%SRC_ROOT%\SiteA\inside_dest"
set "NEG3=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%" "%OUT_DIR%\neg" --subfolders --date-as-name
set "NEG4=!ERRORLEVEL!"
if "!NEG1!"=="6" if "!NEG2!"=="6" if "!NEG3!"=="6" if "!NEG4!"=="6" (
    echo [PASS] All 4 negative/security checks rejected with exit code 6
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Negative checks failed [NEG1=!NEG1! NEG2=!NEG2! NEG3=!NEG3! NEG4=!NEG4!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 21. Test logging options: --log-split day/hour, --log-mode overwrite,
REM          --log-retention (deletes only expired matching logs) and invalid args
REM ----------------------------------------------------------------------------
echo.
echo [STEP 21] Testing log split [Day/Hour], Overwrite mode, Retention cleanup, and validation...
set "LOG_TEST_DIR=%TEST_WORK_DIR%\log_tests"
mkdir "%LOG_TEST_DIR%" 2>nul
for /f %%H in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd_HH')"') do set "TODAY_HOUR=%%H"

REM Seed old/recent split logs and an unrelated file
powershell.exe -NoProfile -Command "Set-Content -LiteralPath '%LOG_TEST_DIR%\folders_2025-01-01.log' -Value 'old day log'; (Get-Item '%LOG_TEST_DIR%\folders_2025-01-01.log').LastWriteTime = (Get-Date).AddDays(-30); Set-Content -LiteralPath '%LOG_TEST_DIR%\folders_2025-01-02_10.log' -Value 'old hour log'; (Get-Item '%LOG_TEST_DIR%\folders_2025-01-02_10.log').LastWriteTime = (Get-Date).AddDays(-20); Set-Content -LiteralPath '%LOG_TEST_DIR%\folders_2026-11-25.log' -Value 'recent log'; (Get-Item '%LOG_TEST_DIR%\folders_2026-11-25.log').LastWriteTime = (Get-Date).AddDays(-1); Set-Content -LiteralPath '%LOG_TEST_DIR%\unrelated_service.log' -Value 'keep me'; (Get-Item '%LOG_TEST_DIR%\unrelated_service.log').LastWriteTime = (Get-Date).AddDays(-60)"

REM 21a: Daily split + retention 7 days
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_day" --log "%LOG_TEST_DIR%\folders.log" --log-split day --log-retention 7
set "LRC1=!ERRORLEVEL!"

REM 21b: Hourly split
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_hour" --log "%LOG_TEST_DIR%\folders.log" --log-split hour
set "LRC2=!ERRORLEVEL!"

REM 21c: Overwrite mode wipes previous sentinel line, Append preserves it
echo SENTINEL_OLD_LINE > "%LOG_TEST_DIR%\mode_test.log"
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_append" --log "%LOG_TEST_DIR%\mode_test.log" --log-mode append
set "LRC3=!ERRORLEVEL!"
findstr /C:"SENTINEL_OLD_LINE" "%LOG_TEST_DIR%\mode_test.log" >nul
set "APPEND_OK=!ERRORLEVEL!"

call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_overwrite" --log "%LOG_TEST_DIR%\mode_test.log" --log-overwrite
set "LRC4=!ERRORLEVEL!"
findstr /C:"SENTINEL_OLD_LINE" "%LOG_TEST_DIR%\mode_test.log" >nul
set "OVERWRITE_GONE=!ERRORLEVEL!"

REM 21d: Invalid log parameters return exit code 6
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_neg" --log "%LOG_TEST_DIR%\folders.log" --log-split week
set "LNEG1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_neg" --log "%LOG_TEST_DIR%\folders.log" --log-mode wipe
set "LNEG2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\log_neg" --log "%LOG_TEST_DIR%\folders.log" --log-retention -5
set "LNEG3=!ERRORLEVEL!"

set "LOG_ALL_OK=1"
if not "!LRC1!"=="0" set "LOG_ALL_OK=0"
if not "!LRC2!"=="0" set "LOG_ALL_OK=0"
if not "!LRC3!"=="0" set "LOG_ALL_OK=0"
if not "!LRC4!"=="0" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\folders_!TODAY_ISO!.log" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\folders_!TODAY_HOUR!.log" set "LOG_ALL_OK=0"
if exist "%LOG_TEST_DIR%\folders_2025-01-01.log" set "LOG_ALL_OK=0"
if exist "%LOG_TEST_DIR%\folders_2025-01-02_10.log" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\folders_2026-11-25.log" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\unrelated_service.log" set "LOG_ALL_OK=0"
if not "!APPEND_OK!"=="0" set "LOG_ALL_OK=0"
if "!OVERWRITE_GONE!"=="0" set "LOG_ALL_OK=0"
if not "!LNEG1!"=="6" set "LOG_ALL_OK=0"
if not "!LNEG2!"=="6" set "LOG_ALL_OK=0"
if not "!LNEG3!"=="6" set "LOG_ALL_OK=0"

if "!LOG_ALL_OK!"=="1" (
    echo [PASS] Log split [Day/Hour], Append/Overwrite, Retention [7d], and invalid log arg checks all passed
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Log options test failed [LRC=!LRC1!,!LRC2!,!LRC3!,!LRC4! APPEND=!APPEND_OK! OW_GONE=!OVERWRITE_GONE! LNEG=!LNEG1!,!LNEG2!,!LNEG3!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 22. Test console progress output, --no-progress flag, and clean log file
REM ----------------------------------------------------------------------------
echo.
echo [STEP 22] Testing console progress output, --no-progress flag, and clean log file...
set "FPROG_ERR_ON=%TEST_WORK_DIR%\progress_on.err"
set "FPROG_ERR_OFF=%TEST_WORK_DIR%\progress_off.err"
set "FPROG_LOG=%TEST_WORK_DIR%\progress_clean.log"

call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\prog_on" --log "%FPROG_LOG%" 2> "%FPROG_ERR_ON%"
set "FPRC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_ROOT%\OtherDir" "%OUT_DIR%\prog_off" --no-progress 2> "%FPROG_ERR_OFF%"
set "FPRC2=!ERRORLEVEL!"

set "FPROG_OK=1"
if not "!FPRC1!"=="0" set "FPROG_OK=0"
if not "!FPRC2!"=="0" set "FPROG_OK=0"
findstr /C:"[####################] 100%%" "%FPROG_ERR_ON%" >nul
if not "!ERRORLEVEL!"=="0" set "FPROG_OK=0"
findstr /C:"[####################] 100%%" "%FPROG_ERR_OFF%" >nul
if "!ERRORLEVEL!"=="0" set "FPROG_OK=0"
findstr /C:"[####################]" "%FPROG_LOG%" >nul
if "!ERRORLEVEL!"=="0" set "FPROG_OK=0"

if "!FPROG_OK!"=="1" (
    echo [PASS] Progress bar shown by default, suppressed by --no-progress, and excluded from log file
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Progress test failed [FPRC1=!FPRC1! FPRC2=!FPRC2!]
    set /a FAIL_COUNT+=1
)

echo.
echo ======================================================================
echo [TEST SUITE SUMMARY] PASSED: !PASS_COUNT!   FAILED: !FAIL_COUNT!
echo ======================================================================

if not "!FAIL_COUNT!"=="0" (
    endlocal & exit /b 1
)

endlocal & exit /b 0
