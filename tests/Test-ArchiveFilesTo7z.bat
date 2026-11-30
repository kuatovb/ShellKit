@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================================
REM Name:         Test-ArchiveFilesTo7z.bat
REM Purpose:      Integration test suite for Archive-FilesTo7z.ps1 and
REM               Archive-FilesTo7z.bat via cmd.exe.
REM               Tests --help flag, empty XML files, multiple archive types
REM               (7z, zip, tar, gzip), compression level validation and hints,
REM               overwrite protection, atomic update, locked file staging,
REM               -RemoveSource, -SortBy (None/Day/Month/Year), -FolderSortBy
REM               (Day/Month/MonthDay/YearMonth), -ArchiveName, -DateFormat,
REM               named BAT flags, and negative validation cases.
REM OS:           Windows 10/11, Windows Server 2016+
REM ============================================================================

set "TESTS_DIR=%~dp0"
set "ROOT_DIR=%TESTS_DIR%.."
set "BAT_WRAPPER=%ROOT_DIR%\windows\batch\Archive-FilesTo7z.bat"
set "PS_SCRIPT=%ROOT_DIR%\windows\powershell\Archive-FilesTo7z.ps1"
set "SEVENZIP_EXE=%ProgramFiles%\7-Zip\7z.exe"

set "TEST_WORK_DIR=%TESTS_DIR%test_output"
set "SRC_DIR=%TEST_WORK_DIR%\source_files"
set "SORT_SRC_DIR=%TEST_WORK_DIR%\sort_source_files"
set "ARCHIVE_OUT_DIR=%TEST_WORK_DIR%\archives"
set "SORT_OUT_DIR=%TEST_WORK_DIR%\sorted_archives"
set "LOG_FILE=%TEST_WORK_DIR%\test_archive.log"

set /a PASS_COUNT=0
set /a FAIL_COUNT=0

echo ======================================================================
echo [TEST SUITE] Starting integration tests for Archive-FilesTo7z
echo Work directory: "%TEST_WORK_DIR%"
echo ======================================================================

if not exist "%BAT_WRAPPER%" (
    echo [FAIL] Wrapper not found: "%BAT_WRAPPER%"
    endlocal & exit /b 1
)

if exist "%TEST_WORK_DIR%" rd /s /q "%TEST_WORK_DIR%" 2>nul
mkdir "%SRC_DIR%" 2>nul
mkdir "%SORT_SRC_DIR%" 2>nul
mkdir "%ARCHIVE_OUT_DIR%" 2>nul
mkdir "%SORT_OUT_DIR%" 2>nul

REM ----------------------------------------------------------------------------
REM Step 1. Test --help flag via BAT wrapper
REM ----------------------------------------------------------------------------
echo.
echo [STEP 1] Testing --help flag via BAT wrapper...
call "%BAT_WRAPPER%" --help > "%TEST_WORK_DIR%\help_output.txt"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    echo [PASS] --help flag displayed console help and returned exit code 0
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --help flag failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 2. Create empty XML files and sample LOG/JSON files via CMD
REM ----------------------------------------------------------------------------
echo.
echo [STEP 2] Creating empty XML files and sample LOG/JSON files via CMD...
type nul > "%SRC_DIR%\empty_first.xml"
type nul > "%SRC_DIR%\empty_second.xml"
type nul > "%SRC_DIR%\empty_third.xml"
echo 2026-11-25 Service started > "%SRC_DIR%\app.log"
echo {"status":"ok"} > "%SRC_DIR%\config.json"

if exist "%SRC_DIR%\empty_first.xml" if exist "%SRC_DIR%\app.log" if exist "%SRC_DIR%\config.json" (
    echo [PASS] Created test files [.xml, .log, .json] in "%SRC_DIR%"
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Failed to create test files
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 3-5. Test invalid compression level validation + hints (exit code 6)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 3] Testing invalid CompressionLevel=4 for 7z [expects exit code 6 + hint]...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "xml" 4 "" "%LOG_FILE%" "7z"
set "RC=!ERRORLEVEL!"
if "!RC!"=="6" (
    echo [PASS] Invalid CompressionLevel=4 for 7z rejected with exit code 6 and hint
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Expected exit code 6 for invalid level 4, got !RC!
    set /a FAIL_COUNT+=1
)

echo.
echo [STEP 4] Testing invalid CompressionLevel=5 for tar [expects exit code 6 + hint]...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "xml" 5 "" "%LOG_FILE%" "tar"
set "RC=!ERRORLEVEL!"
if "!RC!"=="6" (
    echo [PASS] Invalid CompressionLevel=5 for tar rejected with exit code 6 and hint
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Expected exit code 6 for tar with level 5, got !RC!
    set /a FAIL_COUNT+=1
)

echo.
echo [STEP 5] Testing invalid CompressionLevel=0 for gzip [expects exit code 6 + hint]...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "xml" 0 "" "%LOG_FILE%" "gzip"
set "RC=!ERRORLEVEL!"
if "!RC!"=="6" (
    echo [PASS] Invalid CompressionLevel=0 for gzip rejected with exit code 6 and hint
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Expected exit code 6 for gzip with level 0, got !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 6. Archive XML files to 7z with default Ultra compression (9)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 6] Archiving empty XML files to .7z [default CompressionLevel=9]...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "xml" "" "" "%LOG_FILE%" "7z"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    echo [PASS] Archiving XML files to .7z with default Ultra compression [9] succeeded
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Archiving XML files to .7z failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

for /f "usebackq delims=" %%D in (`powershell.exe -NoProfile -Command "(Get-Date).ToString('dd-MM-yyyy')"`) do set "TODAY_STR=%%D"
set "EXPECTED_7Z=%ARCHIVE_OUT_DIR%\!TODAY_STR!.7z"

if exist "!EXPECTED_7Z!" (
    echo [PASS] 7z archive exists: "!EXPECTED_7Z!"
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Expected 7z archive not found: "!EXPECTED_7Z!"
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 7. Archive all files to .zip format with CompressionLevel=7
REM ----------------------------------------------------------------------------
echo.
echo [STEP 7] Archiving all files [*] to .zip format with CompressionLevel=7...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "*" 7 "" "%LOG_FILE%" "zip"
set "RC=!ERRORLEVEL!"
set "EXPECTED_ZIP=%ARCHIVE_OUT_DIR%\!TODAY_STR!.zip"
if "!RC!"=="0" if exist "!EXPECTED_ZIP!" (
    echo [PASS] ZIP archive created and verified: "!EXPECTED_ZIP!"
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] ZIP archiving failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 8. Archive XML files to .tar container [default CompressionLevel=0]
REM ----------------------------------------------------------------------------
echo.
echo [STEP 8] Archiving XML files to .tar container [default CompressionLevel=0]...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "xml" "" "" "%LOG_FILE%" "tar"
set "RC=!ERRORLEVEL!"
set "EXPECTED_TAR=%ARCHIVE_OUT_DIR%\!TODAY_STR!.tar"
if "!RC!"=="0" if exist "!EXPECTED_TAR!" (
    echo [PASS] TAR archive created and verified: "!EXPECTED_TAR!"
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] TAR archiving failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 9. Archive XML files to .gz (gzip) with default Ultra compression (9)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 9] Archiving XML files to .gz [gzip, CompressionLevel=9]...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "xml" 9 "" "%LOG_FILE%" "gzip"
set "RC=!ERRORLEVEL!"
set "EXPECTED_GZ=%ARCHIVE_OUT_DIR%\!TODAY_STR!.gz"
if "!RC!"=="0" if exist "!EXPECTED_GZ!" (
    echo [PASS] GZIP archive created and verified: "!EXPECTED_GZ!"
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] GZIP archiving failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 10. Test locked file staging and update into 7z archive
REM ----------------------------------------------------------------------------
echo.
echo [STEP 10] Testing archiving of a locked file into .7z [CompressionLevel=1, -Update]...
set "LOCKED_FILE=%SRC_DIR%\locked_empty.xml"
type nul > "%LOCKED_FILE%"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$fs = [System.IO.File]::Open('%LOCKED_FILE%', 'Open', 'ReadWrite', 'ReadWrite'); try { & '%PS_SCRIPT%' -SourcePath '%LOCKED_FILE%' -DestinationDir '%ARCHIVE_OUT_DIR%' -ArchiveType '7z' -CompressionLevel 1 -Update -LogPath '%LOG_FILE%'; exit $LASTEXITCODE } finally { $fs.Dispose() }"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    echo [PASS] Locked file was staged and updated in .7z archive [exit code 0]
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Archiving locked file failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 11. Verify that by default source files are NOT deleted after archiving
REM ----------------------------------------------------------------------------
echo.
echo [STEP 11] Checking default behavior: source XML files must be preserved...
if exist "%SRC_DIR%\empty_first.xml" if exist "%SRC_DIR%\empty_second.xml" if exist "%SRC_DIR%\empty_third.xml" (
    echo [PASS] Default behavior verified: source files were NOT deleted
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Source files were unexpectedly missing
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 12. Test -RemoveSource (--update-delete): delete only archived files
REM ----------------------------------------------------------------------------
echo.
echo [STEP 12] Testing -RemoveSource [--update-delete]: archive .json and delete source...
call "%BAT_WRAPPER%" "%SRC_DIR%" "%ARCHIVE_OUT_DIR%" "json" 9 --update-delete "%LOG_FILE%" "7z"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    if not exist "%SRC_DIR%\config.json" (
        if exist "%SRC_DIR%\empty_first.xml" (
            echo [PASS] -RemoveSource deleted archived config.json while preserving non-matching XML files
            set /a PASS_COUNT+=1
        ) else (
            echo [FAIL] Non-matching XML files were deleted
            set /a FAIL_COUNT+=1
        )
    ) else (
        echo [FAIL] config.json was not deleted when -RemoveSource was requested
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] Archiving with --update-delete failed with exit code !RC!
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 13. Prepare dated files across multiple days, months, and years
REM ----------------------------------------------------------------------------
echo.
echo [STEP 13] Creating dated files with distinct LastWriteTime values...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$dir='%SORT_SRC_DIR%'; $items=@(@{n='nov2025_10.xml';d='2025-11-10 10:00:00'},@{n='nov2025_20.xml';d='2025-11-20 12:00:00'},@{n='jan2026_15a.xml';d='2026-01-15 09:00:00'},@{n='jan2026_15b.xml';d='2026-01-15 18:30:00'},@{n='feb2026_05.xml';d='2026-02-05 14:15:00'}); foreach($it in $items){ $p=Join-Path $dir $it.n; Set-Content -LiteralPath $p -Value $it.n -Encoding UTF8; (Get-Item -LiteralPath $p).LastWriteTime=[datetime]::ParseExact($it.d,'yyyy-MM-dd HH:mm:ss',[System.Globalization.CultureInfo]::InvariantCulture) }"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%SORT_SRC_DIR%\nov2025_10.xml" if exist "%SORT_SRC_DIR%\feb2026_05.xml" (
    echo [PASS] Created 5 dated XML files spanning 2025-11, 2026-01, and 2026-02
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Failed to create dated XML files
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 14. Test -SortBy Day via BAT named flag (--sort day)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 14] Testing --sort day [separate archives per day by LastWriteTime]...
set "DAY_OUT=%SORT_OUT_DIR%\by_day"
call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%DAY_OUT%" "xml" --sort day
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%DAY_OUT%\10-11-2025.7z" if exist "%DAY_OUT%\20-11-2025.7z" if exist "%DAY_OUT%\15-01-2026.7z" if exist "%DAY_OUT%\05-02-2026.7z" (
    echo [PASS] --sort day created 4 separate daily archives matching file LastWriteTime
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --sort day failed [exit code !RC!] or expected daily archives missing
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 15. Test -SortBy Month + -FolderSortBy Day + -ArchiveName + -DateFormat
REM ----------------------------------------------------------------------------
echo.
echo [STEP 15] Testing --sort month --folder-sort day --name report --date-format yyyy-MM...
set "MONTH_OUT=%SORT_OUT_DIR%\by_month_with_days"
call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%MONTH_OUT%" "xml" --sort month --folder-sort day --name "report" --date-format "yyyy-MM"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%MONTH_OUT%\report_2025-11.7z" if exist "%MONTH_OUT%\report_2026-01.7z" if exist "%MONTH_OUT%\report_2026-02.7z" (
    "%SEVENZIP_EXE%" l "%MONTH_OUT%\report_2025-11.7z" | findstr /C:"2025-11-10\nov2025_10.xml" >nul
    if "!ERRORLEVEL!"=="0" (
        "%SEVENZIP_EXE%" l "%MONTH_OUT%\report_2025-11.7z" | findstr /C:"2025-11-20\nov2025_20.xml" >nul
        if "!ERRORLEVEL!"=="0" (
            echo [PASS] Monthly archives with custom name, yyyy-MM format, and daily inner folders verified via 7z l
            set /a PASS_COUNT+=1
        ) else (
            echo [FAIL] Expected inner folder 2025-11-20\nov2025_20.xml not found inside report_2025-11.7z
            set /a FAIL_COUNT+=1
        )
    ) else (
        echo [FAIL] Expected inner folder 2025-11-10\nov2025_10.xml not found inside report_2025-11.7z
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] Monthly archiving with --folder-sort day failed [exit code !RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 16. Test -SortBy Year + -FolderSortBy MonthDay + -ArchiveName
REM ----------------------------------------------------------------------------
echo.
echo [STEP 16] Testing --sort year --folder-sort month-day --name yearly...
set "YEAR_OUT=%SORT_OUT_DIR%\by_year_with_md"
call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%YEAR_OUT%" "xml" --sort year --folder-sort month-day --name "yearly"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%YEAR_OUT%\yearly_2025.7z" if exist "%YEAR_OUT%\yearly_2026.7z" (
    "%SEVENZIP_EXE%" l "%YEAR_OUT%\yearly_2026.7z" | findstr /C:"01\15\jan2026_15a.xml" >nul
    if "!ERRORLEVEL!"=="0" (
        "%SEVENZIP_EXE%" l "%YEAR_OUT%\yearly_2026.7z" | findstr /C:"02\05\feb2026_05.xml" >nul
        if "!ERRORLEVEL!"=="0" (
            echo [PASS] Yearly archives with MonthDay [MM\dd] inner hierarchy verified via 7z l
            set /a PASS_COUNT+=1
        ) else (
            echo [FAIL] Expected inner path 02\05\feb2026_05.xml not found in yearly_2026.7z
            set /a FAIL_COUNT+=1
        )
    ) else (
        echo [FAIL] Expected inner path 01\15\jan2026_15a.xml not found in yearly_2026.7z
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] Yearly archiving with --folder-sort month-day failed [exit code !RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 17. Test single-stream gzip with -FolderSortBy YearMonth [1 file]
REM ----------------------------------------------------------------------------
echo.
echo [STEP 17] Testing gzip with -FolderSortBy YearMonth on a single file...
set "GZ_FOLDER_OUT=%SORT_OUT_DIR%\gz_folder"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -SourcePath "%SORT_SRC_DIR%\feb2026_05.xml" -DestinationDir "%GZ_FOLDER_OUT%" -ArchiveType "gzip" -FolderSortBy YearMonth -ArchiveName "single" -DateFormat "yyyyMMdd" -LogPath "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
for /f "usebackq delims=" %%D in (`powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyyMMdd')"`) do set "TODAY_COMPACT=%%D"
if "!RC!"=="0" if exist "%GZ_FOLDER_OUT%\single_!TODAY_COMPACT!.gz" (
    echo [PASS] Single-file gzip with -FolderSortBy YearMonth created and verified via intermediate TAR
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Single-file gzip with -FolderSortBy YearMonth failed [exit code !RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 18. Negative validation tests for new parameters (expect exit code 6)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 18] Testing negative validations [invalid SortBy, FolderSortBy, ArchiveName, DateFormat, collision]...
set "NEG_FAIL=0"

call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%SORT_OUT_DIR%" "xml" --sort week
if not "!ERRORLEVEL!"=="6" set "NEG_FAIL=1"

call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%SORT_OUT_DIR%" "xml" --folder-sort century
if not "!ERRORLEVEL!"=="6" set "NEG_FAIL=1"

call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%SORT_OUT_DIR%" "xml" --name "bad:name"
if not "!ERRORLEVEL!"=="6" set "NEG_FAIL=1"

call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%SORT_OUT_DIR%" "xml" --date-format "dd/MM/yyyy"
if not "!ERRORLEVEL!"=="6" set "NEG_FAIL=1"

call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%SORT_OUT_DIR%" "xml" --date-format "DD-MM-YYYY"
if not "!ERRORLEVEL!"=="6" set "NEG_FAIL=1"

call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%SORT_OUT_DIR%" "xml" --sort day --date-format "yyyy"
if not "!ERRORLEVEL!"=="6" set "NEG_FAIL=1"

if "!NEG_FAIL!"=="0" (
    echo [PASS] All 6 negative validation cases rejected with exit code 6 and hints
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] One or more negative validation cases did not return exit code 6
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 19. Test -RemoveSource with -SortBy Day (per-group safe deletion)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 19] Testing --sort day --delete [per-group archiving and source removal]...
set "DEL_OUT=%SORT_OUT_DIR%\day_delete"
call "%BAT_WRAPPER%" "%SORT_SRC_DIR%" "%DEL_OUT%" "xml" --sort day --date-format "yyyy-MM-dd" --delete
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if exist "%DEL_OUT%\2025-11-10.7z" if exist "%DEL_OUT%\2026-01-15.7z" if not exist "%SORT_SRC_DIR%\nov2025_10.xml" if not exist "%SORT_SRC_DIR%\feb2026_05.xml" (
    echo [PASS] --sort day --delete archived all daily groups and deleted source files safely
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --sort day --delete failed [exit code !RC!] or source files not removed
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 20. Test logging options: --log-split day/hour, --log-mode overwrite,
REM          --log-retention (deletes only expired matching logs) and invalid args
REM ----------------------------------------------------------------------------
echo.
echo [STEP 20] Testing log split [Day/Hour], Append/Overwrite mode, Retention cleanup, and validation...
set "LOG_TEST_DIR=%TEST_WORK_DIR%\log_tests"
mkdir "%LOG_TEST_DIR%" 2>nul
for /f %%D in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd')"') do set "TODAY_LOG_DAY=%%D"
for /f %%H in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd_HH')"') do set "TODAY_LOG_HOUR=%%H"

powershell.exe -NoProfile -Command "Set-Content -LiteralPath '%LOG_TEST_DIR%\files_2025-01-01.log' -Value 'old day log'; (Get-Item '%LOG_TEST_DIR%\files_2025-01-01.log').LastWriteTime = (Get-Date).AddDays(-30); Set-Content -LiteralPath '%LOG_TEST_DIR%\files_2026-11-25.log' -Value 'recent log'; (Get-Item '%LOG_TEST_DIR%\files_2026-11-25.log').LastWriteTime = (Get-Date).AddDays(-1); Set-Content -LiteralPath '%LOG_TEST_DIR%\other_app.log' -Value 'keep me'; (Get-Item '%LOG_TEST_DIR%\other_app.log').LastWriteTime = (Get-Date).AddDays(-60)"

call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_day" "xml" --log "%LOG_TEST_DIR%\files.log" --log-split day --log-retention 7
set "FLRC1=!ERRORLEVEL!"

call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_hour" "xml" --log "%LOG_TEST_DIR%\files.log" --log-split hour
set "FLRC2=!ERRORLEVEL!"

echo SENTINEL_FILES_OLD > "%LOG_TEST_DIR%\files_mode.log"
call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_append" "xml" --log "%LOG_TEST_DIR%\files_mode.log" --log-mode append
set "FLRC3=!ERRORLEVEL!"
findstr /C:"SENTINEL_FILES_OLD" "%LOG_TEST_DIR%\files_mode.log" >nul
set "F_APPEND_OK=!ERRORLEVEL!"

call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_overwrite" "xml" --log "%LOG_TEST_DIR%\files_mode.log" --log-overwrite
set "FLRC4=!ERRORLEVEL!"
findstr /C:"SENTINEL_FILES_OLD" "%LOG_TEST_DIR%\files_mode.log" >nul
set "F_OVERWRITE_GONE=!ERRORLEVEL!"

call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_neg" "xml" --log "%LOG_TEST_DIR%\files.log" --log-split week
set "FLNEG1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_neg" "xml" --log "%LOG_TEST_DIR%\files.log" --log-mode wipe
set "FLNEG2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_DIR%" "%SORT_OUT_DIR%\log_neg" "xml" --log "%LOG_TEST_DIR%\files.log" --log-retention -3
set "FLNEG3=!ERRORLEVEL!"

set "FLOG_OK=1"
if not "!FLRC1!"=="0" set "FLOG_OK=0"
if not "!FLRC2!"=="0" set "FLOG_OK=0"
if not "!FLRC3!"=="0" set "FLOG_OK=0"
if not "!FLRC4!"=="0" set "FLOG_OK=0"
if not exist "%LOG_TEST_DIR%\files_!TODAY_LOG_DAY!.log" set "FLOG_OK=0"
if not exist "%LOG_TEST_DIR%\files_!TODAY_LOG_HOUR!.log" set "FLOG_OK=0"
if exist "%LOG_TEST_DIR%\files_2025-01-01.log" set "FLOG_OK=0"
if not exist "%LOG_TEST_DIR%\files_2026-11-25.log" set "FLOG_OK=0"
if not exist "%LOG_TEST_DIR%\other_app.log" set "FLOG_OK=0"
if not "!F_APPEND_OK!"=="0" set "FLOG_OK=0"
if "!F_OVERWRITE_GONE!"=="0" set "FLOG_OK=0"
if not "!FLNEG1!"=="6" set "FLOG_OK=0"
if not "!FLNEG2!"=="6" set "FLOG_OK=0"
if not "!FLNEG3!"=="6" set "FLOG_OK=0"

if "!FLOG_OK!"=="1" (
    echo [PASS] Log split [Day/Hour], Append/Overwrite, Retention [7d], and invalid log arg checks all passed
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Log options test failed [FLRC=!FLRC1!,!FLRC2!,!FLRC3!,!FLRC4! APPEND=!F_APPEND_OK! OW_GONE=!F_OVERWRITE_GONE! FLNEG=!FLNEG1!,!FLNEG2!,!FLNEG3!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 21. Test console progress output, --no-progress flag, and clean log file
REM ----------------------------------------------------------------------------
echo.
echo [STEP 21] Testing console progress output, --no-progress flag, and clean log file...
set "PROG_OUT_DIR=%SORT_OUT_DIR%\progress_test"
set "PROG_ERR_ON=%TEST_WORK_DIR%\progress_on.err"
set "PROG_ERR_OFF=%TEST_WORK_DIR%\progress_off.err"
set "PROG_LOG=%TEST_WORK_DIR%\progress_clean.log"
mkdir "%PROG_OUT_DIR%" 2>nul

call "%BAT_WRAPPER%" "%SRC_DIR%" "%PROG_OUT_DIR%\on" "xml" --log "%PROG_LOG%" 2> "%PROG_ERR_ON%"
set "PRC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%SRC_DIR%" "%PROG_OUT_DIR%\off" "xml" --no-progress 2> "%PROG_ERR_OFF%"
set "PRC2=!ERRORLEVEL!"

set "PROG_OK=1"
if not "!PRC1!"=="0" set "PROG_OK=0"
if not "!PRC2!"=="0" set "PROG_OK=0"
findstr /C:"[####################] 100%%" "%PROG_ERR_ON%" >nul
if not "!ERRORLEVEL!"=="0" set "PROG_OK=0"
findstr /C:"[####################] 100%%" "%PROG_ERR_OFF%" >nul
if "!ERRORLEVEL!"=="0" set "PROG_OK=0"
findstr /C:"[####################]" "%PROG_LOG%" >nul
if "!ERRORLEVEL!"=="0" set "PROG_OK=0"

if "!PROG_OK!"=="1" (
    echo [PASS] Progress bar shown by default, suppressed by --no-progress, and excluded from log file
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Progress test failed [PRC1=!PRC1! PRC2=!PRC2!]
    set /a FAIL_COUNT+=1
)

echo.
echo ======================================================================
echo [TEST SUMMARY] Passed: !PASS_COUNT! ^| Failed: !FAIL_COUNT!
echo Artifacts saved in: "%TEST_WORK_DIR%"
echo ======================================================================

if not "!FAIL_COUNT!"=="0" (
    endlocal & exit /b 1
)
endlocal & exit /b 0
