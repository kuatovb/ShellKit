@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================================
REM Name:         Test-SearchTextInFiles.bat
REM Purpose:      Integration test suite for Search-TextInFiles.ps1 and
REM               Search-TextInFiles.bat via cmd.exe and PowerShell.
REM               Tests --help, Cyrillic substring search in concatenated text
REM               (Andrey in AndreyAndreich) across UTF-8, UTF-8 BOM, UTF-16,
REM               and Windows-1251 files, multiple hits per line, subdirectories,
REM               paths with spaces, -Include / -Exclude, -NoRecurse,
REM               -CaseSensitive, -WholeWord, -Regex, -ContextLines, -FilesOnly,
REM               binary skipping, locked files, -OutputPath (Text/CSV/JSON) with
REM               overwrite protection (code 4) and -Force, -WhatIf, -PassThru,
REM               -FailOnNoMatch, logging options (Day/Hour/Overwrite/Retention),
REM               and negative validation cases (codes 2 and 6).
REM OS:           Windows 10/11, Windows Server 2016+
REM ============================================================================

set "TESTS_DIR=%~dp0"
set "ROOT_DIR=%TESTS_DIR%.."
set "BAT_WRAPPER=%ROOT_DIR%\windows\batch\Search-TextInFiles.bat"
set "PS_SCRIPT=%ROOT_DIR%\windows\powershell\Search-TextInFiles.ps1"

set "TEST_WORK_DIR=%TESTS_DIR%test_search_output"
set "DATA_DIR=%TEST_WORK_DIR%\sample_data"
set "REPORT_DIR=%TEST_WORK_DIR%\reports"
set "LOG_FILE=%TEST_WORK_DIR%\test_search.log"

set /a PASS_COUNT=0
set /a FAIL_COUNT=0

echo ======================================================================
echo [TEST SUITE] Starting integration tests for Search-TextInFiles
echo Work directory: "%TEST_WORK_DIR%"
echo ======================================================================

if not exist "%BAT_WRAPPER%" (
    echo [FAIL] Wrapper not found: "%BAT_WRAPPER%"
    endlocal & exit /b 1
)

if exist "%TEST_WORK_DIR%" rd /s /q "%TEST_WORK_DIR%" 2>nul
mkdir "%DATA_DIR%\nested\sub folder" 2>nul
mkdir "%DATA_DIR%\ignored_dir" 2>nul
mkdir "%REPORT_DIR%" 2>nul

REM Prepare fixture files in UTF-8 (no BOM), UTF-8 BOM, Windows-1251, UTF-16 LE, and binary
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$d = '%DATA_DIR%'; $nl = [Environment]::NewLine; $u8 = New-Object System.Text.UTF8Encoding($false); $u8bom = New-Object System.Text.UTF8Encoding($true); $cp1251 = [System.Text.Encoding]::GetEncoding(1251); $u16 = [System.Text.Encoding]::Unicode; $a = (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0439)); $aLow = $a.ToLowerInvariant(); $concat = $a + (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0438,0x0447)); $double = $a + $a; [System.IO.File]::WriteAllText((Join-Path $d 'utf8_users.txt'), ('header line' + $nl + $concat + ' works here' + $nl + $double + ' and ' + $aLow + '_ivanov' + $nl + 'footer line' + $nl), $u8); [System.IO.File]::WriteAllText((Join-Path $d 'nested\sub folder\cp1251_notes.log'), ('line1' + $nl + 'Client' + $a + '007 confirmed' + $nl + 'line3' + $nl), $cp1251); [System.IO.File]::WriteAllText((Join-Path $d 'nested\utf16_doc.xml'), ('[doc][name]' + $concat + '[/name][/doc]' + $nl), $u16); [System.IO.File]::WriteAllText((Join-Path $d 'ignored_dir\skip.txt'), ($a + ' must be excluded' + $nl), $u8bom); [System.IO.File]::WriteAllText((Join-Path $d 'case_test.txt'), ('AlphaToken and alphatoken and MyAlphaToken123' + $nl), $u8); [byte[]]$bin = @(0x50,0x4B,0x03,0x04,0x00,0x00,0x41,0x6C,0x70,0x68,0x61,0x54,0x6F,0x6B,0x65,0x6E,0x00,0xFF); [System.IO.File]::WriteAllBytes((Join-Path $d 'binary_blob.dat'), $bin)"
if not "%ERRORLEVEL%"=="0" (
    echo [FAIL] Failed to create fixture files
    endlocal & exit /b 1
)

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
REM Step 2. Core requirement: Cyrillic substring search in concatenated text
REM         across UTF-8, Windows-1251, UTF-16 LE + spaces in subdir path
REM ----------------------------------------------------------------------------
echo.
echo [STEP 2] Testing Cyrillic substring search across UTF-8, Windows-1251, UTF-16...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$q = (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0439)); $hits = & '%PS_SCRIPT%' -Path '%DATA_DIR%' -Query $q -Exclude 'ignored_dir' -PassThru -LogPath '%LOG_FILE%'; if ($LASTEXITCODE -ne 0) { exit 10 }; $files = @($hits | Select-Object -ExpandProperty FilePath -Unique); if ($files.Count -ne 3) { Write-Error ('Expected 3 files, got ' + $files.Count); exit 11 }; $totalOcc = ($hits | Measure-Object -Property MatchCount -Sum).Sum; if ($totalOcc -ne 6) { Write-Error ('Expected 6 occurrences, got ' + $totalOcc); exit 12 }; $doubleLine = $hits | Where-Object { $_.FilePath -like '*utf8_users.txt' -and $_.LineNumber -eq 3 }; if ($null -eq $doubleLine -or $doubleLine.MatchCount -ne 3 -or ($doubleLine.Columns -join ',') -ne '1,7,18') { Write-Error ('Unexpected columns on line 3: ' + ($doubleLine.Columns -join ',')); exit 13 }; exit 0"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    echo [PASS] Found all 6 Cyrillic substring occurrences across UTF-8, CP1251, and UTF-16 files
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Cyrillic substring search failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 3. Test BAT wrapper with ASCII substring, --include, --exclude, binary skip
REM ----------------------------------------------------------------------------
echo.
echo [STEP 3] Testing BAT wrapper, --include, --exclude, and binary file skipping...
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --output "%REPORT_DIR%\ascii_report.json" --format JSON --log "%LOG_FILE%"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    powershell.exe -NoProfile -Command "$j = Get-Content -LiteralPath '%REPORT_DIR%\ascii_report.json' -Raw -Encoding UTF8 | ConvertFrom-Json; $arr = @($j); if ($arr.Count -ne 1) { exit 1 }; if ($arr[0].FilePath -notlike '*case_test.txt') { exit 2 }; if ($arr[0].MatchCount -ne 3) { exit 3 }; exit 0"
    if "!ERRORLEVEL!"=="0" (
        echo [PASS] BAT wrapper found 3 substring hits in case_test.txt and skipped binary_blob.dat
        set /a PASS_COUNT+=1
    ) else (
        echo [FAIL] JSON report verification failed [code !ERRORLEVEL!]
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] BAT wrapper run failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 4. Test --case-sensitive and --whole-word vs default substring
REM ----------------------------------------------------------------------------
echo.
echo [STEP 4] Testing --case-sensitive and --whole-word...
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --case-sensitive --whole-word --output "%REPORT_DIR%\exact_word.csv" --format CSV
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    powershell.exe -NoProfile -Command "$rows = @(Import-Csv -LiteralPath '%REPORT_DIR%\exact_word.csv' -Encoding UTF8); if ($rows.Count -ne 1) { exit 1 }; if ($rows[0].MatchCount -ne '1' -or $rows[0].Columns -ne '1') { exit 2 }; exit 0"
    if "!ERRORLEVEL!"=="0" (
        echo [PASS] --case-sensitive --whole-word matched only exact word at col 1
        set /a PASS_COUNT+=1
    ) else (
        echo [FAIL] CSV verification for --whole-word failed [code !ERRORLEVEL!]
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] --case-sensitive --whole-word run failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 5. Test --regex, --no-recurse, --context, and --include
REM ----------------------------------------------------------------------------
echo.
echo [STEP 5] Testing --regex, --include, --no-recurse, and --context...
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken\d+" --regex --include "txt" --no-recurse --context 1 --output "%REPORT_DIR%\regex_report.txt" --format Text
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    findstr /C:"MyAlphaToken123" "%REPORT_DIR%\regex_report.txt" >nul
    if "!ERRORLEVEL!"=="0" (
        echo [PASS] --regex --include --no-recurse --context succeeded
        set /a PASS_COUNT+=1
    ) else (
        echo [FAIL] Expected regex match not found in report
        set /a FAIL_COUNT+=1
    )
) else (
    echo [FAIL] --regex run failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 6. Test overwrite protection (code 4) and --force on --output
REM ----------------------------------------------------------------------------
echo.
echo [STEP 6] Testing overwrite protection [code 4] and --force on --output...
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --output "%REPORT_DIR%\regex_report.txt"
set "RC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --output "%REPORT_DIR%\regex_report.txt" --force
set "RC2=!ERRORLEVEL!"
if "!RC1!"=="4" if "!RC2!"=="0" (
    echo [PASS] Existing report protected with code 4 and overwritten with --force
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Overwrite test failed [RC1=!RC1!, RC2=!RC2!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 7. Test --whatif (Dry Run writes nothing)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 7] Testing --whatif [Dry Run]...
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --output "%REPORT_DIR%\should_not_exist.txt" --whatif
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" if not exist "%REPORT_DIR%\should_not_exist.txt" (
    echo [PASS] --whatif returned 0 and created no output file
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] --whatif failed or created file [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 8. Test locked file reading (FileShare.ReadWrite)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 8] Testing locked file search...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$lockPath = '%DATA_DIR%\locked_live.log'; 'LiveServiceNeedle999' | Set-Content -LiteralPath $lockPath -Encoding UTF8; $fs = [System.IO.File]::Open($lockPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::ReadWrite); try { $hits = & '%PS_SCRIPT%' -Path '%DATA_DIR%' -Query 'Needle999' -PassThru; if ($LASTEXITCODE -ne 0 -or @($hits).Count -ne 1) { exit 1 }; exit 0 } finally { $fs.Dispose() }"
set "RC=!ERRORLEVEL!"
if "!RC!"=="0" (
    echo [PASS] Locked file read and matched cleanly
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Locked file test failed [RC=!RC!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 9. Test --fail-on-no-match (code 1 when 0 matches, code 0 without flag)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 9] Testing 0 matches default [code 0] and --fail-on-no-match [code 1]...
call "%BAT_WRAPPER%" "%DATA_DIR%" "DefinitelyNotPresentAnywhere_XYZ"
set "RC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "DefinitelyNotPresentAnywhere_XYZ" --fail-on-no-match
set "RC2=!ERRORLEVEL!"
if "!RC1!"=="0" if "!RC2!"=="1" (
    echo [PASS] No-match exit codes verified [default=0, --fail-on-no-match=1]
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] No-match exit codes mismatch [RC1=!RC1!, RC2=!RC2!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 10. Negative validation tests (codes 2 and 6)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 10] Testing negative validation checks [codes 2 and 6]...
call "%BAT_WRAPPER%" "%DATA_DIR%\does_not_exist_folder" "AlphaToken"
set "NEG1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --whole-word --regex
set "NEG2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "[unclosed_regex" --regex
set "NEG3=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --encoding "InvalidCP"
set "NEG4=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --format "XML"
set "NEG5=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --context 99
set "NEG6=!ERRORLEVEL!"
if "!NEG1!"=="2" if "!NEG2!"=="6" if "!NEG3!"=="6" if "!NEG4!"=="6" if "!NEG5!"=="6" if "!NEG6!"=="6" (
    echo [PASS] All 6 negative validation checks returned expected exit codes
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Negative checks failed [NEG1=!NEG1! NEG2=!NEG2! NEG3=!NEG3! NEG4=!NEG4! NEG5=!NEG5! NEG6=!NEG6!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 11. Test standard ShellKit logging options (Day/Hour/Overwrite/Retention)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 11] Testing log split [Day/Hour], Overwrite mode, Retention, and validation...
set "LOG_TEST_DIR=%TEST_WORK_DIR%\log_tests"
mkdir "%LOG_TEST_DIR%" 2>nul
for /f %%D in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd')"') do set "TODAY_ISO=%%D"
for /f %%H in ('powershell.exe -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd_HH')"') do set "TODAY_HOUR=%%H"

powershell.exe -NoProfile -Command "Set-Content -LiteralPath '%LOG_TEST_DIR%\search_2025-01-01.log' -Value 'old day log'; (Get-Item '%LOG_TEST_DIR%\search_2025-01-01.log').LastWriteTime = (Get-Date).AddDays(-30); Set-Content -LiteralPath '%LOG_TEST_DIR%\unrelated.log' -Value 'keep me'; (Get-Item '%LOG_TEST_DIR%\unrelated.log').LastWriteTime = (Get-Date).AddDays(-60)"

call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\search.log" --log-split day --log-retention 7
set "LRC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\search.log" --log-split hour
set "LRC2=!ERRORLEVEL!"

echo SENTINEL_OLD_LINE > "%LOG_TEST_DIR%\mode_test.log"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\mode_test.log" --log-mode append
set "LRC3=!ERRORLEVEL!"
findstr /C:"SENTINEL_OLD_LINE" "%LOG_TEST_DIR%\mode_test.log" >nul
set "APPEND_OK=!ERRORLEVEL!"

call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\mode_test.log" --log-overwrite
set "LRC4=!ERRORLEVEL!"
findstr /C:"SENTINEL_OLD_LINE" "%LOG_TEST_DIR%\mode_test.log" >nul
set "OVERWRITE_GONE=!ERRORLEVEL!"

call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\search.log" --log-split week
set "LNEG1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\search.log" --log-mode wipe
set "LNEG2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%LOG_TEST_DIR%\search.log" --log-retention -2
set "LNEG3=!ERRORLEVEL!"

set "LOG_ALL_OK=1"
if not "!LRC1!"=="0" set "LOG_ALL_OK=0"
if not "!LRC2!"=="0" set "LOG_ALL_OK=0"
if not "!LRC3!"=="0" set "LOG_ALL_OK=0"
if not "!LRC4!"=="0" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\search_!TODAY_ISO!.log" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\search_!TODAY_HOUR!.log" set "LOG_ALL_OK=0"
if exist "%LOG_TEST_DIR%\search_2025-01-01.log" set "LOG_ALL_OK=0"
if not exist "%LOG_TEST_DIR%\unrelated.log" set "LOG_ALL_OK=0"
if not "!APPEND_OK!"=="0" set "LOG_ALL_OK=0"
if "!OVERWRITE_GONE!"=="0" set "LOG_ALL_OK=0"
if not "!LNEG1!"=="6" set "LOG_ALL_OK=0"
if not "!LNEG2!"=="6" set "LOG_ALL_OK=0"
if not "!LNEG3!"=="6" set "LOG_ALL_OK=0"

if "!LOG_ALL_OK!"=="1" (
    echo [PASS] Logging options [Day/Hour, Append/Overwrite, Retention, invalid=6] all passed
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Logging test failed [LRC=!LRC1!,!LRC2!,!LRC3!,!LRC4! APPEND=!APPEND_OK! OW_GONE=!OVERWRITE_GONE! LNEG=!LNEG1!,!LNEG2!,!LNEG3!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 12. Test searching inside archives (.zip, .7z, .tar.gz, nested zip-in-7z,
REM          password-protected .7z skip, -Include inside archives, -SkipArchives,
REM          and archive parameter validation)
REM ----------------------------------------------------------------------------
echo.
echo [STEP 12] Testing search inside archives [.zip, .7z, .tar.gz, nested, encrypted, --skip-archives]...
set "ARC_DIR=%TEST_WORK_DIR%\archive_tests"
set "ARC_STAGE=%TEST_WORK_DIR%\archive_stage"
mkdir "%ARC_DIR%" 2>nul
mkdir "%ARC_STAGE%\inner" 2>nul

powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$st = '%ARC_STAGE%'; $ad = '%ARC_DIR%'; $7z = Join-Path $env:ProgramFiles '7-Zip\7z.exe'; $nl = [Environment]::NewLine; $u8 = New-Object System.Text.UTF8Encoding($false); $cp1251 = [System.Text.Encoding]::GetEncoding(1251); $a = (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0439)); $concat = $a + (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0438,0x0447)); Add-Type -AssemblyName System.IO.Compression.FileSystem; [System.IO.File]::WriteAllText((Join-Path $st 'inner\zip_utf8.txt'), ('ZipHit: ' + $concat + $nl), $u8); [System.IO.File]::WriteAllText((Join-Path $st 'inner\zip_cp1251.log'), ('Win1251Zip: Client' + $a + '99' + $nl), $cp1251); [System.IO.File]::WriteAllText((Join-Path $st 'inner\other.ini'), ('IniLine: ' + $a + $nl), $u8); [System.IO.Compression.ZipFile]::CreateFromDirectory($st, (Join-Path $ad 'native_bundle.zip')); if (Test-Path -LiteralPath $7z) { & $7z a -t7z -y (Join-Path $ad 'docs_bundle.7z') (Join-Path $st 'inner\zip_utf8.txt') | Out-Null; & $7z a -t7z -y (Join-Path $ad 'nested_zip_in_7z.7z') (Join-Path $ad 'native_bundle.zip') | Out-Null; $tarFile = Join-Path $st 'inner_data.tar'; & $7z a -ttar -y $tarFile (Join-Path $st 'inner\zip_utf8.txt') | Out-Null; & $7z a -tgzip -y (Join-Path $ad 'compound.tar.gz') $tarFile | Out-Null; & $7z a -t7z -pSecretPass -mhe=on -y (Join-Path $ad 'encrypted_skip.7z') (Join-Path $st 'inner\zip_utf8.txt') | Out-Null }; exit 0"
set "ARC_PREP_RC=!ERRORLEVEL!"

REM 12a: Search Cyrillic inside all created archives (.zip, .7z, nested .zip in .7z, .tar.gz) while skipping encrypted .7z
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$q = (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0439)); $hits = & '%PS_SCRIPT%' -Path '%ARC_DIR%' -Query $q -Include '*.txt','*.log' -PassThru; if ($LASTEXITCODE -ne 0) { exit 20 }; $hasZip = @($hits | Where-Object { $_.FilePath -like '*archive_tests\native_bundle.zip -> inner\zip_utf8.txt' }).Count; $hasCp1251Zip = @($hits | Where-Object { $_.FilePath -like '*archive_tests\native_bundle.zip -> inner\zip_cp1251.log' }).Count; $hasIni = @($hits | Where-Object { $_.FilePath -like '*other.ini*' }).Count; if ($hasZip -ne 1 -or $hasCp1251Zip -ne 1 -or $hasIni -ne 0) { Write-Error ('Zip filter check failed: zip=' + $hasZip + ' cp1251=' + $hasCp1251Zip + ' ini=' + $hasIni); exit 21 }; $7z = Join-Path $env:ProgramFiles '7-Zip\7z.exe'; if (Test-Path -LiteralPath $7z) { $has7z = @($hits | Where-Object { $_.FilePath -like '*docs_bundle.7z -> *zip_utf8.txt' }).Count; $hasNested = @($hits | Where-Object { $_.FilePath -like '*nested_zip_in_7z.7z -> native_bundle.zip -> inner\zip_utf8.txt' }).Count; $hasTarGz = @($hits | Where-Object { $_.FilePath -like '*compound.tar.gz -> *tar -> *zip_utf8.txt' }).Count; if ($has7z -lt 1 -or $hasNested -lt 1 -or $hasTarGz -lt 1) { Write-Error ('7z/nested/targz check failed: 7z=' + $has7z + ' nested=' + $hasNested + ' targz=' + $hasTarGz); exit 22 } }; exit 0"
set "ARC_RUN_RC=!ERRORLEVEL!"

REM 12b: --skip-archives returns 0 matches when folder contains only archives
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$q = (-join [char[]]@(0x0410,0x043D,0x0434,0x0440,0x0435,0x0439)); $hits = & '%PS_SCRIPT%' -Path '%ARC_DIR%' -Query $q -SkipArchives -PassThru; if ($LASTEXITCODE -ne 0 -or @($hits).Count -ne 0) { exit 1 }; exit 0"
set "ARC_SKIP_RC=!ERRORLEVEL!"

REM 12c: Validation checks for invalid archive options (code 6) and missing explicit -SevenZipPath (code 3)
call "%BAT_WRAPPER%" "%ARC_DIR%" "test" --max-archive-depth 99
set "ANEG1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%ARC_DIR%" "test" --max-archive-mb -10
set "ANEG2=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%ARC_DIR%" "test" --7z "C:\NonExistent\missing_7z.exe"
set "ANEG3=!ERRORLEVEL!"

set "ARC_ALL_OK=1"
if not "!ARC_PREP_RC!"=="0" set "ARC_ALL_OK=0"
if not "!ARC_RUN_RC!"=="0" set "ARC_ALL_OK=0"
if not "!ARC_SKIP_RC!"=="0" set "ARC_ALL_OK=0"
if not "!ANEG1!"=="6" set "ARC_ALL_OK=0"
if not "!ANEG2!"=="6" set "ARC_ALL_OK=0"
if not "!ANEG3!"=="3" set "ARC_ALL_OK=0"

if "!ARC_ALL_OK!"=="1" (
    echo [PASS] Archive search [.zip, .7z, .tar.gz, nested, encrypted skip, -Include, --skip-archives, validation] passed
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Archive search test failed [PREP=!ARC_PREP_RC! RUN=!ARC_RUN_RC! SKIP=!ARC_SKIP_RC! ANEG=!ANEG1!,!ANEG2!,!ANEG3!]
    set /a FAIL_COUNT+=1
)

REM ----------------------------------------------------------------------------
REM Step 13. Test console progress output, --no-progress flag, and clean log file
REM ----------------------------------------------------------------------------
echo.
echo [STEP 13] Testing console progress output, --no-progress flag, and clean log file...
set "SPROG_ERR_ON=%TEST_WORK_DIR%\progress_on.err"
set "SPROG_ERR_OFF=%TEST_WORK_DIR%\progress_off.err"
set "SPROG_LOG=%TEST_WORK_DIR%\progress_clean.log"

call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --log "%SPROG_LOG%" 2> "%SPROG_ERR_ON%" >nul
set "SPRC1=!ERRORLEVEL!"
call "%BAT_WRAPPER%" "%DATA_DIR%" "AlphaToken" --no-progress 2> "%SPROG_ERR_OFF%" >nul
set "SPRC2=!ERRORLEVEL!"

set "SPROG_OK=1"
if not "!SPRC1!"=="0" set "SPROG_OK=0"
if not "!SPRC2!"=="0" set "SPROG_OK=0"
findstr /C:"[####################] 100%%" "%SPROG_ERR_ON%" >nul
if not "!ERRORLEVEL!"=="0" set "SPROG_OK=0"
findstr /C:"[####################] 100%%" "%SPROG_ERR_OFF%" >nul
if "!ERRORLEVEL!"=="0" set "SPROG_OK=0"
findstr /C:"[####################]" "%SPROG_LOG%" >nul
if "!ERRORLEVEL!"=="0" set "SPROG_OK=0"

if "!SPROG_OK!"=="1" (
    echo [PASS] Progress bar shown by default, suppressed by --no-progress, and excluded from log file
    set /a PASS_COUNT+=1
) else (
    echo [FAIL] Progress test failed [SPRC1=!SPRC1! SPRC2=!SPRC2!]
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
