@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================================
REM Name:         Search-TextInFiles.bat
REM Purpose:      BAT wrapper to invoke Search-TextInFiles.ps1 from cmd.exe or
REM               Windows Task Scheduler.
REM OS:           Windows 10/11, Windows Server 2016+
REM Positional Parameters:
REM   %1  - Path (Folder or file to search) or --help/-h//?            [Required]
REM   %2  - Query (Text value to search; substring match by default)   [Required]
REM Named Options (can appear anywhere):
REM   --path / -Path <value>
REM   --query / --text / --pattern / -Query <value>
REM   --include / --filter / -Include <mask1,mask2>
REM   --exclude / -Exclude <mask1,mask2>
REM   --no-recurse / -NoRecurse
REM   --case-sensitive / --cs / -CaseSensitive
REM   --whole-word / --word / -WholeWord
REM   --regex / -Regex
REM   --encoding / -Encoding <Auto|UTF8|Windows1251|OEM866|Unicode|BigEndianUnicode|ASCII>
REM   --include-binary / -IncludeBinary
REM   --skip-archives / --no-archives / -SkipArchives
REM   --max-archive-depth / -MaxArchiveDepth <1..10>
REM   --max-archive-mb / -MaxArchiveExtractMB <N>
REM   --7z / -SevenZipPath <path_to_7z.exe>
REM   --max-size-mb / -MaxFileSizeMB <N>
REM   --context / --context-lines / -ContextLines <0..20>
REM   --max-matches / --limit / -MaxMatches <N>
REM   --max-preview / -MaxLinePreview <N>
REM   --files-only / -FilesOnly
REM   --output / --out / -OutputPath <file>
REM   --format / -OutputFormat <Text|CSV|JSON>
REM   --force / -Force
REM   --fail-on-no-match / -FailOnNoMatch
REM   --no-progress / -NoProgress
REM   --whatif / --dry-run / -WhatIf
REM   --log / -LogPath <file>
REM   --log-split / --log-period / -LogSplit <None|Day|Hour>
REM   --log-mode / -LogMode <Append|Overwrite>
REM   --log-overwrite / --log-clear
REM   --log-retention / --log-retention-days / -LogRetentionDays <N>
REM Exit Codes:
REM   0    - Success (or --help / --whatif)
REM   1..6 - Error codes from Search-TextInFiles.ps1
REM ============================================================================

set "SCRIPT_DIR=%~dp0"
set "PS_SCRIPT=%SCRIPT_DIR%..\powershell\Search-TextInFiles.ps1"

if not exist "%PS_SCRIPT%" (
    echo [ERROR] PowerShell script not found: "%PS_SCRIPT%" >&2
    endlocal & exit /b 1
)

if ""%1""=="""" (
    powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -Help
    endlocal & exit /b 2
)

if /I "%~1"=="--help" goto :show_help
if /I "%~1"=="-help"  goto :show_help
if /I "%~1"=="-h"     goto :show_help
if /I "%~1"=="/?"     goto :show_help

set "SEARCH_PATH="
set "SEARCH_QUERY="
set "INCLUDE_MASK="
set "EXCLUDE_MASK="
set "ENC_MODE="
set "MAX_ARC_DEPTH="
set "MAX_ARC_MB="
set "SEVENZIP_PATH="
set "MAX_SIZE_MB="
set "CTX_LINES="
set "MAX_MATCHES="
set "MAX_PREVIEW="
set "OUT_PATH="
set "OUT_FORMAT="
set "LOG_PATH="
set "LOG_SPLIT="
set "LOG_MODE="
set "LOG_RETENTION="
set "SWITCH_ARGS="
set /a POS_IDX=0

:parse_loop
if ""%1""=="""" goto :parse_done

set "CUR_ARG=%~1"

if /I "%CUR_ARG%"=="--help" goto :show_help
if /I "%CUR_ARG%"=="-help"  goto :show_help
if /I "%CUR_ARG%"=="-h"     goto :show_help
if /I "%CUR_ARG%"=="/?"     goto :show_help

REM Named options that require a value argument
if /I "%CUR_ARG%"=="--path"               goto :opt_path
if /I "%CUR_ARG%"=="-Path"                goto :opt_path

if /I "%CUR_ARG%"=="--query"              goto :opt_query
if /I "%CUR_ARG%"=="--text"               goto :opt_query
if /I "%CUR_ARG%"=="--pattern"            goto :opt_query
if /I "%CUR_ARG%"=="-Query"               goto :opt_query

if /I "%CUR_ARG%"=="--include"            goto :opt_include
if /I "%CUR_ARG%"=="--filter"             goto :opt_include
if /I "%CUR_ARG%"=="-Include"             goto :opt_include

if /I "%CUR_ARG%"=="--exclude"            goto :opt_exclude
if /I "%CUR_ARG%"=="-Exclude"             goto :opt_exclude

if /I "%CUR_ARG%"=="--encoding"           goto :opt_encoding
if /I "%CUR_ARG%"=="-Encoding"            goto :opt_encoding

if /I "%CUR_ARG%"=="--max-archive-depth"  goto :opt_max_arc_depth
if /I "%CUR_ARG%"=="-MaxArchiveDepth"     goto :opt_max_arc_depth

if /I "%CUR_ARG%"=="--max-archive-mb"     goto :opt_max_arc_mb
if /I "%CUR_ARG%"=="-MaxArchiveExtractMB" goto :opt_max_arc_mb

if /I "%CUR_ARG%"=="--7z"                 goto :opt_7z
if /I "%CUR_ARG%"=="-SevenZipPath"        goto :opt_7z

if /I "%CUR_ARG%"=="--max-size-mb"        goto :opt_max_size
if /I "%CUR_ARG%"=="-MaxFileSizeMB"       goto :opt_max_size

if /I "%CUR_ARG%"=="--context"            goto :opt_context
if /I "%CUR_ARG%"=="--context-lines"      goto :opt_context
if /I "%CUR_ARG%"=="-ContextLines"        goto :opt_context

if /I "%CUR_ARG%"=="--max-matches"        goto :opt_max_matches
if /I "%CUR_ARG%"=="--limit"              goto :opt_max_matches
if /I "%CUR_ARG%"=="-MaxMatches"          goto :opt_max_matches

if /I "%CUR_ARG%"=="--max-preview"        goto :opt_max_preview
if /I "%CUR_ARG%"=="-MaxLinePreview"      goto :opt_max_preview

if /I "%CUR_ARG%"=="--output"             goto :opt_output
if /I "%CUR_ARG%"=="--out"                goto :opt_output
if /I "%CUR_ARG%"=="-OutputPath"          goto :opt_output

if /I "%CUR_ARG%"=="--format"             goto :opt_format
if /I "%CUR_ARG%"=="-OutputFormat"        goto :opt_format

if /I "%CUR_ARG%"=="--log"                goto :opt_log
if /I "%CUR_ARG%"=="-LogPath"             goto :opt_log

if /I "%CUR_ARG%"=="--log-split"          goto :opt_log_split
if /I "%CUR_ARG%"=="--log-period"         goto :opt_log_split
if /I "%CUR_ARG%"=="-LogSplit"            goto :opt_log_split

if /I "%CUR_ARG%"=="--log-mode"           goto :opt_log_mode
if /I "%CUR_ARG%"=="-LogMode"             goto :opt_log_mode

if /I "%CUR_ARG%"=="--log-retention"      goto :opt_log_retention
if /I "%CUR_ARG%"=="--log-retention-days" goto :opt_log_retention
if /I "%CUR_ARG%"=="--log-keep-days"      goto :opt_log_retention
if /I "%CUR_ARG%"=="-LogRetentionDays"    goto :opt_log_retention

REM Switch flags
set "IS_SWITCH=0"
if /I "%CUR_ARG%"=="--no-recurse"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -NoRecurse" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-NoRecurse"        ( set "SWITCH_ARGS=!SWITCH_ARGS! -NoRecurse" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--case-sensitive"  ( set "SWITCH_ARGS=!SWITCH_ARGS! -CaseSensitive" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--cs"              ( set "SWITCH_ARGS=!SWITCH_ARGS! -CaseSensitive" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-CaseSensitive"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -CaseSensitive" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--whole-word"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -WholeWord" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--word"            ( set "SWITCH_ARGS=!SWITCH_ARGS! -WholeWord" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-WholeWord"        ( set "SWITCH_ARGS=!SWITCH_ARGS! -WholeWord" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--regex"           ( set "SWITCH_ARGS=!SWITCH_ARGS! -Regex" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-Regex"            ( set "SWITCH_ARGS=!SWITCH_ARGS! -Regex" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--include-binary"  ( set "SWITCH_ARGS=!SWITCH_ARGS! -IncludeBinary" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-IncludeBinary"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -IncludeBinary" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--skip-archives"   ( set "SWITCH_ARGS=!SWITCH_ARGS! -SkipArchives" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--no-archives"     ( set "SWITCH_ARGS=!SWITCH_ARGS! -SkipArchives" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-SkipArchives"     ( set "SWITCH_ARGS=!SWITCH_ARGS! -SkipArchives" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-NoArchives"       ( set "SWITCH_ARGS=!SWITCH_ARGS! -SkipArchives" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--files-only"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -FilesOnly" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-FilesOnly"        ( set "SWITCH_ARGS=!SWITCH_ARGS! -FilesOnly" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--force"           ( set "SWITCH_ARGS=!SWITCH_ARGS! -Force" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-Force"            ( set "SWITCH_ARGS=!SWITCH_ARGS! -Force" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--fail-on-no-match" ( set "SWITCH_ARGS=!SWITCH_ARGS! -FailOnNoMatch" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-FailOnNoMatch"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -FailOnNoMatch" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--whatif"          ( set "SWITCH_ARGS=!SWITCH_ARGS! -WhatIf" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--dry-run"         ( set "SWITCH_ARGS=!SWITCH_ARGS! -WhatIf" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-WhatIf"           ( set "SWITCH_ARGS=!SWITCH_ARGS! -WhatIf" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--log-overwrite"   ( set "LOG_MODE=Overwrite" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--log-clear"       ( set "LOG_MODE=Overwrite" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--no-progress"     ( set "SWITCH_ARGS=!SWITCH_ARGS! -NoProgress" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-NoProgress"       ( set "SWITCH_ARGS=!SWITCH_ARGS! -NoProgress" & set "IS_SWITCH=1" )

if "!IS_SWITCH!"=="1" (
    shift
    goto :parse_loop
)

REM Positional argument slots
set /a POS_IDX+=1
if "!POS_IDX!"=="1" set "SEARCH_PATH=%~1"
if "!POS_IDX!"=="2" set "SEARCH_QUERY=%~1"

shift
goto :parse_loop

:opt_path
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [folder or file path]. >&2
    endlocal & exit /b 6
)
set "SEARCH_PATH=%~2"
shift
shift
goto :parse_loop

:opt_query
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [search text]. >&2
    endlocal & exit /b 6
)
set "SEARCH_QUERY=%~2"
shift
shift
goto :parse_loop

:opt_include
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [e.g. *.txt,*.log]. >&2
    endlocal & exit /b 6
)
set "INCLUDE_MASK=%~2"
shift
shift
goto :parse_loop

:opt_exclude
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [e.g. .git,node_modules,*.bak]. >&2
    endlocal & exit /b 6
)
set "EXCLUDE_MASK=%~2"
shift
shift
goto :parse_loop

:opt_encoding
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [Auto, UTF8, Windows1251, OEM866, Unicode, BigEndianUnicode, ASCII]. >&2
    endlocal & exit /b 6
)
set "ENC_MODE=%~2"
shift
shift
goto :parse_loop

:opt_max_arc_depth
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [1..10]. >&2
    endlocal & exit /b 6
)
set "MAX_ARC_DEPTH=%~2"
shift
shift
goto :parse_loop

:opt_max_arc_mb
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [max uncompressed archive size in MB]. >&2
    endlocal & exit /b 6
)
set "MAX_ARC_MB=%~2"
shift
shift
goto :parse_loop

:opt_7z
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [path to 7z.exe]. >&2
    endlocal & exit /b 6
)
set "SEVENZIP_PATH=%~2"
shift
shift
goto :parse_loop

:opt_max_size
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [max file size in MB]. >&2
    endlocal & exit /b 6
)
set "MAX_SIZE_MB=%~2"
shift
shift
goto :parse_loop

:opt_context
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [0..20 context lines]. >&2
    endlocal & exit /b 6
)
set "CTX_LINES=%~2"
shift
shift
goto :parse_loop

:opt_max_matches
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [max matches count]. >&2
    endlocal & exit /b 6
)
set "MAX_MATCHES=%~2"
shift
shift
goto :parse_loop

:opt_max_preview
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [max preview length]. >&2
    endlocal & exit /b 6
)
set "MAX_PREVIEW=%~2"
shift
shift
goto :parse_loop

:opt_output
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [output report file path]. >&2
    endlocal & exit /b 6
)
set "OUT_PATH=%~2"
shift
shift
goto :parse_loop

:opt_format
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [Text, CSV, JSON]. >&2
    endlocal & exit /b 6
)
set "OUT_FORMAT=%~2"
shift
shift
goto :parse_loop

:opt_log
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [log file path]. >&2
    endlocal & exit /b 6
)
set "LOG_PATH=%~2"
shift
shift
goto :parse_loop

:opt_log_split
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [None, Day, Hour]. >&2
    endlocal & exit /b 6
)
set "LOG_SPLIT=%~2"
shift
shift
goto :parse_loop

:opt_log_mode
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [Append, Overwrite]. >&2
    endlocal & exit /b 6
)
set "LOG_MODE=%~2"
shift
shift
goto :parse_loop

:opt_log_retention
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [days, e.g. 7 or 30]. >&2
    endlocal & exit /b 6
)
set "LOG_RETENTION=%~2"
shift
shift
goto :parse_loop

:show_help
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -Help
endlocal & exit /b 0

:parse_done
if "%SEARCH_PATH%"=="" (
    echo [ERROR] Missing required Path argument. Use --help for usage. >&2
    endlocal & exit /b 2
)
if "%SEARCH_QUERY%"=="" (
    echo [ERROR] Missing required Query argument. Use --help for usage. >&2
    endlocal & exit /b 2
)

set "OPT_ARGS="
if not "%INCLUDE_MASK%"==""  set "OPT_ARGS=!OPT_ARGS! -Include "%INCLUDE_MASK%""
if not "%EXCLUDE_MASK%"==""  set "OPT_ARGS=!OPT_ARGS! -Exclude "%EXCLUDE_MASK%""
if not "%ENC_MODE%"==""      set "OPT_ARGS=!OPT_ARGS! -Encoding "%ENC_MODE%""
if not "%MAX_ARC_DEPTH%"=="" set "OPT_ARGS=!OPT_ARGS! -MaxArchiveDepth %MAX_ARC_DEPTH%"
if not "%MAX_ARC_MB%"==""    set "OPT_ARGS=!OPT_ARGS! -MaxArchiveExtractMB %MAX_ARC_MB%"
if not "%SEVENZIP_PATH%"=="" set "OPT_ARGS=!OPT_ARGS! -SevenZipPath "%SEVENZIP_PATH%""
if not "%MAX_SIZE_MB%"==""   set "OPT_ARGS=!OPT_ARGS! -MaxFileSizeMB %MAX_SIZE_MB%"
if not "%CTX_LINES%"==""     set "OPT_ARGS=!OPT_ARGS! -ContextLines %CTX_LINES%"
if not "%MAX_MATCHES%"==""   set "OPT_ARGS=!OPT_ARGS! -MaxMatches %MAX_MATCHES%"
if not "%MAX_PREVIEW%"==""   set "OPT_ARGS=!OPT_ARGS! -MaxLinePreview %MAX_PREVIEW%"
if not "%OUT_PATH%"==""      set "OPT_ARGS=!OPT_ARGS! -OutputPath "%OUT_PATH%""
if not "%OUT_FORMAT%"==""    set "OPT_ARGS=!OPT_ARGS! -OutputFormat "%OUT_FORMAT%""
if not "%LOG_PATH%"==""      set "OPT_ARGS=!OPT_ARGS! -LogPath "%LOG_PATH%""
if not "%LOG_SPLIT%"==""     set "OPT_ARGS=!OPT_ARGS! -LogSplit "%LOG_SPLIT%""
if not "%LOG_MODE%"==""      set "OPT_ARGS=!OPT_ARGS! -LogMode "%LOG_MODE%""
if not "%LOG_RETENTION%"=="" set "OPT_ARGS=!OPT_ARGS! -LogRetentionDays %LOG_RETENTION%"

powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -Path "%SEARCH_PATH%" -Query "%SEARCH_QUERY%" !OPT_ARGS! !SWITCH_ARGS!

set "EXIT_CODE=%ERRORLEVEL%"
endlocal & exit /b %EXIT_CODE%
