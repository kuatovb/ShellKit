@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================================
REM Name:         Archive-FilesTo7z.bat
REM Purpose:      BAT wrapper to invoke Archive-FilesTo7z.ps1 from cmd.exe or
REM               Windows Task Scheduler.
REM OS:           Windows 10/11, Windows Server 2016+
REM Positional Parameters (backward-compatible):
REM   %1  - SourcePath (File or folder) or --help/-h//?                [Required]
REM   %2  - DestinationDir (Target folder for archives)                [Optional]
REM   %3  - FileFilter (e.g. xml, *.log, json, *; default: *)          [Optional]
REM   %4  - CompressionLevel (default: 9 for 7z/zip/gz/bz2/xz; 0 for tar/wim)
REM   %5  - Mode flag: --force | --update | --whatif | --delete |
REM                    --update-delete | --force-delete                [Optional]
REM   %6  - LogPath (Path to log file)                                 [Optional]
REM   %7  - ArchiveType (7z, zip, gzip, bzip2, xz, tar, wim; default: 7z)
REM   %8  - RemoveSource flag: --delete | --remove-source | --keep     [Optional]
REM   %9  - SortBy (none, day, month, year; default: none)             [Optional]
REM   %10 - ArchiveName (extra name prefix for archive)                [Optional]
REM   %11 - DateFormat (.NET date format, e.g. yyyy-MM-dd, yyyy-MM)    [Optional]
REM   %12 - FolderSortBy (none, day, month, year, month-day,
REM                       year-month, year-month-day; default: none)   [Optional]
REM Named Options (can appear anywhere after SourcePath):
REM   --sort / --sort-by / -SortBy <value>
REM   --folder-sort / --inside-sort / -FolderSortBy <value>
REM   --name / --archive-name / -ArchiveName <value>
REM   --date-format / -DateFormat <value>
REM   --log / -LogPath <value>
REM   --log-split / --log-period / -LogSplit <None|Day|Hour>
REM   --log-mode / -LogMode <Append|Overwrite>
REM   --log-overwrite / --log-clear
REM   --log-retention / --log-retention-days / -LogRetentionDays <N>
REM   --force | --update | --whatif | --delete | --remove-source |
REM   --force-delete | --update-delete | --no-progress
REM Exit Codes:
REM   0    - Success (or --help / --whatif)
REM   1..6 - Error codes from Archive-FilesTo7z.ps1
REM ============================================================================

set "SCRIPT_DIR=%~dp0"
set "PS_SCRIPT=%SCRIPT_DIR%..\powershell\Archive-FilesTo7z.ps1"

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

set "SOURCE_PATH="
set "DEST_DIR="
set "FILE_FILTER="
set "COMP_LEVEL="
set "LOG_PATH="
set "LOG_SPLIT="
set "LOG_MODE="
set "LOG_RETENTION="
set "ARCHIVE_TYPE="
set "SORT_BY="
set "ARCHIVE_NAME="
set "DATE_FORMAT="
set "FOLDER_SORT_BY="
set "EXTRA_ARGS="
set /a POS_IDX=0

:parse_loop
if ""%1""=="""" goto :parse_done

set "CUR_ARG=%~1"

if /I "%CUR_ARG%"=="--help" goto :show_help
if /I "%CUR_ARG%"=="-help"  goto :show_help
if /I "%CUR_ARG%"=="-h"     goto :show_help
if /I "%CUR_ARG%"=="/?"     goto :show_help

REM Named options that require a value argument
if /I "%CUR_ARG%"=="--sort"         goto :opt_sort
if /I "%CUR_ARG%"=="--sort-by"      goto :opt_sort
if /I "%CUR_ARG%"=="-SortBy"        goto :opt_sort
if /I "%CUR_ARG%"=="--group-by"     goto :opt_sort
if /I "%CUR_ARG%"=="-GroupBy"       goto :opt_sort

if /I "%CUR_ARG%"=="--folder-sort"  goto :opt_folder_sort
if /I "%CUR_ARG%"=="--inside-sort"  goto :opt_folder_sort
if /I "%CUR_ARG%"=="-FolderSortBy"  goto :opt_folder_sort

if /I "%CUR_ARG%"=="--name"         goto :opt_name
if /I "%CUR_ARG%"=="--archive-name" goto :opt_name
if /I "%CUR_ARG%"=="-ArchiveName"   goto :opt_name

if /I "%CUR_ARG%"=="--date-format"        goto :opt_date_format
if /I "%CUR_ARG%"=="-DateFormat"          goto :opt_date_format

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

REM Mode / switch flags (also preserve positional slots 5 and 8 when passed there)
set "IS_MODE_FLAG=0"
if /I "%CUR_ARG%"=="--force"         ( set "EXTRA_ARGS=!EXTRA_ARGS! -Force" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="-Force"          ( set "EXTRA_ARGS=!EXTRA_ARGS! -Force" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--update"        ( set "EXTRA_ARGS=!EXTRA_ARGS! -Update" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="-Update"         ( set "EXTRA_ARGS=!EXTRA_ARGS! -Update" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--whatif"        ( set "EXTRA_ARGS=!EXTRA_ARGS! -WhatIf" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="-WhatIf"         ( set "EXTRA_ARGS=!EXTRA_ARGS! -WhatIf" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--delete"        ( set "EXTRA_ARGS=!EXTRA_ARGS! -RemoveSource" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--remove-source" ( set "EXTRA_ARGS=!EXTRA_ARGS! -RemoveSource" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="-RemoveSource"   ( set "EXTRA_ARGS=!EXTRA_ARGS! -RemoveSource" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="-DeleteSource"   ( set "EXTRA_ARGS=!EXTRA_ARGS! -RemoveSource" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--force-delete"  ( set "EXTRA_ARGS=!EXTRA_ARGS! -Force -RemoveSource" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--update-delete" ( set "EXTRA_ARGS=!EXTRA_ARGS! -Update -RemoveSource" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--keep"          ( set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--log-overwrite" ( set "LOG_MODE=Overwrite" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--log-clear"     ( set "LOG_MODE=Overwrite" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="--no-progress"   ( set "EXTRA_ARGS=!EXTRA_ARGS! -NoProgress" & set "IS_MODE_FLAG=1" )
if /I "%CUR_ARG%"=="-NoProgress"     ( set "EXTRA_ARGS=!EXTRA_ARGS! -NoProgress" & set "IS_MODE_FLAG=1" )

if "!IS_MODE_FLAG!"=="1" (
    if "!POS_IDX!"=="4" set /a POS_IDX+=1
    if "!POS_IDX!"=="7" set /a POS_IDX+=1
    shift
    goto :parse_loop
)

REM Positional argument slot
set /a POS_IDX+=1
if "!POS_IDX!"=="1"  set "SOURCE_PATH=%~1"
if "!POS_IDX!"=="2"  set "DEST_DIR=%~1"
if "!POS_IDX!"=="3"  set "FILE_FILTER=%~1"
if "!POS_IDX!"=="4"  set "COMP_LEVEL=%~1"
if "!POS_IDX!"=="5"  set "UNUSED_MODE=%~1"
if "!POS_IDX!"=="6"  set "LOG_PATH=%~1"
if "!POS_IDX!"=="7"  set "ARCHIVE_TYPE=%~1"
if "!POS_IDX!"=="8"  set "UNUSED_REMOVE=%~1"
if "!POS_IDX!"=="9"  set "SORT_BY=%~1"
if "!POS_IDX!"=="10" set "ARCHIVE_NAME=%~1"
if "!POS_IDX!"=="11" set "DATE_FORMAT=%~1"
if "!POS_IDX!"=="12" set "FOLDER_SORT_BY=%~1"

shift
goto :parse_loop

:opt_sort
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value: none, day, month, year. >&2
    endlocal & exit /b 6
)
set "SORT_BY=%~2"
shift
shift
goto :parse_loop

:opt_folder_sort
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value: none, day, month, year, month-day, year-month, year-month-day. >&2
    endlocal & exit /b 6
)
set "FOLDER_SORT_BY=%~2"
shift
shift
goto :parse_loop

:opt_name
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [custom archive name prefix]. >&2
    endlocal & exit /b 6
)
set "ARCHIVE_NAME=%~2"
shift
shift
goto :parse_loop

:opt_date_format
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [e.g. yyyy-MM-dd, yyyy-MM]. >&2
    endlocal & exit /b 6
)
set "DATE_FORMAT=%~2"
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
if "%FILE_FILTER%"=="" set "FILE_FILTER=*"
if "%ARCHIVE_TYPE%"=="" set "ARCHIVE_TYPE=7z"

set "OPT_ARGS="
if not "%DEST_DIR%"==""       set "OPT_ARGS=%OPT_ARGS% -DestinationDir "%DEST_DIR%""
if not "%COMP_LEVEL%"==""     set "OPT_ARGS=%OPT_ARGS% -CompressionLevel %COMP_LEVEL%"
if not "%LOG_PATH%"==""       set "OPT_ARGS=%OPT_ARGS% -LogPath "%LOG_PATH%""
if not "%LOG_SPLIT%"==""      set "OPT_ARGS=%OPT_ARGS% -LogSplit "%LOG_SPLIT%""
if not "%LOG_MODE%"==""       set "OPT_ARGS=%OPT_ARGS% -LogMode "%LOG_MODE%""
if not "%LOG_RETENTION%"==""  set "OPT_ARGS=%OPT_ARGS% -LogRetentionDays %LOG_RETENTION%"
if not "%SORT_BY%"==""        set "OPT_ARGS=%OPT_ARGS% -SortBy "%SORT_BY%""
if not "%FOLDER_SORT_BY%"=="" set "OPT_ARGS=%OPT_ARGS% -FolderSortBy "%FOLDER_SORT_BY%""
if not "%ARCHIVE_NAME%"==""   set "OPT_ARGS=%OPT_ARGS% -ArchiveName "%ARCHIVE_NAME%""
if not "%DATE_FORMAT%"==""    set "OPT_ARGS=%OPT_ARGS% -DateFormat "%DATE_FORMAT%""

powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -SourcePath "%SOURCE_PATH%" -FileFilter "%FILE_FILTER%" -ArchiveType "%ARCHIVE_TYPE%" %OPT_ARGS% %EXTRA_ARGS%

set "EXIT_CODE=%ERRORLEVEL%"
endlocal & exit /b %EXIT_CODE%
