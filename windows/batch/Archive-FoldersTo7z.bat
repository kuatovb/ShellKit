@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ============================================================================
REM Name:         Archive-FoldersTo7z.bat
REM Purpose:      BAT wrapper to invoke Archive-FoldersTo7z.ps1 from cmd.exe or
REM               Windows Task Scheduler.
REM OS:           Windows 10/11, Windows Server 2016+
REM Positional Parameters:
REM   %1  - SourcePath (Folder to archive) or --help/-h//?             [Required]
REM   %2  - DestinationDir (Target folder for archives)                [Optional]
REM Named Options (can appear anywhere after SourcePath):
REM   --name / --archive-name / -ArchiveName <value>
REM   --sort-by-date / --by-date / -SortByDate
REM   --sort-label / --sort-folder / -SortLabel <value>
REM   --date / --custom-date / -CustomDate <value>
REM   --date-format / -DateFormat <value>
REM   --date-hierarchy / --sort-layout / -DateHierarchy <value>
REM   --use-folder-date / -UseFolderDate
REM   --date-as-name / --date-name / -DateAsName
REM   --append-date / -AppendDate
REM   --subfolders / --each-subfolder / -EachSubfolder
REM   --folder-filter / --filter / -FolderFilter <value>
REM   --exclude / -Exclude <pattern1,pattern2>
REM   --contents-only / -ContentsOnly
REM   --format / --type / -ArchiveType <value>
REM   --level / --mx / -CompressionLevel <value>
REM   --log / -LogPath <value>
REM   --log-split / --log-period / -LogSplit <None|Day|Hour>
REM   --log-mode / -LogMode <Append|Overwrite>
REM   --log-overwrite / --log-clear
REM   --log-retention / --log-retention-days / -LogRetentionDays <N>
REM   --7z / -SevenZipPath <value>
REM   --force | --update | --whatif | --dry-run | --delete | --remove-source |
REM   --force-delete | --update-delete | --no-progress
REM Exit Codes:
REM   0    - Success (or --help / --whatif)
REM   1..6 - Error codes from Archive-FoldersTo7z.ps1
REM ============================================================================

set "SCRIPT_DIR=%~dp0"
set "PS_SCRIPT=%SCRIPT_DIR%..\powershell\Archive-FoldersTo7z.ps1"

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
set "ARCHIVE_NAME="
set "SORT_LABEL="
set "CUSTOM_DATE="
set "DATE_FORMAT="
set "DATE_HIERARCHY="
set "FOLDER_FILTER="
set "EXCLUDE_MASK="
set "ARCHIVE_TYPE="
set "COMP_LEVEL="
set "LOG_PATH="
set "LOG_SPLIT="
set "LOG_MODE="
set "LOG_RETENTION="
set "SEVENZIP_PATH="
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
if /I "%CUR_ARG%"=="--name"           goto :opt_name
if /I "%CUR_ARG%"=="--archive-name"   goto :opt_name
if /I "%CUR_ARG%"=="-ArchiveName"     goto :opt_name

if /I "%CUR_ARG%"=="--sort-label"     goto :opt_sort_label
if /I "%CUR_ARG%"=="--sort-folder"    goto :opt_sort_label
if /I "%CUR_ARG%"=="-SortLabel"       goto :opt_sort_label

if /I "%CUR_ARG%"=="--date"           goto :opt_custom_date
if /I "%CUR_ARG%"=="--custom-date"    goto :opt_custom_date
if /I "%CUR_ARG%"=="-CustomDate"      goto :opt_custom_date
if /I "%CUR_ARG%"=="--sort-date"      goto :opt_custom_date
if /I "%CUR_ARG%"=="-SortDate"        goto :opt_custom_date

if /I "%CUR_ARG%"=="--date-format"    goto :opt_date_format
if /I "%CUR_ARG%"=="-DateFormat"      goto :opt_date_format

if /I "%CUR_ARG%"=="--date-hierarchy" goto :opt_date_hierarchy
if /I "%CUR_ARG%"=="--sort-layout"    goto :opt_date_hierarchy
if /I "%CUR_ARG%"=="-DateHierarchy"   goto :opt_date_hierarchy

if /I "%CUR_ARG%"=="--folder-filter"  goto :opt_folder_filter
if /I "%CUR_ARG%"=="--filter"         goto :opt_folder_filter
if /I "%CUR_ARG%"=="-FolderFilter"    goto :opt_folder_filter

if /I "%CUR_ARG%"=="--exclude"        goto :opt_exclude
if /I "%CUR_ARG%"=="-Exclude"         goto :opt_exclude

if /I "%CUR_ARG%"=="--format"         goto :opt_format
if /I "%CUR_ARG%"=="--type"           goto :opt_format
if /I "%CUR_ARG%"=="-ArchiveType"     goto :opt_format

if /I "%CUR_ARG%"=="--level"          goto :opt_level
if /I "%CUR_ARG%"=="--mx"             goto :opt_level
if /I "%CUR_ARG%"=="-CompressionLevel" goto :opt_level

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

if /I "%CUR_ARG%"=="--7z"             goto :opt_7z
if /I "%CUR_ARG%"=="-SevenZipPath"    goto :opt_7z

if /I "%CUR_ARG%"=="--dest"           goto :opt_dest
if /I "%CUR_ARG%"=="-DestinationDir"  goto :opt_dest

REM Switch flags
set "IS_SWITCH=0"
if /I "%CUR_ARG%"=="--sort-by-date"   ( set "SWITCH_ARGS=!SWITCH_ARGS! -SortByDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--by-date"        ( set "SWITCH_ARGS=!SWITCH_ARGS! -SortByDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-SortByDate"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -SortByDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--use-folder-date" ( set "SWITCH_ARGS=!SWITCH_ARGS! -UseFolderDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-UseFolderDate"   ( set "SWITCH_ARGS=!SWITCH_ARGS! -UseFolderDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--date-as-name"   ( set "SWITCH_ARGS=!SWITCH_ARGS! -DateAsName" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--date-name"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -DateAsName" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-DateAsName"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -DateAsName" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--append-date"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -AppendDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-AppendDate"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -AppendDate" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--subfolders"     ( set "SWITCH_ARGS=!SWITCH_ARGS! -EachSubfolder" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--each-subfolder" ( set "SWITCH_ARGS=!SWITCH_ARGS! -EachSubfolder" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-EachSubfolder"   ( set "SWITCH_ARGS=!SWITCH_ARGS! -EachSubfolder" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--contents-only"  ( set "SWITCH_ARGS=!SWITCH_ARGS! -ContentsOnly" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-ContentsOnly"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -ContentsOnly" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--force"          ( set "SWITCH_ARGS=!SWITCH_ARGS! -Force" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-Force"           ( set "SWITCH_ARGS=!SWITCH_ARGS! -Force" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--update"         ( set "SWITCH_ARGS=!SWITCH_ARGS! -Update" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-Update"          ( set "SWITCH_ARGS=!SWITCH_ARGS! -Update" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--whatif"         ( set "SWITCH_ARGS=!SWITCH_ARGS! -WhatIf" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--dry-run"        ( set "SWITCH_ARGS=!SWITCH_ARGS! -WhatIf" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-WhatIf"          ( set "SWITCH_ARGS=!SWITCH_ARGS! -WhatIf" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--delete"         ( set "SWITCH_ARGS=!SWITCH_ARGS! -RemoveSource" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--remove-source"  ( set "SWITCH_ARGS=!SWITCH_ARGS! -RemoveSource" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-RemoveSource"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -RemoveSource" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-DeleteSource"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -RemoveSource" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--force-delete"   ( set "SWITCH_ARGS=!SWITCH_ARGS! -Force -RemoveSource" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--update-delete"  ( set "SWITCH_ARGS=!SWITCH_ARGS! -Update -RemoveSource" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--log-overwrite"  ( set "LOG_MODE=Overwrite" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--log-clear"      ( set "LOG_MODE=Overwrite" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="--no-progress"    ( set "SWITCH_ARGS=!SWITCH_ARGS! -NoProgress" & set "IS_SWITCH=1" )
if /I "%CUR_ARG%"=="-NoProgress"      ( set "SWITCH_ARGS=!SWITCH_ARGS! -NoProgress" & set "IS_SWITCH=1" )

if "!IS_SWITCH!"=="1" (
    shift
    goto :parse_loop
)

REM Positional argument slot
set /a POS_IDX+=1
if "!POS_IDX!"=="1" set "SOURCE_PATH=%~1"
if "!POS_IDX!"=="2" set "DEST_DIR=%~1"

shift
goto :parse_loop

:opt_name
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [custom archive name]. >&2
    endlocal & exit /b 6
)
set "ARCHIVE_NAME=%~2"
shift
shift
goto :parse_loop

:opt_sort_label
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [date or folder name]. >&2
    endlocal & exit /b 6
)
set "SORT_LABEL=%~2"
shift
shift
goto :parse_loop

:opt_custom_date
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [e.g. 2026-11-20]. >&2
    endlocal & exit /b 6
)
set "CUSTOM_DATE=%~2"
shift
shift
goto :parse_loop

:opt_date_format
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [e.g. yyyy-MM-dd, dd-MM-yyyy]. >&2
    endlocal & exit /b 6
)
set "DATE_FORMAT=%~2"
shift
shift
goto :parse_loop

:opt_date_hierarchy
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [Flat, Year, Month, YearMonth, YearMonthDay]. >&2
    endlocal & exit /b 6
)
set "DATE_HIERARCHY=%~2"
shift
shift
goto :parse_loop

:opt_folder_filter
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [wildcard mask, e.g. site_*]. >&2
    endlocal & exit /b 6
)
set "FOLDER_FILTER=%~2"
shift
shift
goto :parse_loop

:opt_exclude
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [patterns separated by comma, e.g. node_modules,*.tmp]. >&2
    endlocal & exit /b 6
)
set "EXCLUDE_MASK=%~2"
shift
shift
goto :parse_loop

:opt_format
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [7z, zip, gzip, bzip2, xz, tar, wim]. >&2
    endlocal & exit /b 6
)
set "ARCHIVE_TYPE=%~2"
shift
shift
goto :parse_loop

:opt_level
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [compression level]. >&2
    endlocal & exit /b 6
)
set "COMP_LEVEL=%~2"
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

:opt_7z
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [path to 7z.exe]. >&2
    endlocal & exit /b 6
)
set "SEVENZIP_PATH=%~2"
shift
shift
goto :parse_loop

:opt_dest
if ""%2""=="""" (
    echo [ERROR] Option %CUR_ARG% requires a value [destination directory]. >&2
    endlocal & exit /b 6
)
set "DEST_DIR=%~2"
shift
shift
goto :parse_loop

:show_help
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -Help
endlocal & exit /b 0

:parse_done
if "%SOURCE_PATH%"=="" (
    echo [ERROR] Missing required SourcePath argument. Use --help for usage. >&2
    endlocal & exit /b 2
)

set "OPT_ARGS="
if not "%DEST_DIR%"==""       set "OPT_ARGS=!OPT_ARGS! -DestinationDir "%DEST_DIR%""
if not "%ARCHIVE_NAME%"==""   set "OPT_ARGS=!OPT_ARGS! -ArchiveName "%ARCHIVE_NAME%""
if not "%SORT_LABEL%"==""     set "OPT_ARGS=!OPT_ARGS! -SortLabel "%SORT_LABEL%""
if not "%CUSTOM_DATE%"==""    set "OPT_ARGS=!OPT_ARGS! -CustomDate "%CUSTOM_DATE%""
if not "%DATE_FORMAT%"==""    set "OPT_ARGS=!OPT_ARGS! -DateFormat "%DATE_FORMAT%""
if not "%DATE_HIERARCHY%"=="" set "OPT_ARGS=!OPT_ARGS! -DateHierarchy "%DATE_HIERARCHY%""
if not "%FOLDER_FILTER%"==""  set "OPT_ARGS=!OPT_ARGS! -FolderFilter "%FOLDER_FILTER%""
if not "%EXCLUDE_MASK%"==""   set "OPT_ARGS=!OPT_ARGS! -Exclude "%EXCLUDE_MASK%""
if not "%ARCHIVE_TYPE%"==""   set "OPT_ARGS=!OPT_ARGS! -ArchiveType "%ARCHIVE_TYPE%""
if not "%COMP_LEVEL%"==""     set "OPT_ARGS=!OPT_ARGS! -CompressionLevel %COMP_LEVEL%"
if not "%LOG_PATH%"==""       set "OPT_ARGS=!OPT_ARGS! -LogPath "%LOG_PATH%""
if not "%LOG_SPLIT%"==""      set "OPT_ARGS=!OPT_ARGS! -LogSplit "%LOG_SPLIT%""
if not "%LOG_MODE%"==""       set "OPT_ARGS=!OPT_ARGS! -LogMode "%LOG_MODE%""
if not "%LOG_RETENTION%"==""  set "OPT_ARGS=!OPT_ARGS! -LogRetentionDays %LOG_RETENTION%"
if not "%SEVENZIP_PATH%"==""  set "OPT_ARGS=!OPT_ARGS! -SevenZipPath "%SEVENZIP_PATH%""

powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%PS_SCRIPT%" -SourcePath "%SOURCE_PATH%" !OPT_ARGS! !SWITCH_ARGS!

set "EXIT_CODE=%ERRORLEVEL%"
endlocal & exit /b %EXIT_CODE%
