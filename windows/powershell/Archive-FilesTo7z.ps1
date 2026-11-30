#Requires -Version 5.1
<#
.SYNOPSIS
    Архивирует файлы любого типа в архив выбранного формата (7z, zip, gzip, bzip2, xz, tar, wim) с поддержкой сортировки по дате изменения файла (-SortBy), раскладки по подпапкам внутри архива (-FolderSortBy), дополнительного имени (-ArchiveName) и настройки формата даты (-DateFormat).

.DESCRIPTION
    Название:           Archive-FilesTo7z.ps1
    Назначение:         Создание архива (или набора архивов) для одного файла или набора файлов по фильтру (-FileFilter).
                        По умолчанию создаёт один архив с именем текущей даты (dd-MM-yyyy.<ext>, например 26-11-2026.7z).
                        Поддерживает:
                          - сортировку/разделение файлов по отдельным архивам на основе даты изменения файла (LastWriteTime):
                            None (по умолчанию), Day, Month, Year;
                          - раскладку файлов по подпапкам внутри архива на основе LastWriteTime (-FolderSortBy):
                            None (по умолчанию), Day, Month, Year, MonthDay, YearMonth, YearMonthDay;
                          - добавление пользовательского имени (префикса) в имя архива (-ArchiveName);
                          - настройку формата даты в имени архива (-DateFormat);
                          - выбор формата архива (-ArchiveType) и проверку допустимой степени сжатия (-CompressionLevel)
                            с подсказками [ПОДСКАЗКА];
                          - безопасное чтение заблокированных файлов, проверку целостности (7z t), защиту от перезаписи,
                            удаление исходных файлов после проверки (-RemoveSource), консольную анимацию с прогрессом
                            в процентах и счётчиком файлов (-NoProgress для отключения), гибкое логирование
                            (-LogPath, -LogSplit None|Day|Hour, -LogMode Append|Overwrite, -LogRetentionDays) и вывод справки (-Help).
    Поддерживаемая ОС:  Windows 10 / 11, Windows Server 2016 / 2019 / 2022 / 2025
                        (Windows PowerShell 5.1 и PowerShell 7+).
    Требования:         Установленный архиватор 7-Zip (7z.exe).

    Коды завершения:
      0 — Успешное выполнение (или вывод справки -Help / режим -WhatIf).
      1 — Ошибка чтения, создания или проверки целостности архива.
      2 — Исходный путь не указан / не найден или нет файлов, подходящих под -FileFilter.
      3 — Не найден исполняемый файл 7z.exe.
      4 — Целевой архив (или один из целевых архивов) уже существует, а ключи -Force или -Update не указаны.
      5 — Другой экземпляр скрипта уже выполняется (блокировка мьютекса).
      6 — Недопустимое значение параметра (-ArchiveType, -CompressionLevel, -SortBy, -FolderSortBy, -ArchiveName, -DateFormat)
          или коллизия имён архивов при выбранном сочетании -SortBy и -DateFormat.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FilesTo7z.ps1" -Help

    Выводит подробную справку по использованию скрипта, режимам сортировки, форматам архивов и степеням сжатия в консоль.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FilesTo7z.ps1" -SourcePath "C:\Data\Exports" -FileFilter "xml" -DestinationDir "C:\Backups"

    Архивирует все .xml файлы как есть в один архив C:\Backups\26-11-2026.7z с максимальным сжатием по умолчанию (-mx=9).

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FilesTo7z.ps1" -SourcePath "C:\Data\Exports" -FileFilter "xml" -DestinationDir "C:\Backups" -SortBy Month -FolderSortBy Day -ArchiveName "exports" -DateFormat "yyyy-MM"

    Группирует файлы по месяцам их даты изменения в отдельные архивы (exports_2026-10.7z, exports_2026-11.7z),
    а внутри каждого архива раскладывает файлы по подпапкам дней (2026-11-24\, 2026-11-25\).

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FilesTo7z.ps1" -SourcePath "C:\Logs" -FileFilter "*.log" -DestinationDir "C:\Backups" -SortBy Year -FolderSortBy MonthDay -ArchiveName "logs"

    Создаёт годовые архивы (logs_2025.7z, logs_2026.7z) с вложенной структурой месяц\день (11\25\app.log) внутри.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $false, HelpMessage = 'Вывести подробную справку по использованию скрипта в консоль.')]
    [Alias('h', '?', 'Usage')]
    [switch]$Help,

    [Parameter(Mandatory = $false, HelpMessage = 'Путь к файлу или каталогу с файлами.')]
    [string]$SourcePath,

    [Parameter(Mandatory = $false, HelpMessage = 'Тип (расширение) или маска архивируемых файлов (например: xml, .log, *.csv, *). По умолчанию: *.')]
    [Alias('FileType', 'Extension', 'Filter')]
    [string]$FileFilter = '*',

    [Parameter(Mandatory = $false, HelpMessage = 'Формат создаваемого архива: 7z, zip, gzip (gz), bzip2 (bz2), xz, tar, wim. По умолчанию: 7z.')]
    [Alias('ArchiveFormat', 'Format', 'Type')]
    [string]$ArchiveType = '7z',

    [Parameter(Mandatory = $false, HelpMessage = 'Степень сжатия (зависит от формата архива; по умолчанию максимальная — 9, для tar/wim — 0).')]
    [Alias('Mx', 'Level')]
    [object]$CompressionLevel = $null,

    [Parameter(Mandatory = $false, HelpMessage = 'Целевой каталог для сохранения архива.')]
    [string]$DestinationDir,

    [Parameter(Mandatory = $false, HelpMessage = 'Сортировка файлов по отдельным архивам на основе даты изменения файла (LastWriteTime): None (по умолчанию), Day, Month, Year.')]
    [Alias('GroupBy', 'SplitBy')]
    [string]$SortBy = 'None',

    [Parameter(Mandatory = $false, HelpMessage = 'Сортировка файлов по подпапкам внутри архива на основе даты изменения файла (LastWriteTime): None (по умолчанию), Day, Month, Year, MonthDay, YearMonth, YearMonthDay.')]
    [Alias('SortInsideBy', 'ArchiveFolders', 'SubfolderBy')]
    [string]$FolderSortBy = 'None',

    [Parameter(Mandatory = $false, HelpMessage = 'Дополнительное имя (префикс), добавляемое в название архива (например: exports -> exports_26-11-2026.7z).')]
    [Alias('NamePrefix', 'Prefix', 'CustomName')]
    [string]$ArchiveName,

    [Parameter(Mandatory = $false, HelpMessage = 'Пользовательский формат даты в имени архива (например: yyyy-MM-dd, yyyyMMdd, yyyy-MM, dd.MM.yyyy). По умолчанию зависит от -SortBy.')]
    [Alias('DatePattern')]
    [string]$DateFormat,

    [Parameter(Mandatory = $false, HelpMessage = 'Путь к исполняемому файлу 7z.exe.')]
    [string]$SevenZipPath,

    [Parameter(Mandatory = $false, HelpMessage = 'Путь к лог-файлу.')]
    [string]$LogPath,

    [Parameter(Mandatory = $false, HelpMessage = 'Разделение логов по времени: None (по умолчанию — один файл), Day (по дням: name_yyyy-MM-dd.log), Hour (по часам: name_yyyy-MM-dd_HH.log).')]
    [Alias('LogPeriod', 'LogInterval', 'LogRotation')]
    [string]$LogSplit = 'None',

    [Parameter(Mandatory = $false, HelpMessage = 'Режим записи в лог при запуске: Append (по умолчанию — дописывать) или Overwrite (очистить и записать заново).')]
    [Alias('LogWriteMode')]
    [string]$LogMode = 'Append',

    [Parameter(Mandatory = $false, HelpMessage = 'Удалять старые лог-файлы этой задачи старше N дней (0 или не задано — не удалять).')]
    [Alias('LogMaxAgeDays', 'LogKeepDays', 'KeepLogDays')]
    [object]$LogRetentionDays = $null,

    [Parameter(Mandatory = $false, HelpMessage = 'Перезаписать существующий архив (с созданием резервной копии _prev_).')]
    [switch]$Force,

    [Parameter(Mandatory = $false, HelpMessage = 'Атомарно дополнить/обновить существующий архив.')]
    [switch]$Update,

    [Parameter(Mandatory = $false, HelpMessage = 'Удалить исходные файлы после успешного создания и проверки целостности архива. По умолчанию файлы НЕ удаляются.')]
    [Alias('DeleteSource', 'DeleteAfterArchive', 'Move')]
    [switch]$RemoveSource,

    [Parameter(Mandatory = $false, HelpMessage = 'Количество попыток чтения заблокированного файла.')]
    [ValidateRange(1, 20)]
    [int]$RetryCount = 3,

    [Parameter(Mandatory = $false, HelpMessage = 'Задержка между попытками чтения в миллисекундах.')]
    [ValidateRange(100, 10000)]
    [int]$RetryDelayMs = 500,

    [Parameter(Mandatory = $false, HelpMessage = 'Отключить консольную анимацию, счётчик файлов и шкалу прогресса в процентах.')]
    [switch]$NoProgress
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:MaxLogSizeBytes = 5 * 1024 * 1024
$script:InvariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
$script:ResolvedLogPath = $null
$script:ResolvedLogSplit = 'None'
$script:ResolvedLogMode = 'Append'
$script:EffectiveLogRetentionDays = 0
$script:ProgressState = @{
    Enabled                = $true
    IsInteractive          = $false
    SpinnerFrames          = @('|', '/', '-', '\')
    SpinnerIndex           = 0
    LastRenderedLength     = 0
    HasActiveInlineLine    = $false
    ThrottleMs             = 85
    Stopwatch              = [System.Diagnostics.Stopwatch]::StartNew()
    LastRenderMs           = -1000L
    LastNonInteractiveStep = -1
    LastNonInteractiveKey  = ''
}

# Спецификация форматов архивов и допустимых для них степеней сжатия в 7-Zip
$script:ArchiveFormatSpecs = [ordered]@{
    '7z' = @{
        SevenZipType = '7z'
        Extension    = '7z'
        AllowedLevels = @(0, 1, 3, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $false
        Description  = 'Архив 7-Zip (LZMA2), высокая степень сжатия'
        LevelNames   = @{
            0 = 'Без сжатия (Copy)'
            1 = 'Скоростное (Fastest)'
            3 = 'Быстрое (Fast)'
            5 = 'Нормальное (Normal)'
            7 = 'Максимальное (Maximum)'
            9 = 'Ультра — самое сильное сжатие (Ultra, по умолчанию)'
        }
    }
    'zip' = @{
        SevenZipType = 'zip'
        Extension    = 'zip'
        AllowedLevels = @(0, 1, 3, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $false
        Description  = 'Архив ZIP (Deflate), максимальная совместимость с ОС'
        LevelNames   = @{
            0 = 'Без сжатия (Copy)'
            1 = 'Скоростное (Fastest)'
            3 = 'Быстрое (Fast)'
            5 = 'Нормальное (Normal)'
            7 = 'Максимальное (Maximum)'
            9 = 'Ультра — самое сильное сжатие (Ultra, по умолчанию)'
        }
    }
    'gzip' = @{
        SevenZipType = 'gzip'
        Extension    = 'gz'
        AllowedLevels = @(1, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $true
        Description  = 'Сжатый архив GZip (Deflate; не поддерживает уровень 0 без сжатия и уровень 3)'
        LevelNames   = @{
            1 = 'Скоростное (Fastest)'
            5 = 'Нормальное (Normal)'
            7 = 'Максимальное (Maximum)'
            9 = 'Ультра — самое сильное сжатие (Ultra, по умолчанию)'
        }
    }
    'bzip2' = @{
        SevenZipType = 'bzip2'
        Extension    = 'bz2'
        AllowedLevels = @(1, 3, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $true
        Description  = 'Сжатый архив BZip2 (не поддерживает уровень 0 без сжатия)'
        LevelNames   = @{
            1 = 'Скоростное (Fastest)'
            3 = 'Быстрое (Fast)'
            5 = 'Нормальное (Normal)'
            7 = 'Максимальное (Maximum)'
            9 = 'Ультра — самое сильное сжатие (Ultra, по умолчанию)'
        }
    }
    'xz' = @{
        SevenZipType = 'xz'
        Extension    = 'xz'
        AllowedLevels = @(0, 1, 3, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $true
        Description  = 'Сжатый архив XZ (LZMA2)'
        LevelNames   = @{
            0 = 'Без сжатия (Copy)'
            1 = 'Скоростное (Fastest)'
            3 = 'Быстрое (Fast)'
            5 = 'Нормальное (Normal)'
            7 = 'Максимальное (Maximum)'
            9 = 'Ультра — самое сильное сжатие (Ultra, по умолчанию)'
        }
    }
    'tar' = @{
        SevenZipType = 'tar'
        Extension    = 'tar'
        AllowedLevels = @(0)
        DefaultLevel = 0
        SingleStream = $false
        Description  = 'Контейнер TAR без сжатия (поддерживается только уровень 0)'
        LevelNames   = @{
            0 = 'Без сжатия — упаковка в контейнер (Copy, по умолчанию)'
        }
    }
    'wim' = @{
        SevenZipType = 'wim'
        Extension    = 'wim'
        AllowedLevels = @(0)
        DefaultLevel = 0
        SingleStream = $false
        Description  = 'Образ Windows Imaging (WIM) без сжатия в 7-Zip (поддерживается только уровень 0)'
        LevelNames   = @{
            0 = 'Без сжатия — упаковка в контейнер (Copy, по умолчанию)'
        }
    }
}

function Show-ConsoleHelp {
    $helpText = @"
================================================================================
 СПРАВКА: Archive-FilesTo7z.ps1 — Архивация и сортировка файлов по дате
================================================================================

НАЗНАЧЕНИЕ:
  Архивирует указанный файл или файлы выбранного типа из каталога в архив
  выбранного формата (по умолчанию 7z со сжатием 9 — Ultra).
  По умолчанию складывает все файлы «как есть» в один архив за текущую дату
  (например: 26-11-2026.7z).
  При указании -SortBy группирует файлы по дате изменения (LastWriteTime) в
  отдельные архивы (по дням, месяцам или годам). При указании -FolderSortBy
  раскладывает файлы по подпапкам внутри архива. Также поддерживает добавление
  пользовательского имени (-ArchiveName) и настройку формата даты (-DateFormat).

СИНТАКСИС (PowerShell):
  .\Archive-FilesTo7z.ps1 -SourcePath <путь> [-FileFilter <тип/маска>]
      [-ArchiveType <формат>] [-CompressionLevel <уровень>]
      [-DestinationDir <папка>] [-SortBy <None|Day|Month|Year>]
      [-FolderSortBy <None|Day|Month|Year|MonthDay|YearMonth|YearMonthDay>]
      [-ArchiveName <префикс>] [-DateFormat <формат>]
      [-RemoveSource] [-Update | -Force]
      [-LogPath <путь>] [-LogSplit <None|Day|Hour>] [-LogMode <Append|Overwrite>]
      [-LogRetentionDays <N>] [-NoProgress] [-WhatIf]

  .\Archive-FilesTo7z.ps1 -Help

СИНТАКСИС (BAT / CMD):
  Archive-FilesTo7z.bat "SourcePath" ["DestinationDir"] ["FileFilter"]
      [--sort <none|day|month|year>] [--folder-sort <режим>]
      [--name <префикс>] [--date-format <формат>]
      [--log <путь>] [--log-split <none|day|hour>]
      [--log-mode <append|overwrite> | --log-overwrite] [--log-retention <N>]
      [--no-progress] [--force|--update|--whatif|--delete]

  Archive-FilesTo7z.bat "SourcePath" ["DestinationDir"] ["FileFilter"] [CompressionLevel] [Mode] ["LogPath"] ["ArchiveType"] [--delete] [SortBy] [ArchiveName] [DateFormat] [FolderSortBy]
  Archive-FilesTo7z.bat --help

ОСНОВНЫЕ ПАРАМЕТРЫ:
  -Help (-h)                 Показать эту справку и выйти.
  -SourcePath                Путь к файлу или папке с файлами (обязательный для архивации).
  -FileFilter (-Filter)      Тип (расширение) или маска входных файлов: "xml", ".log", "*.json", "*".
                             По умолчанию: "*" (все файлы).
  -ArchiveType (-Format)     Тип создаваемого архива. По умолчанию: "7z".
  -CompressionLevel (-Mx)    Степень сжатия (зависит от выбранного типа архива).
                             По умолчанию: 9 (самое сильное сжатие), для tar/wim — 0.
  -DestinationDir            Папка для сохранения архивов (по умолчанию — папка источника).
  -SortBy (-GroupBy)         Сортировка файлов по отдельным архивам по дате изменения (LastWriteTime):
                               None  — как есть, один архив за сегодня (по умолчанию, dd-MM-yyyy)
                               Day   — отдельный архив на каждый день (по умолчанию dd-MM-yyyy)
                               Month — отдельный архив на каждый месяц (по умолчанию MM-yyyy)
                               Year  — отдельный архив на каждый год (по умолчанию yyyy)
  -FolderSortBy              Сортировка файлов по подпапкам внутри архива по LastWriteTime:
  (-ArchiveFolders)            None         — без подпапок, в корень архива (по умолчанию)
                               Day          — yyyy-MM-dd\файл (напр. 2026-11-25\a.xml)
                               Month        — yyyy-MM\файл (напр. 2026-11\a.xml)
                               Year         — yyyy\файл (напр. 2026\a.xml)
                               MonthDay     — MM\dd\файл (напр. 11\25\a.xml)
                               YearMonth    — yyyy\MM\файл (напр. 2026\11\a.xml)
                               YearMonthDay — yyyy\MM\dd\файл (напр. 2026\11\25\a.xml)
  -ArchiveName (-Prefix)     Дополнительное имя (префикс) архива:
                               "exports" -> exports_26-11-2026.7z (или exports_2026-11.7z).
  -DateFormat (-DatePattern) Пользовательский .NET-формат даты в имени архива:
                               "yyyy-MM-dd", "yyyyMMdd", "dd.MM.yyyy", "yyyy-MM", "yyyy" и др.
  -RemoveSource              Удалить исходные файлы после успешного создания и проверки архива
                             (алиасы: -DeleteSource, -DeleteAfterArchive). По умолчанию: файлы НЕ удаляются.
  -Update                    Безопасно дополнить/обновить существующий архив новыми файлами.
  -Force                     Пересоздать существующий архив (старый сохранится в *_prev_HHmmss.<ext>).
  -LogPath                   Путь к лог-файлу (UTF-8, авторотация по размеру при 5 МБ).
  -LogSplit (-LogPeriod)     Деление логов по времени:
                               None — один файл (по умолчанию, как указано в -LogPath)
                               Day  — отдельный файл на день (name_yyyy-MM-dd.log)
                               Hour — отдельный файл на час (name_yyyy-MM-dd_HH.log)
  -LogMode (-LogWriteMode)   Режим записи в лог при запуске:
                               Append    — дописывать в существующий файл (по умолчанию)
                               Overwrite — очистить файл лога и записать с нуля
  -LogRetentionDays          Удалять старые лог-файлы этой задачи старше N дней
  (-LogKeepDays)             (0 или не указано — автоудаление выключено, по умолчанию).
  -NoProgress                Отключить консольную анимацию, счётчик файлов и шкалу прогресса.
  -WhatIf                    Режим предварительного просмотра (Dry Run) без записи на диск.

ПОДДЕРЖИВАЕМЫЕ ТИПЫ АРХИВОВ И ДОПУСТИМЫЕ СТЕПЕНИ СЖАТИЯ:
  +-------------+------------+-------------------------+--------------+
  | Тип архива  | Расширение | Допустимые уровни (-Mx) | По умолчанию |
  +-------------+------------+-------------------------+--------------+
  | 7z          | .7z        | 0, 1, 3, 5, 7, 9        | 9 (Ultra)    |
  | zip         | .zip       | 0, 1, 3, 5, 7, 9        | 9 (Ultra)    |
  | gzip (gz)   | .gz        | 1, 5, 7, 9              | 9 (Ultra)    |
  | bzip2 (bz2) | .bz2       | 1, 3, 5, 7, 9           | 9 (Ultra)    |
  | xz          | .xz        | 0, 1, 3, 5, 7, 9        | 9 (Ultra)    |
  | tar         | .tar       | только 0 (без сжатия)   | 0 (Copy)     |
  | wim         | .wim       | только 0 (без сжатия)   | 0 (Copy)     |
  +-------------+------------+-------------------------+--------------+
  Расшифровка уровней:
    0 = Без сжатия (Copy), 1 = Скоростное (Fastest), 3 = Быстрое (Fast),
    5 = Нормальное (Normal), 7 = Максимальное (Maximum), 9 = Ультра (Ultra).

КОДЫ ВОЗВРАТА:
  0 — Успех (или -Help / -WhatIf)
  1 — Ошибка чтения файла, упаковки или проверки целостности архива
  2 — Не указан или не найден -SourcePath, либо нет файлов под -FileFilter
  3 — Не найден архиватор 7z.exe
  4 — Целевой архив (или один из архивов) уже существует (нужен -Update или -Force)
  5 — Параллельный запуск заблокирован мьютексом
  6 — Недопустимый параметр (-ArchiveType, -CompressionLevel, -SortBy, -FolderSortBy,
      -ArchiveName, -DateFormat) или коллизия имён архивов

ПРИМЕРЫ ЗАПУСКА:
  1) Обычная архивация всех XML-файлов как есть (9 — Ultra по умолчанию):
     .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -FileFilter "xml" -DestinationDir "C:\Backups"

  2) Сортировка по месяцам в отдельные архивы + подпапки по дням внутри + имя и формат даты:
     .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -FileFilter "xml" -DestinationDir "C:\Backups" -SortBy Month -FolderSortBy Day -ArchiveName "exports" -DateFormat "yyyy-MM"

  3) Годовые архивы с вложенными папками месяц\день внутри:
     .\Archive-FilesTo7z.ps1 -SourcePath "C:\Logs" -FileFilter "*.log" -DestinationDir "C:\Backups" -SortBy Year -FolderSortBy MonthDay -ArchiveName "logs"

  4) Один архив за текущую дату с подпапками по месяцам внутри и форматом даты yyyy-MM-dd:
     .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -DestinationDir "C:\Backups" -FolderSortBy Month -DateFormat "yyyy-MM-dd"

  5) Архивация по дням с последующим удалением оригиналов (-RemoveSource):
     .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -FileFilter "xml" -DestinationDir "C:\Backups" -SortBy Day -RemoveSource
================================================================================
"@
    Write-Output $helpText
}

function Resolve-LogSplitMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputMode
    )

    if ([string]::IsNullOrWhiteSpace($InputMode)) {
        return 'None'
    }

    switch ($InputMode.Trim().ToLowerInvariant()) {
        'none'   { return 'None' }
        'off'    { return 'None' }
        'single' { return 'None' }
        'day'    { return 'Day' }
        'daily'  { return 'Day' }
        'd'      { return 'Day' }
        'hour'   { return 'Hour' }
        'hourly' { return 'Hour' }
        'h'      { return 'Hour' }
        default  { return $null }
    }
}

function Resolve-LogWriteMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputMode
    )

    if ([string]::IsNullOrWhiteSpace($InputMode)) {
        return 'Append'
    }

    switch ($InputMode.Trim().ToLowerInvariant()) {
        'append'    { return 'Append' }
        'add'       { return 'Append' }
        'a'         { return 'Append' }
        'overwrite' { return 'Overwrite' }
        'truncate'  { return 'Overwrite' }
        'clear'     { return 'Overwrite' }
        'reset'     { return 'Overwrite' }
        'new'       { return 'Overwrite' }
        'rewrite'   { return 'Overwrite' }
        'w'         { return 'Overwrite' }
        default     { return $null }
    }
}

function Get-ActiveLogFilePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseLogPath,

        [Parameter(Mandatory = $true)]
        [string]$SplitMode,

        [Parameter(Mandatory = $true)]
        [datetime]$Timestamp
    )

    if ($SplitMode -eq 'None') {
        return $BaseLogPath
    }

    $logDir = [System.IO.Path]::GetDirectoryName($BaseLogPath)
    $nameNoExt = [System.IO.Path]::GetFileNameWithoutExtension($BaseLogPath)
    $ext = [System.IO.Path]::GetExtension($BaseLogPath)

    $suffix = switch ($SplitMode) {
        'Day'   { $Timestamp.ToString('yyyy-MM-dd', $script:InvariantCulture) }
        'Hour'  { $Timestamp.ToString('yyyy-MM-dd_HH', $script:InvariantCulture) }
        default { '' }
    }

    $splitFileName = '{0}_{1}{2}' -f $nameNoExt, $suffix, $ext
    if ([string]::IsNullOrWhiteSpace($logDir)) {
        return $splitFileName
    }
    return (Join-Path -Path $logDir -ChildPath $splitFileName)
}

function Invoke-LogRetentionCleanup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseLogPath,

        [Parameter(Mandatory = $true)]
        [string]$ActiveLogPath,

        [Parameter(Mandatory = $true)]
        [int]$RetentionDays
    )

    if ($RetentionDays -le 0) {
        return
    }

    $logDir = [System.IO.Path]::GetDirectoryName($BaseLogPath)
    if ([string]::IsNullOrWhiteSpace($logDir) -or -not (Test-Path -LiteralPath $logDir -PathType Container)) {
        return
    }

    $baseNameNoExt = [System.IO.Path]::GetFileNameWithoutExtension($BaseLogPath)
    $baseExt = [System.IO.Path]::GetExtension($BaseLogPath)
    $escapedBase = [regex]::Escape($baseNameNoExt)
    $escapedExt = [regex]::Escape($baseExt)

    # Строгий шаблон: только лог-файлы с тем же базовым именем (дневные, часовые и .old)
    $splitPattern = '^{0}_\d{{4}}-\d{{2}}-\d{{2}}(_\d{{2}})?{1}(\.old)?$' -f $escapedBase, $escapedExt
    $oldSinglePattern = '^{0}{1}\.old$' -f $escapedBase, $escapedExt

    $cutoffDate = (Get-Date).AddDays(-$RetentionDays)
    $activeNorm = [System.IO.Path]::GetFullPath($ActiveLogPath)

    $deletedCount = 0
    $errorCount = 0

    $candidateFiles = @(Get-ChildItem -LiteralPath $logDir -File -Force -ErrorAction SilentlyContinue)
    foreach ($fileItem in $candidateFiles) {
        if ($fileItem.FullName.Equals($activeNorm, [System.StringComparison]::OrdinalIgnoreCase)) {
            continue
        }

        $matchesManagedLog = ($fileItem.Name -imatch $splitPattern) -or ($fileItem.Name -imatch $oldSinglePattern)
        if (-not $matchesManagedLog) {
            continue
        }

        if ($fileItem.LastWriteTime -lt $cutoffDate) {
            if ($WhatIfPreference) {
                Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): был бы удалён устаревший лог-файл "{0}" (старше {1} дн.).' -f $fileItem.FullName, $RetentionDays)
            }
            else {
                try {
                    Remove-Item -LiteralPath $fileItem.FullName -Force -Confirm:$false
                    $deletedCount++
                    Write-Log -Level 'DEBUG' -Message ('Удалён устаревший лог-файл: "{0}"' -f $fileItem.FullName)
                }
                catch {
                    $errorCount++
                    Write-Log -Level 'WARNING' -Message ('Не удалось удалить устаревший лог-файл "{0}": {1}' -f $fileItem.FullName, $_.Exception.Message)
                }
            }
        }
    }

    if (-not $WhatIfPreference -and ($deletedCount -gt 0 -or $errorCount -gt 0)) {
        Write-Log -Level 'INFO' -Message ('Очистка старых лог-файлов (старше {0} дн.): удалено — {1}, ошибок — {2}.' -f $RetentionDays, $deletedCount, $errorCount)
    }
}

function Initialize-FileLogging {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [bool]$LogOptionsExplicitlyUsed
    )

    if ([string]::IsNullOrWhiteSpace($script:ResolvedLogPath)) {
        if ($LogOptionsExplicitlyUsed) {
            Write-Log -Level 'WARNING' -Message 'Указаны параметры управления логами (-LogSplit / -LogMode / -LogRetentionDays), но параметр -LogPath не задан. Запись в файл не выполняется.'
        }
        return
    }

    $initialActivePath = Get-ActiveLogFilePath -BaseLogPath $script:ResolvedLogPath -SplitMode $script:ResolvedLogSplit -Timestamp (Get-Date)

    if (-not $WhatIfPreference -and $script:ResolvedLogMode -eq 'Overwrite') {
        try {
            $logDir = Split-Path -Path $initialActivePath -Parent
            if (-not [string]::IsNullOrWhiteSpace($logDir) -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
                $null = New-Item -Path $logDir -ItemType Directory -Force -Confirm:$false
            }
            if (Test-Path -LiteralPath $initialActivePath -PathType Leaf) {
                try {
                    Remove-Item -LiteralPath $initialActivePath -Force -Confirm:$false
                }
                catch {
                    Clear-Content -LiteralPath $initialActivePath -Force -Confirm:$false
                }
            }
        }
        catch {
            [Console]::Error.WriteLine(('Не удалось очистить лог-файл "{0}" в режиме -LogMode Overwrite: {1}' -f $initialActivePath, $_.Exception.Message))
        }
    }

    if ($script:EffectiveLogRetentionDays -gt 0) {
        Invoke-LogRetentionCleanup -BaseLogPath $script:ResolvedLogPath -ActiveLogPath $initialActivePath -RetentionDays $script:EffectiveLogRetentionDays
    }
}

function Initialize-ConsoleProgress {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [bool]$DisableProgress
    )

    $script:ProgressState.Enabled = -not $DisableProgress
    $script:ProgressState.IsInteractive = $false
    $script:ProgressState.HasActiveInlineLine = $false
    $script:ProgressState.LastRenderedLength = 0
    $script:ProgressState.LastRenderMs = -1000L
    $script:ProgressState.LastNonInteractiveStep = -1
    $script:ProgressState.LastNonInteractiveKey = ''

    if (-not $script:ProgressState.Enabled) {
        return
    }

    try {
        if (-not [Console]::IsErrorRedirected) {
            $winWidth = [Console]::WindowWidth
            if ($winWidth -gt 0) {
                $script:ProgressState.IsInteractive = $true
            }
        }
    }
    catch {
        $script:ProgressState.IsInteractive = $false
    }
}

function Get-SafeConsoleWidth {
    [CmdletBinding()]
    param()

    try {
        $w = [Console]::WindowWidth
        if ($w -ge 40) {
            return $w
        }
    }
    catch {
        # Fallback for redirected or headless hosts
    }
    return 100
}

function Format-ProgressBarAscii {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$Percent,

        [Parameter(Mandatory = $false)]
        [int]$Width = 20
    )

    $clamped = [Math]::Max(0, [Math]::Min(100, $Percent))
    $filled = [int][Math]::Round(($clamped / 100.0) * $Width)
    if ($filled -gt $Width) { $filled = $Width }
    $empty = $Width - $filled
    return ('[{0}{1}]' -f ('#' * $filled), ('-' * $empty))
}

function Format-TruncatedProgressLine {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Text,

        [Parameter(Mandatory = $true)]
        [int]$MaxLength
    )

    if ($MaxLength -lt 10 -or $Text.Length -le $MaxLength) {
        return $Text
    }
    return ($Text.Substring(0, $MaxLength - 3) + '...')
}

function Clear-ConsoleProgress {
    [CmdletBinding()]
    param()

    if (-not $script:ProgressState.HasActiveInlineLine) {
        return
    }

    if ($script:ProgressState.IsInteractive) {
        try {
            $clearLen = [Math]::Max(1, $script:ProgressState.LastRenderedLength)
            [Console]::Error.Write(("`r" + (' ' * $clearLen) + "`r"))
        }
        catch {
            # Игнорируем ошибку консоли при завершении
        }
    }

    $script:ProgressState.HasActiveInlineLine = $false
    $script:ProgressState.LastRenderedLength = 0
}

function Write-ConsoleProgress {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Stage,

        [Parameter(Mandatory = $true)]
        [int]$Processed,

        [Parameter(Mandatory = $false)]
        [int]$Total = -1,

        [Parameter(Mandatory = $false)]
        [int]$Percent = -1,

        [Parameter(Mandatory = $false)]
        [string]$Detail = '',

        [Parameter(Mandatory = $false)]
        [string]$ExtraCounter = '',

        [Parameter(Mandatory = $false)]
        [switch]$ForceRender
    )

    if (-not $script:ProgressState.Enabled) {
        return
    }

    $effectivePct = $Percent
    if ($effectivePct -lt 0 -and $Total -gt 0) {
        $effectivePct = [int][Math]::Floor(($Processed * 100.0) / $Total)
    }
    if ($effectivePct -gt 100) { $effectivePct = 100 }

    $nowMs = $script:ProgressState.Stopwatch.ElapsedMilliseconds
    if (-not $ForceRender.IsPresent -and ($nowMs - $script:ProgressState.LastRenderMs) -lt $script:ProgressState.ThrottleMs) {
        return
    }
    $script:ProgressState.LastRenderMs = $nowMs

    $frames = $script:ProgressState.SpinnerFrames
    $spinner = $frames[$script:ProgressState.SpinnerIndex % $frames.Count]
    $script:ProgressState.SpinnerIndex++

    $extraSuffix = if ([string]::IsNullOrWhiteSpace($ExtraCounter)) { '' } else { ' ({0})' -f $ExtraCounter }
    $detailPart = if ([string]::IsNullOrWhiteSpace($Detail)) { $Stage } else { '{0}: {1}' -f $Stage, $Detail }

    if ($effectivePct -ge 0) {
        $bar = Format-ProgressBarAscii -Percent $effectivePct -Width 20
        $counterPart = if ($Total -ge 0) {
            'Файлов: {0}/{1}{2}' -f $Processed, $Total, $extraSuffix
        }
        else {
            'Файлов: {0}{1}' -f $Processed, $extraSuffix
        }
        $line = '[{0}] {1} {2,3}% | {3} | {4}' -f $spinner, $bar, $effectivePct, $counterPart, $detailPart
    }
    else {
        $line = '[{0}] {1}... Найдено: {2}{3}' -f $spinner, $Stage, $Processed, $extraSuffix
        if (-not [string]::IsNullOrWhiteSpace($Detail)) {
            $line = '{0} | {1}' -f $line, $Detail
        }
    }

    if ($script:ProgressState.IsInteractive) {
        $maxLen = (Get-SafeConsoleWidth) - 1
        $clipped = Format-TruncatedProgressLine -Text $line -MaxLength $maxLen
        $padLen = [Math]::Max(0, $script:ProgressState.LastRenderedLength - $clipped.Length)
        try {
            [Console]::Error.Write(("`r" + $clipped + (' ' * $padLen)))
            $script:ProgressState.LastRenderedLength = $clipped.Length
            $script:ProgressState.HasActiveInlineLine = $true
        }
        catch {
            $script:ProgressState.IsInteractive = $false
        }
    }
    else {
        # Неинтерактивный режим (перенаправление / Task Scheduler): выводим аккуратные контрольные отметки без \r
        $stageKey = '{0}|{1}' -f $Stage, $Total
        $bucket = if ($effectivePct -ge 0) { [int][Math]::Floor($effectivePct / 25) * 25 } else { 0 }
        $shouldEmit = ($stageKey -ne $script:ProgressState.LastNonInteractiveKey) -or
                      ($effectivePct -ge 0 -and $bucket -gt $script:ProgressState.LastNonInteractiveStep)
        if ($shouldEmit) {
            $script:ProgressState.LastNonInteractiveKey = $stageKey
            $script:ProgressState.LastNonInteractiveStep = $bucket
            try {
                [Console]::Error.WriteLine($line)
            }
            catch {
                # Игнорируем ошибку записи при закрытом потоке
            }
        }
    }
}

function Complete-ConsoleProgress {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Stage,

        [Parameter(Mandatory = $true)]
        [int]$Processed,

        [Parameter(Mandatory = $false)]
        [int]$Total = -1,

        [Parameter(Mandatory = $false)]
        [string]$Detail = '',

        [Parameter(Mandatory = $false)]
        [string]$ExtraCounter = ''
    )

    if (-not $script:ProgressState.Enabled) {
        return
    }

    $extraSuffix = if ([string]::IsNullOrWhiteSpace($ExtraCounter)) { '' } else { ' ({0})' -f $ExtraCounter }
    $detailPart = if ([string]::IsNullOrWhiteSpace($Detail)) { $Stage } else { '{0}: {1}' -f $Stage, $Detail }
    $bar = Format-ProgressBarAscii -Percent 100 -Width 20

    if ($Total -ge 0) {
        $line = '[OK] {0} 100% | Файлов: {1}/{2}{3} | {4}' -f $bar, $Processed, $Total, $extraSuffix, $detailPart
    }
    else {
        $line = '[OK] {0} 100% | Файлов: {1}{2} | {3}' -f $bar, $Processed, $extraSuffix, $detailPart
    }

    if ($script:ProgressState.IsInteractive) {
        $maxLen = (Get-SafeConsoleWidth) - 1
        $clipped = Format-TruncatedProgressLine -Text $line -MaxLength $maxLen
        $padLen = [Math]::Max(0, $script:ProgressState.LastRenderedLength - $clipped.Length)
        try {
            [Console]::Error.WriteLine(("`r" + $clipped + (' ' * $padLen)))
        }
        catch {
            # Игнорируем ошибку записи
        }
        $script:ProgressState.HasActiveInlineLine = $false
        $script:ProgressState.LastRenderedLength = 0
    }
    else {
        try {
            [Console]::Error.WriteLine($line)
        }
        catch {
            # Игнорируем ошибку записи
        }
    }

    $script:ProgressState.LastNonInteractiveKey = ''
    $script:ProgressState.LastNonInteractiveStep = -1
}

function ConvertTo-WindowsArgString {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$Arguments
    )

    $escaped = New-Object System.Collections.Generic.List[string]
    foreach ($arg in $Arguments) {
        if ($null -eq $arg -or $arg.Length -eq 0) {
            $escaped.Add('""')
            continue
        }

        if ($arg -notmatch '[\s"]') {
            $escaped.Add($arg)
            continue
        }

        $sb = New-Object System.Text.StringBuilder
        $null = $sb.Append('"')
        $backslashes = 0
        for ($i = 0; $i -lt $arg.Length; $i++) {
            $ch = $arg[$i]
            if ($ch -eq '\') {
                $backslashes++
            }
            elseif ($ch -eq '"') {
                $null = $sb.Append(('\' * ($backslashes * 2 + 1)))
                $null = $sb.Append('"')
                $backslashes = 0
            }
            else {
                if ($backslashes -gt 0) {
                    $null = $sb.Append(('\' * $backslashes))
                    $backslashes = 0
                }
                $null = $sb.Append($ch)
            }
        }
        if ($backslashes -gt 0) {
            $null = $sb.Append(('\' * ($backslashes * 2)))
        }
        $null = $sb.Append('"')
        $escaped.Add($sb.ToString())
    }

    return ($escaped.ToArray() -join ' ')
}

function Invoke-SevenZipWithProgress {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SevenZipExe,

        [Parameter(Mandatory = $true)]
        [string[]]$Arguments,

        [Parameter(Mandatory = $false)]
        [string]$WorkingDirectory = '',

        [Parameter(Mandatory = $true)]
        [string]$Stage,

        [Parameter(Mandatory = $true)]
        [int]$ProcessedFiles,

        [Parameter(Mandatory = $true)]
        [int]$TotalFiles,

        [Parameter(Mandatory = $false)]
        [string]$Detail = '',

        [Parameter(Mandatory = $false)]
        [string]$ExtraCounter = ''
    )

    $fullArgs = New-Object System.Collections.Generic.List[string]
    $bspInjected = $false
    foreach ($a in $Arguments) {
        if (-not $bspInjected -and $a -eq '--') {
            $fullArgs.Add('-bsp1')
            $bspInjected = $true
        }
        $fullArgs.Add($a)
    }
    if (-not $bspInjected) {
        if ($fullArgs.Count -gt 1) {
            $fullArgs.Insert(1, '-bsp1')
        }
        else {
            $fullArgs.Add('-bsp1')
        }
    }

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $SevenZipExe
    $psi.Arguments = ConvertTo-WindowsArgString -Arguments $fullArgs.ToArray()
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    if (-not [string]::IsNullOrWhiteSpace($WorkingDirectory)) {
        $psi.WorkingDirectory = $WorkingDirectory
    }

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi

    $stdoutBuilder = New-Object System.Text.StringBuilder
    $percentRegex = New-Object System.Text.RegularExpressions.Regex('(?:^|[\s\r])(\d{1,3})%', [System.Text.RegularExpressions.RegexOptions]::Compiled)
    $currentPct = 0
    $tail = ''

    try {
        $null = $proc.Start()
        $stderrTask = $proc.StandardError.ReadToEndAsync()
        $buffer = New-Object char[] 512
        $readTask = $proc.StandardOutput.ReadAsync($buffer, 0, $buffer.Length)

        Write-ConsoleProgress -Stage $Stage -Processed $ProcessedFiles -Total $TotalFiles -Percent 0 -Detail $Detail -ExtraCounter $ExtraCounter -ForceRender

        while ($true) {
            if ($readTask.Wait(85)) {
                $charsRead = $readTask.Result
                if ($charsRead -le 0) {
                    break
                }
                $chunk = New-Object string($buffer, 0, $charsRead)
                $null = $stdoutBuilder.Append($chunk)

                $probeText = $tail + $chunk
                $pctMatches = $percentRegex.Matches($probeText)
                if ($pctMatches.Count -gt 0) {
                    $parsedPct = [int]$pctMatches[$pctMatches.Count - 1].Groups[1].Value
                    if ($parsedPct -ge 0 -and $parsedPct -le 100) {
                        $currentPct = $parsedPct
                    }
                }
                $tail = if ($probeText.Length -gt 8) { $probeText.Substring($probeText.Length - 8) } else { $probeText }

                Write-ConsoleProgress -Stage $Stage -Processed $ProcessedFiles -Total $TotalFiles -Percent $currentPct -Detail $Detail -ExtraCounter $ExtraCounter
                $readTask = $proc.StandardOutput.ReadAsync($buffer, 0, $buffer.Length)
            }
            else {
                Write-ConsoleProgress -Stage $Stage -Processed $ProcessedFiles -Total $TotalFiles -Percent $currentPct -Detail $Detail -ExtraCounter $ExtraCounter
            }
        }

        $proc.WaitForExit()
        $exitCodeVal = $proc.ExitCode
        $stderrText = $stderrTask.GetAwaiter().GetResult()
        $stdoutText = $stdoutBuilder.ToString()

        if ($exitCodeVal -eq 0) {
            Complete-ConsoleProgress -Stage $Stage -Processed $ProcessedFiles -Total $TotalFiles -Detail $Detail -ExtraCounter $ExtraCounter
        }
        else {
            Clear-ConsoleProgress
        }

        $combinedOutput = if ([string]::IsNullOrWhiteSpace($stderrText)) {
            $stdoutText
        }
        elseif ([string]::IsNullOrWhiteSpace($stdoutText)) {
            $stderrText
        }
        else {
            $stdoutText + [Environment]::NewLine + $stderrText
        }

        return [PSCustomObject]@{
            ExitCode = $exitCodeVal
            Output   = $combinedOutput.Trim()
        }
    }
    finally {
        $proc.Dispose()
    }
}

function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $false)]
        [ValidateSet('INFO', 'WARNING', 'ERROR', 'DEBUG')]
        [string]$Level = 'INFO'
    )

    if ($Level -eq 'DEBUG' -and $VerbosePreference -eq 'SilentlyContinue' -and $DebugPreference -eq 'SilentlyContinue') {
        return
    }

    Clear-ConsoleProgress

    $now = Get-Date
    $timestamp = $now.ToString('yyyy-MM-dd HH:mm:ss')
    $formattedLine = '{0} [{1}] {2}' -f $timestamp, $Level, $Message

    switch ($Level) {
        'ERROR'   { [Console]::Error.WriteLine($formattedLine) }
        'WARNING' { [Console]::Out.WriteLine($formattedLine) }
        'DEBUG'   { Write-Verbose -Message $formattedLine }
        default   { [Console]::Out.WriteLine($formattedLine) }
    }

    if (-not $WhatIfPreference -and -not [string]::IsNullOrWhiteSpace($script:ResolvedLogPath)) {
        $activeLogPath = Get-ActiveLogFilePath -BaseLogPath $script:ResolvedLogPath -SplitMode $script:ResolvedLogSplit -Timestamp $now
        try {
            $logDir = Split-Path -Path $activeLogPath -Parent
            if (-not [string]::IsNullOrWhiteSpace($logDir) -and -not (Test-Path -LiteralPath $logDir -PathType Container)) {
                $null = New-Item -Path $logDir -ItemType Directory -Force -Confirm:$false
            }

            if (Test-Path -LiteralPath $activeLogPath -PathType Leaf) {
                $logFileInfo = Get-Item -LiteralPath $activeLogPath
                if ($logFileInfo.Length -ge $script:MaxLogSizeBytes) {
                    $rotatedLogPath = '{0}.old' -f $activeLogPath
                    Move-Item -LiteralPath $activeLogPath -Destination $rotatedLogPath -Force -Confirm:$false
                }
            }

            Add-Content -LiteralPath $activeLogPath -Value $formattedLine -Encoding UTF8 -Confirm:$false
        }
        catch {
            [Console]::Error.WriteLine(('Не удалось записать сообщение в лог-файл "{0}": {1}' -f $activeLogPath, $_.Exception.Message))
        }
    }
}

function Resolve-ArchiveTypeKey {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InputType
    )

    $cleaned = $InputType.Trim().ToLowerInvariant().TrimStart('.')
    switch ($cleaned) {
        '7z'    { return '7z' }
        '7zip'  { return '7z' }
        'zip'   { return 'zip' }
        'gzip'  { return 'gzip' }
        'gz'    { return 'gzip' }
        'bzip2' { return 'bzip2' }
        'bz2'   { return 'bzip2' }
        'xz'    { return 'xz' }
        'tar'   { return 'tar' }
        'wim'   { return 'wim' }
        default { return $null }
    }
}

function Resolve-SortByMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputSort
    )

    if ([string]::IsNullOrWhiteSpace($InputSort)) {
        return 'None'
    }

    $cleaned = $InputSort.Trim().ToLowerInvariant()
    switch ($cleaned) {
        'none'   { return 'None' }
        'off'    { return 'None' }
        'flat'   { return 'None' }
        'day'    { return 'Day' }
        'days'   { return 'Day' }
        'd'      { return 'Day' }
        'month'  { return 'Month' }
        'months' { return 'Month' }
        'm'      { return 'Month' }
        'year'   { return 'Year' }
        'years'  { return 'Year' }
        'y'      { return 'Year' }
        default  { return $null }
    }
}

function Resolve-FolderSortByMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputFolderSort
    )

    if ([string]::IsNullOrWhiteSpace($InputFolderSort)) {
        return 'None'
    }

    $cleaned = $InputFolderSort.Trim().ToLowerInvariant()
    switch ($cleaned) {
        'none'           { return 'None' }
        'off'            { return 'None' }
        'flat'           { return 'None' }
        'day'            { return 'Day' }
        'days'           { return 'Day' }
        'd'              { return 'Day' }
        'month'          { return 'Month' }
        'months'         { return 'Month' }
        'm'              { return 'Month' }
        'year'           { return 'Year' }
        'years'          { return 'Year' }
        'y'              { return 'Year' }
        'monthday'       { return 'MonthDay' }
        'month-day'      { return 'MonthDay' }
        'month_day'      { return 'MonthDay' }
        'md'             { return 'MonthDay' }
        'yearmonth'      { return 'YearMonth' }
        'year-month'     { return 'YearMonth' }
        'year_month'     { return 'YearMonth' }
        'ym'             { return 'YearMonth' }
        'yearmonthday'   { return 'YearMonthDay' }
        'year-month-day' { return 'YearMonthDay' }
        'year_month_day' { return 'YearMonthDay' }
        'ymd'            { return 'YearMonthDay' }
        'full'           { return 'YearMonthDay' }
        default          { return $null }
    }
}

function Get-DefaultDateFormatForSortBy {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SortMode
    )

    switch ($SortMode) {
        'Day'   { return 'dd-MM-yyyy' }
        'Month' { return 'MM-yyyy' }
        'Year'  { return 'yyyy' }
        default { return 'dd-MM-yyyy' }
    }
}

function Get-RelativeArchiveFolder {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [datetime]$FileDate,

        [Parameter(Mandatory = $true)]
        [string]$FolderSortMode
    )

    switch ($FolderSortMode) {
        'None' {
            return ''
        }
        'Day' {
            return $FileDate.ToString('yyyy-MM-dd', $script:InvariantCulture)
        }
        'Month' {
            return $FileDate.ToString('yyyy-MM', $script:InvariantCulture)
        }
        'Year' {
            return $FileDate.ToString('yyyy', $script:InvariantCulture)
        }
        'MonthDay' {
            return (Join-Path -Path $FileDate.ToString('MM', $script:InvariantCulture) -ChildPath $FileDate.ToString('dd', $script:InvariantCulture))
        }
        'YearMonth' {
            return (Join-Path -Path $FileDate.ToString('yyyy', $script:InvariantCulture) -ChildPath $FileDate.ToString('MM', $script:InvariantCulture))
        }
        'YearMonthDay' {
            $yearMonth = Join-Path -Path $FileDate.ToString('yyyy', $script:InvariantCulture) -ChildPath $FileDate.ToString('MM', $script:InvariantCulture)
            return (Join-Path -Path $yearMonth -ChildPath $FileDate.ToString('dd', $script:InvariantCulture))
        }
        default {
            return ''
        }
    }
}

function Test-ValidArchiveName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$CandidateName
    )

    if ([string]::IsNullOrWhiteSpace($CandidateName)) {
        return @{
            IsValid   = $true
            Sanitized = ''
            Reason    = ''
        }
    }

    $trimmed = $CandidateName.Trim()
    if ($trimmed -ne $CandidateName) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = 'Имя архива (-ArchiveName) не должно начинаться или заканчиваться пробелами.'
        }
    }

    if ($trimmed.Contains('..')) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = 'Имя архива (-ArchiveName) не должно содержать последовательность "..".'
        }
    }

    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    if ($trimmed.IndexOfAny($invalidChars) -ge 0) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = 'Имя архива (-ArchiveName) содержит запрещённые в Windows символы (\ / : * ? " < > |).'
        }
    }

    if ($trimmed.StartsWith('.') -or $trimmed.EndsWith('.')) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = 'Имя архива (-ArchiveName) не должно начинаться или заканчиваться точкой.'
        }
    }

    if ($trimmed -imatch '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = ('Имя архива "{0}" является зарезервированным именем устройства Windows.' -f $trimmed)
        }
    }

    return @{
        IsValid   = $true
        Sanitized = $trimmed
        Reason    = ''
    }
}

function Test-ValidDateFormat {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FormatString
    )

    if ([string]::IsNullOrWhiteSpace($FormatString)) {
        return @{
            IsValid = $false
            Reason  = 'Формат даты (-DateFormat) не может быть пустым.'
        }
    }

    $sample1 = [datetime]::new(2025, 1, 2, 3, 4, 5)
    $sample2 = [datetime]::new(2026, 11, 25, 14, 35, 46)
    $formatted1 = $null
    $formatted2 = $null

    try {
        $formatted1 = $sample1.ToString($FormatString, $script:InvariantCulture)
        $formatted2 = $sample2.ToString($FormatString, $script:InvariantCulture)
    }
    catch {
        return @{
            IsValid = $false
            Reason  = ('Некорректный .NET-формат даты "{0}": {1}' -f $FormatString, $_.Exception.Message)
        }
    }

    if ([string]::IsNullOrWhiteSpace($formatted1) -or [string]::IsNullOrWhiteSpace($formatted2)) {
        return @{
            IsValid = $false
            Reason  = ('Формат даты "{0}" формирует пустую строку.' -f $FormatString)
        }
    }

    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    if ($formatted1.IndexOfAny($invalidChars) -ge 0 -or $formatted2.IndexOfAny($invalidChars) -ge 0) {
        return @{
            IsValid = $false
            Reason  = ('Формат даты "{0}" приводит к недопустимым в имени файла символам (например: "{1}"). Замените "/" и ":" на "-" или "_".' -f $FormatString, $formatted2)
        }
    }

    if ($formatted1.StartsWith('.') -or $formatted1.EndsWith('.') -or $formatted1.StartsWith(' ') -or $formatted1.EndsWith(' ')) {
        return @{
            IsValid = $false
            Reason  = ('Формат даты "{0}" создаёт имя, начинающееся или заканчивающееся пробелом или точкой.' -f $FormatString)
        }
    }

    if ($formatted1 -cmatch 'YYYY|DD') {
        return @{
            IsValid = $false
            Reason  = ('Формат даты "{0}" содержит опечатку регистра (результат: "{1}"). В .NET год обозначается строчными "yyyy", а день — строчными "dd".' -f $FormatString, $formatted2)
        }
    }

    if ($formatted1 -ceq $formatted2) {
        return @{
            IsValid = $false
            Reason  = ('Формат даты "{0}" не содержит распознаваемых элементов даты/времени (результат всегда "{1}").' -f $FormatString, $formatted1)
        }
    }

    return @{
        IsValid = $true
        Reason  = ''
    }
}

function Get-ArchiveBaseName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$CustomName,

        [Parameter(Mandatory = $true)]
        [string]$DateStamp
    )

    if ([string]::IsNullOrWhiteSpace($CustomName)) {
        return $DateStamp
    }

    if ($CustomName.EndsWith('_') -or $CustomName.EndsWith('-') -or $CustomName.EndsWith('.')) {
        return ('{0}{1}' -f $CustomName, $DateStamp)
    }

    return ('{0}_{1}' -f $CustomName, $DateStamp)
}

function Get-NearestAllowedLevel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$RequestedLevel,

        [Parameter(Mandatory = $true)]
        [int[]]$AllowedLevels
    )

    $nearest = $AllowedLevels[0]
    $minDiff = [Math]::Abs($RequestedLevel - $nearest)

    foreach ($lvl in $AllowedLevels) {
        $diff = [Math]::Abs($RequestedLevel - $lvl)
        if ($diff -lt $minDiff -or ($diff -eq $minDiff -and $lvl -gt $nearest)) {
            $minDiff = $diff
            $nearest = $lvl
        }
    }
    return $nearest
}

function ConvertTo-WildcardFilter {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$RawFilter
    )

    $trimmed = $RawFilter.Trim()
    if ([string]::IsNullOrWhiteSpace($trimmed) -or $trimmed -eq '*' -or $trimmed -eq '*.*') {
        return '*'
    }

    if ($trimmed.IndexOfAny([char[]]@('*', '?')) -ge 0) {
        return $trimmed
    }

    if ($trimmed.StartsWith('.')) {
        return ('*{0}' -f $trimmed)
    }

    return ('*.{0}' -f $trimmed)
}

function Resolve-SevenZipExecutable {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$ExplicitPath
    )

    if (-not [string]::IsNullOrWhiteSpace($ExplicitPath)) {
        if (Test-Path -LiteralPath $ExplicitPath -PathType Leaf) {
            return (Get-Item -LiteralPath $ExplicitPath).FullName
        }
        return $null
    }

    $cmd = Get-Command -Name '7z.exe' -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -ne $cmd -and -not [string]::IsNullOrWhiteSpace($cmd.Source)) {
        return $cmd.Source
    }

    $candidatePaths = New-Object System.Collections.Generic.List[string]

    if (-not [string]::IsNullOrWhiteSpace($env:ProgramFiles)) {
        $candidatePaths.Add((Join-Path -Path $env:ProgramFiles -ChildPath '7-Zip\7z.exe'))
    }
    if (-not [string]::IsNullOrWhiteSpace(${env:ProgramFiles(x86)})) {
        $candidatePaths.Add((Join-Path -Path ${env:ProgramFiles(x86)} -ChildPath '7-Zip\7z.exe'))
    }

    $regPaths = @(
        'HKLM:\SOFTWARE\7-Zip',
        'HKLM:\SOFTWARE\WOW6432Node\7-Zip',
        'HKCU:\Software\7-Zip'
    )
    foreach ($regPath in $regPaths) {
        if (Test-Path -LiteralPath $regPath) {
            $regItem = Get-ItemProperty -LiteralPath $regPath -ErrorAction SilentlyContinue
            if ($null -ne $regItem -and $regItem.PSObject.Properties.Match('Path').Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($regItem.Path)) {
                $candidatePaths.Add((Join-Path -Path $regItem.Path -ChildPath '7z.exe'))
            }
        }
    }

    foreach ($candidate in $candidatePaths) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return (Get-Item -LiteralPath $candidate).FullName
        }
    }

    return $null
}

function Copy-FileWithSharedLockRetry {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileInfo]$SourceFile,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath,

        [Parameter(Mandatory = $true)]
        [int]$MaxRetries,

        [Parameter(Mandatory = $true)]
        [int]$DelayMs
    )

    $attempt = 0
    while ($true) {
        $attempt++
        $inStream = $null
        $outStream = $null
        try {
            $fileShare = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
            $inStream = New-Object System.IO.FileStream(
                $SourceFile.FullName,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                $fileShare
            )
            $outStream = New-Object System.IO.FileStream(
                $DestinationPath,
                [System.IO.FileMode]::Create,
                [System.IO.FileAccess]::Write,
                [System.IO.FileShare]::None
            )
            $inStream.CopyTo($outStream)
            $outStream.Flush()
            $outStream.Dispose()
            $outStream = $null
            $inStream.Dispose()
            $inStream = $null

            $stagedItem = Get-Item -LiteralPath $DestinationPath
            $stagedItem.LastWriteTime = $SourceFile.LastWriteTime
            return $stagedItem
        }
        catch {
            if ($null -ne $outStream) { $outStream.Dispose() }
            if ($null -ne $inStream) { $inStream.Dispose() }

            if ($attempt -ge $MaxRetries) {
                throw ('Не удалось прочитать файл "{0}" после {1} попыток: {2}' -f $SourceFile.FullName, $MaxRetries, $_.Exception.Message)
            }
            Write-Log -Level 'WARNING' -Message ('Файл "{0}" временно занят (попытка {1}/{2}). Повтор через {3} мс...' -f $SourceFile.Name, $attempt, $MaxRetries, $DelayMs)
            Start-Sleep -Milliseconds $DelayMs
        }
    }
}

function Write-Utf8NoBomLines {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string[]]$Lines
    )

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllLines($Path, $Lines, $utf8NoBom)
}

# Проверка вызова справки (-Help, --help, /?)
if ($Help.IsPresent -or $SourcePath -in @('--help', '-h', '/?', '/help')) {
    Show-ConsoleHelp
    exit 0
}

Initialize-ConsoleProgress -DisableProgress $NoProgress.IsPresent

# 0.0. Валидация параметров логирования (-LogSplit, -LogMode, -LogRetentionDays)
$resolvedLogSplit = Resolve-LogSplitMode -InputMode $LogSplit
if ([string]::IsNullOrWhiteSpace($resolvedLogSplit)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый режим разделения логов (-LogSplit): "{0}".' -f $LogSplit)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения параметра -LogSplit:')
    [Console]::Error.WriteLine('  - None : писать в один лог-файл (по умолчанию)')
    [Console]::Error.WriteLine('  - Day  : делить лог по дням (name_yyyy-MM-dd.log)')
    [Console]::Error.WriteLine('  - Hour : делить лог по часам (name_yyyy-MM-dd_HH.log)')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine('  .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -LogPath "C:\Logs\archive.log" -LogSplit Day')
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
    exit 6
}
$script:ResolvedLogSplit = $resolvedLogSplit

$resolvedLogMode = Resolve-LogWriteMode -InputMode $LogMode
if ([string]::IsNullOrWhiteSpace($resolvedLogMode)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый режим записи в лог (-LogMode): "{0}".' -f $LogMode)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения параметра -LogMode:')
    [Console]::Error.WriteLine('  - Append    : дописывать в существующий лог-файл (по умолчанию)')
    [Console]::Error.WriteLine('  - Overwrite : очистить лог-файл при запуске и записать заново')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine('  .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -LogPath "C:\Logs\archive.log" -LogMode Overwrite')
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
    exit 6
}
$script:ResolvedLogMode = $resolvedLogMode

$retentionExplicitlyProvided = $PSBoundParameters.ContainsKey('LogRetentionDays') -and ($null -ne $LogRetentionDays) -and (-not [string]::IsNullOrWhiteSpace([string]$LogRetentionDays))
if ($retentionExplicitlyProvided) {
    $parsedRetention = 0
    $rawRetentionStr = ([string]$LogRetentionDays).Trim()
    if (-not [int]::TryParse($rawRetentionStr, [ref]$parsedRetention) -or $parsedRetention -lt 0) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -LogRetentionDays: "{0}". Ожидается целое число >= 0.' -f $rawRetentionStr)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите количество дней хранения логов (например: 7, 14, 30) или 0 для отключения удаления.')
        [Console]::Error.WriteLine('Пример исправления:')
        [Console]::Error.WriteLine('  .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -LogPath "C:\Logs\archive.log" -LogSplit Day -LogRetentionDays 14')
        [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
        exit 6
    }
    $script:EffectiveLogRetentionDays = $parsedRetention
}

$script:ResolvedLogPath = $null
if (-not [string]::IsNullOrWhiteSpace($LogPath)) {
    $script:ResolvedLogPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogPath)
}

$logOptionsUsed = ($script:ResolvedLogSplit -ne 'None') -or ($script:ResolvedLogMode -ne 'Append') -or ($script:EffectiveLogRetentionDays -gt 0)
Initialize-FileLogging -LogOptionsExplicitlyUsed $logOptionsUsed

# 0. Проверка обязательного параметра -SourcePath
if ([string]::IsNullOrWhiteSpace($SourcePath)) {
    Write-Log -Level 'ERROR' -Message 'Не указан обязательный параметр -SourcePath (путь к файлу или папке для архивации).'
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите путь к файлу или каталогу, например:')
    [Console]::Error.WriteLine('  .\Archive-FilesTo7z.ps1 -SourcePath "C:\Data\Exports" -FileFilter "xml" -DestinationDir "C:\Backups"')
    [Console]::Error.WriteLine('  Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
    exit 2
}

# 0.1. Валидация типа архива (-ArchiveType)
$resolvedArchiveKey = Resolve-ArchiveTypeKey -InputType $ArchiveType
if ([string]::IsNullOrWhiteSpace($resolvedArchiveKey)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый тип архива: "{0}".' -f $ArchiveType)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Поддерживаемые типы архивов (-ArchiveType):')
    foreach ($key in $script:ArchiveFormatSpecs.Keys) {
        $specItem = $script:ArchiveFormatSpecs[$key]
        $levelsStr = $specItem.AllowedLevels -join ', '
        [Console]::Error.WriteLine(('  - {0,-6} (.{1,-3}) : допустимые степени сжатия [{2}] (по умолчанию: {3}) — {4}' -f $key, $specItem.Extension, $levelsStr, $specItem.DefaultLevel, $specItem.Description))
    }
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -ArchiveType "7z" -CompressionLevel 9' -f $SourcePath))
    [Console]::Error.WriteLine('Для вызова полной справки используйте флаг: -Help')
    exit 6
}

$archiveSpec = $script:ArchiveFormatSpecs[$resolvedArchiveKey]
$allowedLevels = [int[]]$archiveSpec.AllowedLevels

# 0.2. Определение и валидация степени сжатия (-CompressionLevel) для выбранного типа архива
$effectiveCompressionLevel = [int]$archiveSpec.DefaultLevel
$compressionExplicitlyProvided = $PSBoundParameters.ContainsKey('CompressionLevel') -and ($null -ne $CompressionLevel) -and (-not [string]::IsNullOrWhiteSpace([string]$CompressionLevel))

if ($compressionExplicitlyProvided) {
    $parsedLevel = 0
    $rawLevelStr = ([string]$CompressionLevel).Trim()
    $isInt = [int]::TryParse($rawLevelStr, [ref]$parsedLevel)

    if (-not $isInt) {
        Write-Log -Level 'ERROR' -Message ('Степень сжатия "{0}" не является целым числом.' -f $rawLevelStr)
        $allowedListStr = $allowedLevels -join ', '
        [Console]::Error.WriteLine(('[ПОДСКАЗКА] Для формата "{0}" (.{1}) степень сжатия (-CompressionLevel) должна быть одним из чисел: {2} (по умолчанию: {3}).' -f $resolvedArchiveKey, $archiveSpec.Extension, $allowedListStr, $archiveSpec.DefaultLevel))
        [Console]::Error.WriteLine('Пример исправления:')
        [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -ArchiveType "{1}" -CompressionLevel {2}' -f $SourcePath, $resolvedArchiveKey, $archiveSpec.DefaultLevel))
        exit 6
    }

    if ($allowedLevels -notcontains $parsedLevel) {
        $nearestLevel = Get-NearestAllowedLevel -RequestedLevel $parsedLevel -AllowedLevels $allowedLevels

        Write-Log -Level 'ERROR' -Message ('Недопустимая степень сжатия "{0}" для формата архива "{1}" (.{2}).' -f $parsedLevel, $resolvedArchiveKey, $archiveSpec.Extension)
        [Console]::Error.WriteLine(('[ПОДСКАЗКА] Формат "{0}" ({1}) поддерживает только следующие степени сжатия:' -f $resolvedArchiveKey, $archiveSpec.Description))
        foreach ($lvl in $allowedLevels) {
            [Console]::Error.WriteLine(('  -CompressionLevel {0} : {1}' -f $lvl, $archiveSpec.LevelNames[$lvl]))
        }

        if ($allowedLevels.Count -eq 1 -and $allowedLevels[0] -eq 0) {
            [Console]::Error.WriteLine(('Как исправить: формат "{0}" является контейнером без сжатия. Укажите -CompressionLevel 0 (или не указывайте этот параметр), либо выберите формат со сжатием (7z, zip, gzip, bzip2, xz):' -f $resolvedArchiveKey))
            [Console]::Error.WriteLine(('  Вариант 1 (без сжатия в .{0}): .\Archive-FilesTo7z.ps1 -SourcePath "{1}" -ArchiveType "{2}" -CompressionLevel 0' -f $archiveSpec.Extension, $SourcePath, $resolvedArchiveKey))
            [Console]::Error.WriteLine(('  Вариант 2 (со сжатием в .7z):  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -ArchiveType "7z" -CompressionLevel 9' -f $SourcePath))
        }
        elseif ($parsedLevel -eq 0 -and ($allowedLevels -notcontains 0)) {
            [Console]::Error.WriteLine(('Как исправить: формат "{0}" не поддерживает режим без сжатия (0). Используйте минимальное сжатие -CompressionLevel {1} или выберите формат 7z / zip / tar:' -f $resolvedArchiveKey, $nearestLevel))
            [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -ArchiveType "{1}" -CompressionLevel {2}' -f $SourcePath, $resolvedArchiveKey, $nearestLevel))
        }
        else {
            [Console]::Error.WriteLine(('Как исправить: замените -CompressionLevel {0} на ближайшее допустимое значение {1} (или используйте максимальное сжатие {2}):' -f $parsedLevel, $nearestLevel, $archiveSpec.DefaultLevel))
            [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -ArchiveType "{1}" -CompressionLevel {2}' -f $SourcePath, $resolvedArchiveKey, $nearestLevel))
        }
        [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
        exit 6
    }

    $effectiveCompressionLevel = $parsedLevel
}

# 0.3. Валидация режима сортировки по архивам (-SortBy)
$resolvedSortBy = Resolve-SortByMode -InputSort $SortBy
if ([string]::IsNullOrWhiteSpace($resolvedSortBy)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый режим сортировки (-SortBy): "{0}".' -f $SortBy)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -SortBy (группировка файлов по дате изменения LastWriteTime):')
    [Console]::Error.WriteLine('  - None  : как есть — один архив с текущей датой запуска (по умолчанию)')
    [Console]::Error.WriteLine('  - Day   : отдельный архив на каждый день изменения файлов')
    [Console]::Error.WriteLine('  - Month : отдельный архив на каждый месяц изменения файлов')
    [Console]::Error.WriteLine('  - Year  : отдельный архив на каждый год изменения файлов')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -SortBy Month' -f $SourcePath))
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
    exit 6
}

# 0.4. Валидация режима сортировки по подпапкам внутри архива (-FolderSortBy)
$resolvedFolderSortBy = Resolve-FolderSortByMode -InputFolderSort $FolderSortBy
if ([string]::IsNullOrWhiteSpace($resolvedFolderSortBy)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый режим сортировки по папкам внутри архива (-FolderSortBy): "{0}".' -f $FolderSortBy)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -FolderSortBy (структура папок внутри архива по LastWriteTime):')
    [Console]::Error.WriteLine('  - None         : без подпапок, файлы в корне архива (по умолчанию)')
    [Console]::Error.WriteLine('  - Day          : yyyy-MM-dd\файл')
    [Console]::Error.WriteLine('  - Month        : yyyy-MM\файл')
    [Console]::Error.WriteLine('  - Year         : yyyy\файл')
    [Console]::Error.WriteLine('  - MonthDay     : MM\dd\файл')
    [Console]::Error.WriteLine('  - YearMonth    : yyyy\MM\файл')
    [Console]::Error.WriteLine('  - YearMonthDay : yyyy\MM\dd\файл')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -SortBy Month -FolderSortBy Day' -f $SourcePath))
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
    exit 6
}

# 0.5. Валидация дополнительного имени архива (-ArchiveName)
$archiveNameCheck = Test-ValidArchiveName -CandidateName $ArchiveName
if (-not $archiveNameCheck.IsValid) {
    Write-Log -Level 'ERROR' -Message ('Недопустимое дополнительное имя архива (-ArchiveName): "{0}". {1}' -f $ArchiveName, $archiveNameCheck.Reason)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите корректное имя без символов \ / : * ? " < > | и без точек/пробелов по краям.')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -ArchiveName "exports"' -f $SourcePath))
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
    exit 6
}
$sanitizedArchiveName = $archiveNameCheck.Sanitized

# 0.6. Определение и валидация формата даты (-DateFormat)
$defaultDateFormat = Get-DefaultDateFormatForSortBy -SortMode $resolvedSortBy
$effectiveDateFormat = $defaultDateFormat
if (-not [string]::IsNullOrWhiteSpace($DateFormat)) {
    $dateFormatCheck = Test-ValidDateFormat -FormatString $DateFormat
    if (-not $dateFormatCheck.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимый формат даты (-DateFormat): "{0}". {1}' -f $DateFormat, $dateFormatCheck.Reason)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Рекомендуемые форматы даты для имени архива (-DateFormat):')
        [Console]::Error.WriteLine('  - dd-MM-yyyy  (например: 26-11-2026) — по умолчанию для None / Day')
        [Console]::Error.WriteLine('  - yyyy-MM-dd  (например: 2026-11-26) — хронологический ISO-формат')
        [Console]::Error.WriteLine('  - yyyyMMdd    (например: 20261126)')
        [Console]::Error.WriteLine('  - MM-yyyy     (например: 11-2026)    — по умолчанию для Month')
        [Console]::Error.WriteLine('  - yyyy-MM     (например: 2026-11)')
        [Console]::Error.WriteLine('  - yyyy        (например: 2026)       — по умолчанию для Year')
        [Console]::Error.WriteLine('Пример исправления:')
        [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -SortBy {1} -DateFormat "{2}"' -f $SourcePath, $resolvedSortBy, $defaultDateFormat))
        [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FilesTo7z.ps1 -Help')
        exit 6
    }
    $effectiveDateFormat = $DateFormat
}

$mutexName = 'Global\ShellKit_ArchiveFilesTo7z_Lock'
$mutex = $null
$hasHandle = $false
$tempArchivePath = $null
$stagingDir = $null
$listFilePath = $null
$exitCode = 0

try {
    # Защита от параллельного запуска нескольких экземпляров
    try {
        $mutex = New-Object System.Threading.Mutex($false, $mutexName)
        $hasHandle = $mutex.WaitOne(0, $false)
    }
    catch [System.Threading.AbandonedMutexException] {
        $hasHandle = $true
    }
    catch {
        $mutex = New-Object System.Threading.Mutex($false, 'Local\ShellKit_ArchiveFilesTo7z_Lock')
        $hasHandle = $mutex.WaitOne(0, $false)
    }

    if (-not $hasHandle) {
        Write-Log -Level 'ERROR' -Message 'Другой экземпляр скрипта Archive-FilesTo7z уже выполняется. Завершение работы.'
        $exitCode = 5
        exit $exitCode
    }

    $normalizedFilter = ConvertTo-WildcardFilter -RawFilter $FileFilter
    $nameLogLabel = if ([string]::IsNullOrWhiteSpace($sanitizedArchiveName)) { '(нет)' } else { $sanitizedArchiveName }
    Write-Log -Level 'INFO' -Message ('Запуск скрипта архивации. Источник: "{0}", Фильтр: "{1}", Формат: "{2}" (.{3}), Сжатие: {4}, SortBy: {5}, FolderSortBy: {6}, Доп. имя: {7}, Формат даты: "{8}", Удаление исходных: {9}' -f $SourcePath, $normalizedFilter, $resolvedArchiveKey, $archiveSpec.Extension, $effectiveCompressionLevel, $resolvedSortBy, $resolvedFolderSortBy, $nameLogLabel, $effectiveDateFormat, $RemoveSource.IsPresent)

    # 1. Проверка существования источника
    if (-not (Test-Path -LiteralPath $SourcePath)) {
        Write-Log -Level 'ERROR' -Message ('Указанный путь источника не существует: "{0}"' -f $SourcePath)
        $exitCode = 2
        exit $exitCode
    }

    $sourceItem = Get-Item -LiteralPath $SourcePath -Force
    $filesToArchive = @()
    $baseSourceDirectory = $null

    if ($sourceItem.PSIsContainer) {
        $baseSourceDirectory = $sourceItem.FullName
        Write-ConsoleProgress -Stage 'Поиск файлов' -Processed 0 -Detail $sourceItem.FullName -ForceRender
        $discoveredList = New-Object System.Collections.Generic.List[System.IO.FileInfo]
        $allDirFiles = @(Get-ChildItem -LiteralPath $sourceItem.FullName -File -Force)
        foreach ($candFile in $allDirFiles) {
            if ($candFile.Name -like $normalizedFilter) {
                $discoveredList.Add($candFile)
                Write-ConsoleProgress -Stage 'Поиск файлов' -Processed $discoveredList.Count -Detail $candFile.Name
            }
        }
        $filesToArchive = @($discoveredList.ToArray())

        if ($filesToArchive.Count -eq 0) {
            Clear-ConsoleProgress
            Write-Log -Level 'ERROR' -Message ('В каталоге "{0}" не найдено файлов, соответствующих фильтру "{1}".' -f $sourceItem.FullName, $normalizedFilter)
            $exitCode = 2
            exit $exitCode
        }
        Complete-ConsoleProgress -Stage 'Поиск файлов' -Processed $filesToArchive.Count -Total $filesToArchive.Count -Detail $sourceItem.Name
    }
    else {
        if ($normalizedFilter -ne '*' -and ($sourceItem.Name -notlike $normalizedFilter)) {
            Write-Log -Level 'ERROR' -Message ('Указанный файл "{0}" не соответствует заданному фильтру типа "{1}".' -f $sourceItem.FullName, $normalizedFilter)
            $exitCode = 2
            exit $exitCode
        }
        $baseSourceDirectory = $sourceItem.DirectoryName
        $filesToArchive = @($sourceItem)
    }

    $emptyFileCount = 0
    foreach ($fileItem in $filesToArchive) {
        if ($fileItem.Length -eq 0) {
            $emptyFileCount++
            Write-Log -Level 'WARNING' -Message ('Обнаружен пустой файл (0 байт): "{0}". Файл будет включён в архив.' -f $fileItem.FullName)
        }
    }

    Write-Log -Level 'INFO' -Message ('Найдено файлов для архивации: {0} (из них пустых: {1})' -f $filesToArchive.Count, $emptyFileCount)

    # 2. Определение целевого каталога и формирование плана групп архивации
    if ([string]::IsNullOrWhiteSpace($DestinationDir)) {
        $resolvedDestinationDir = $baseSourceDirectory
    }
    else {
        $resolvedDestinationDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($DestinationDir)
    }

    $archivePlans = New-Object System.Collections.Generic.List[object]

    if ($resolvedSortBy -eq 'None') {
        $refDate = Get-Date
        $dateStamp = $refDate.ToString($effectiveDateFormat, $script:InvariantCulture)
        $baseName = Get-ArchiveBaseName -CustomName $sanitizedArchiveName -DateStamp $dateStamp
        $fileName = '{0}.{1}' -f $baseName, $archiveSpec.Extension
        $fullPath = Join-Path -Path $resolvedDestinationDir -ChildPath $fileName

        $archivePlans.Add([PSCustomObject]@{
            GroupKey        = 'CurrentDate'
            ReferenceDate   = $refDate
            DateStamp       = $dateStamp
            ArchiveBaseName = $baseName
            ArchiveFileName = $fileName
            ArchiveFullPath = $fullPath
            Files           = @($filesToArchive)
        })
    }
    else {
        $groupedBuckets = @{}
        foreach ($fileItem in $filesToArchive) {
            $lwt = $fileItem.LastWriteTime
            $groupKey = switch ($resolvedSortBy) {
                'Day'   { $lwt.ToString('yyyy-MM-dd', $script:InvariantCulture) }
                'Month' { $lwt.ToString('yyyy-MM', $script:InvariantCulture) }
                'Year'  { $lwt.ToString('yyyy', $script:InvariantCulture) }
            }

            if (-not $groupedBuckets.ContainsKey($groupKey)) {
                $refDate = switch ($resolvedSortBy) {
                    'Day'   { [datetime]::new($lwt.Year, $lwt.Month, $lwt.Day) }
                    'Month' { [datetime]::new($lwt.Year, $lwt.Month, 1) }
                    'Year'  { [datetime]::new($lwt.Year, 1, 1) }
                }
                $groupedBuckets[$groupKey] = @{
                    ReferenceDate = $refDate
                    Files         = New-Object System.Collections.Generic.List[System.IO.FileInfo]
                }
            }
            $groupedBuckets[$groupKey].Files.Add($fileItem)
        }

        $sortedGroupKeys = @($groupedBuckets.Keys | Sort-Object)
        foreach ($groupKey in $sortedGroupKeys) {
            $bucket = $groupedBuckets[$groupKey]
            $refDate = [datetime]$bucket.ReferenceDate
            $dateStamp = $refDate.ToString($effectiveDateFormat, $script:InvariantCulture)
            $baseName = Get-ArchiveBaseName -CustomName $sanitizedArchiveName -DateStamp $dateStamp
            $fileName = '{0}.{1}' -f $baseName, $archiveSpec.Extension
            $fullPath = Join-Path -Path $resolvedDestinationDir -ChildPath $fileName

            $archivePlans.Add([PSCustomObject]@{
                GroupKey        = $groupKey
                ReferenceDate   = $refDate
                DateStamp       = $dateStamp
                ArchiveBaseName = $baseName
                ArchiveFileName = $fileName
                ArchiveFullPath = $fullPath
                Files           = @($bucket.Files.ToArray())
            })
        }

        Write-Log -Level 'INFO' -Message ('Сформировано групп для архивации (SortBy={0}): {1}' -f $resolvedSortBy, $archivePlans.Count)
    }

    # 2.1. Защита от коллизии имён архивов при ручном -DateFormat и -SortBy
    $seenArchivePaths = @{}
    foreach ($plan in $archivePlans) {
        $pathKey = $plan.ArchiveFullPath.ToLowerInvariant()
        if ($seenArchivePaths.ContainsKey($pathKey)) {
            $firstGroupKey = $seenArchivePaths[$pathKey]
            Write-Log -Level 'ERROR' -Message ('Коллизия имён архивов: разные группы ("{0}" и "{1}") при -SortBy {2} и -DateFormat "{3}" дают одинаковое имя архива "{4}".' -f $firstGroupKey, $plan.GroupKey, $resolvedSortBy, $effectiveDateFormat, $plan.ArchiveFileName)
            [Console]::Error.WriteLine(('[ПОДСКАЗКА] Формат даты "{0}" недостаточно детальный для режима -SortBy {1}.' -f $effectiveDateFormat, $resolvedSortBy))
            [Console]::Error.WriteLine(('Используйте формат даты по умолчанию "{0}" или другой формат, различающий каждую группу (например, "yyyy-MM-dd" для Day, "yyyy-MM" для Month, "yyyy" для Year).' -f $defaultDateFormat))
            [Console]::Error.WriteLine('Пример исправления:')
            [Console]::Error.WriteLine(('  .\Archive-FilesTo7z.ps1 -SourcePath "{0}" -SortBy {1} -DateFormat "{2}"' -f $SourcePath, $resolvedSortBy, $defaultDateFormat))
            $exitCode = 6
            exit $exitCode
        }
        $seenArchivePaths[$pathKey] = $plan.GroupKey
    }

    # 3. Проверка наличия архиватора 7z.exe
    $sevenZipExe = Resolve-SevenZipExecutable -ExplicitPath $SevenZipPath
    if ([string]::IsNullOrWhiteSpace($sevenZipExe)) {
        Write-Log -Level 'ERROR' -Message 'Не найден архиватор 7z.exe. Установите 7-Zip или укажите путь через параметр -SevenZipPath.'
        $exitCode = 3
        exit $exitCode
    }
    Write-Log -Level 'DEBUG' -Message ('Используется 7-Zip: "{0}"' -f $sevenZipExe)

    # 4. Предварительная проверка конфликтов (защита от случайной перезаписи существующих архивов до любых изменений)
    $existingConflicts = New-Object System.Collections.Generic.List[string]
    foreach ($plan in $archivePlans) {
        if (Test-Path -LiteralPath $plan.ArchiveFullPath -PathType Leaf) {
            $existingConflicts.Add($plan.ArchiveFullPath)
        }
    }

    if ($existingConflicts.Count -gt 0 -and -not $Force.IsPresent -and -not $Update.IsPresent) {
        $conflictList = $existingConflicts.ToArray() -join '", "'
        Write-Log -Level 'ERROR' -Message ('Целевой архив уже существует: "{0}". Укажите -Update для дополнения архива или -Force для перезаписи с сохранением резервной копии.' -f $conflictList)
        $exitCode = 4
        exit $exitCode
    }

    # 5. Выполнение архивации по группам с поддержкой -WhatIf / -Confirm (Dry Run)
    $typeArg = '-t{0}' -f $archiveSpec.SevenZipType
    $mxArg = '-mx={0}' -f $effectiveCompressionLevel
    $createdArchivePaths = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)
    $totalArchivesProcessed = 0
    $totalFilesArchived = 0
    $totalFilesDeleted = 0
    $totalDeleteErrors = 0

    $totalArchivesPlanned = $archivePlans.Count
    $currentArchiveIdx = 0

    foreach ($plan in $archivePlans) {
        $currentArchiveIdx++
        $planFiles = @($plan.Files)
        $archiveFullPath = $plan.ArchiveFullPath
        $archiveExists = Test-Path -LiteralPath $archiveFullPath -PathType Leaf
        $archiveExtraCounter = if ($totalArchivesPlanned -gt 1) { 'архив: {0}/{1}' -f $currentArchiveIdx, $totalArchivesPlanned } else { '' }

        $fileListPreview = ($planFiles | ForEach-Object { $_.FullName }) -join ', '
        $removeNotice = if ($RemoveSource.IsPresent) { ', с последующим удалением исходных файлов' } else { ', исходные файлы сохраняются' }
        $folderNotice = if ($resolvedFolderSortBy -ne 'None') { ', подпапки внутри: {0}' -f $resolvedFolderSortBy } else { '' }
        $actionDescription = 'Создание {0}-архива "{1}" (степень сжатия: {2}{3}{4}, файлов: {5}: {6})' -f $resolvedArchiveKey, $archiveFullPath, $mxArg, $folderNotice, $removeNotice, $planFiles.Count, $fileListPreview

        if ($PSCmdlet.ShouldProcess($archiveFullPath, $actionDescription)) {
            if (-not (Test-Path -LiteralPath $resolvedDestinationDir -PathType Container)) {
                Write-Log -Level 'INFO' -Message ('Создание целевого каталога: "{0}"' -f $resolvedDestinationDir)
                $null = New-Item -Path $resolvedDestinationDir -ItemType Directory -Force
            }

            $runId = [guid]::NewGuid().ToString('N').Substring(0, 8)
            $stagingDir = Join-Path -Path $env:TEMP -ChildPath ('files_stage_{0}_{1}' -f $plan.DateStamp, $runId)
            $null = New-Item -Path $stagingDir -ItemType Directory -Force

            # Безопасное копирование файлов в staging-каталог (с сохранением структуры подпапок для -FolderSortBy)
            $stagedRelativePaths = New-Object System.Collections.Generic.List[string]
            $stagedCount = 0
            $planTotalFiles = $planFiles.Count
            Write-ConsoleProgress -Stage 'Подготовка' -Processed 0 -Total $planTotalFiles -Detail $plan.ArchiveFileName -ExtraCounter $archiveExtraCounter -ForceRender

            foreach ($fileItem in $planFiles) {
                $relFolder = Get-RelativeArchiveFolder -FileDate $fileItem.LastWriteTime -FolderSortMode $resolvedFolderSortBy
                if ([string]::IsNullOrWhiteSpace($relFolder)) {
                    $stagedFilePath = Join-Path -Path $stagingDir -ChildPath $fileItem.Name
                    $stagedRelPath = $fileItem.Name
                }
                else {
                    $stagedSubDir = Join-Path -Path $stagingDir -ChildPath $relFolder
                    if (-not (Test-Path -LiteralPath $stagedSubDir -PathType Container)) {
                        $null = New-Item -Path $stagedSubDir -ItemType Directory -Force
                    }
                    $stagedFilePath = Join-Path -Path $stagedSubDir -ChildPath $fileItem.Name
                    $stagedRelPath = Join-Path -Path $relFolder -ChildPath $fileItem.Name
                }

                $null = Copy-FileWithSharedLockRetry -SourceFile $fileItem -DestinationPath $stagedFilePath -MaxRetries $RetryCount -DelayMs $RetryDelayMs
                $stagedRelativePaths.Add($stagedRelPath)
                $stagedCount++
                Write-ConsoleProgress -Stage 'Подготовка' -Processed $stagedCount -Total $planTotalFiles -Detail $fileItem.Name -ExtraCounter $archiveExtraCounter
            }
            Complete-ConsoleProgress -Stage 'Подготовка' -Processed $stagedCount -Total $planTotalFiles -Detail $plan.ArchiveFileName -ExtraCounter $archiveExtraCounter

            $listFilePath = Join-Path -Path $env:TEMP -ChildPath ('files_list_{0}.txt' -f $runId)
            Write-Utf8NoBomLines -Path $listFilePath -Lines $stagedRelativePaths.ToArray()

            $tempArchiveName = '{0}.tmp_{1}.{2}' -f $plan.ArchiveBaseName, $runId, $archiveSpec.Extension
            $tempArchivePath = Join-Path -Path $resolvedDestinationDir -ChildPath $tempArchiveName

            $sevenZipCommand = 'a'
            $useIntermediateTar = $archiveSpec.SingleStream -and ($stagedRelativePaths.Count -gt 1 -or $resolvedFolderSortBy -ne 'None')

            $createOutput = $null
            $createExitCode = 0

            if ($useIntermediateTar) {
                $intermediateTarName = '{0}.tar' -f $plan.ArchiveBaseName
                $intermediateTarPath = Join-Path -Path $stagingDir -ChildPath $intermediateTarName
                Write-Log -Level 'INFO' -Message ('Формат "{0}" является однопоточным: предварительная упаковка {1} файлов в промежуточный TAR-пакет...' -f $resolvedArchiveKey, $stagedRelativePaths.Count)
                $tarArgs = @('a', '-ttar', '-mx=0', '-scsUTF-8', '-y', $intermediateTarPath, ('@{0}' -f $listFilePath))
                $tarRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments $tarArgs -WorkingDirectory $stagingDir -Stage 'Упаковка TAR' -ProcessedFiles $planTotalFiles -TotalFiles $planTotalFiles -Detail $intermediateTarName -ExtraCounter $archiveExtraCounter
                if ($tarRes.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $intermediateTarPath -PathType Leaf)) {
                    Write-Log -Level 'ERROR' -Message ('Ошибка создания промежуточного TAR-пакета: {0}' -f $tarRes.Output)
                    $exitCode = 1
                    exit $exitCode
                }

                $sevenZipArgs = @(
                    'a',
                    $typeArg,
                    $mxArg,
                    '-ssw',
                    '-y',
                    '--',
                    $tempArchivePath,
                    $intermediateTarName
                )
            }
            else {
                if (-not $archiveSpec.SingleStream -and $archiveExists -and $Update.IsPresent) {
                    Write-Log -Level 'INFO' -Message ('Режим -Update: копирование существующего архива "{0}" для безопасного обновления...' -f $archiveFullPath)
                    Copy-Item -LiteralPath $archiveFullPath -Destination $tempArchivePath -Force
                    $sevenZipCommand = 'u'
                }

                $sevenZipArgs = @(
                    $sevenZipCommand,
                    $typeArg,
                    $mxArg,
                    '-ssw',
                    '-scsUTF-8',
                    '-y',
                    $tempArchivePath,
                    ('@{0}' -f $listFilePath)
                )
            }

            Write-Log -Level 'INFO' -Message ('Архивация ({0}, {1}, {2}, файлов: {3}) в "{4}"...' -f $sevenZipCommand, $typeArg, $mxArg, $planFiles.Count, $archiveFullPath)
            $archiveStageLabel = 'Архивация {0}' -f $resolvedArchiveKey
            $createRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments $sevenZipArgs -WorkingDirectory $stagingDir -Stage $archiveStageLabel -ProcessedFiles $planTotalFiles -TotalFiles $planTotalFiles -Detail $plan.ArchiveFileName -ExtraCounter $archiveExtraCounter
            $createOutput = $createRes.Output
            $createExitCode = $createRes.ExitCode

            if ($createExitCode -ne 0 -or -not (Test-Path -LiteralPath $tempArchivePath -PathType Leaf)) {
                Write-Log -Level 'ERROR' -Message ('Ошибка 7-Zip при создании архива (код {0}): {1}' -f $createExitCode, $createOutput)
                $exitCode = 1
                exit $exitCode
            }

            # Проверка целостности созданного архива (7z t)
            Write-Log -Level 'INFO' -Message ('Проверка целостности созданного архива "{0}"...' -f $plan.ArchiveFileName)
            $testRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments @('t', '-y', '--', $tempArchivePath) -Stage 'Проверка архива' -ProcessedFiles $planTotalFiles -TotalFiles $planTotalFiles -Detail $plan.ArchiveFileName -ExtraCounter $archiveExtraCounter
            $testExitCode = $testRes.ExitCode

            if ($testExitCode -ne 0) {
                Write-Log -Level 'ERROR' -Message ('Проверка целостности архива завершилась с ошибкой (код {0}): {1}' -f $testExitCode, $testRes.Output)
                $exitCode = 1
                exit $exitCode
            }

            # Если архив уже существовал и указан -Force (или -Update для однопоточного архива), сохраняем резервную копию старого архива
            if ($archiveExists -and ($Force.IsPresent -or $archiveSpec.SingleStream) -and (-not $Update.IsPresent -or $archiveSpec.SingleStream)) {
                $backupArchiveName = '{0}_prev_{1}.{2}' -f $plan.ArchiveBaseName, (Get-Date).ToString('HHmmss'), $archiveSpec.Extension
                $backupArchivePath = Join-Path -Path $resolvedDestinationDir -ChildPath $backupArchiveName
                Copy-Item -LiteralPath $archiveFullPath -Destination $backupArchivePath -Force
                Write-Log -Level 'WARNING' -Message ('Предыдущий архив сохранён в резервную копию: "{0}".' -f $backupArchivePath)
            }

            Move-Item -LiteralPath $tempArchivePath -Destination $archiveFullPath -Force
            $tempArchivePath = $null

            $finalArchiveInfo = Get-Item -LiteralPath $archiveFullPath
            $null = $createdArchivePaths.Add($finalArchiveInfo.FullName)
            $totalArchivesProcessed++
            $totalFilesArchived += $planFiles.Count

            Write-Log -Level 'INFO' -Message ('Архив успешно создан и проверен: "{0}" (формат: {1}, файлов: {2}, размер: {3} байт, сжатие: {4}).' -f $finalArchiveInfo.FullName, $resolvedArchiveKey, $planFiles.Count, $finalArchiveInfo.Length, $mxArg)

            # Очистка временных ресурсов текущей группы сразу после завершения
            if (-not [string]::IsNullOrWhiteSpace($listFilePath) -and (Test-Path -LiteralPath $listFilePath -PathType Leaf)) {
                Remove-Item -LiteralPath $listFilePath -Force -ErrorAction SilentlyContinue
                $listFilePath = $null
            }
            if (-not [string]::IsNullOrWhiteSpace($stagingDir) -and (Test-Path -LiteralPath $stagingDir -PathType Container)) {
                Remove-Item -LiteralPath $stagingDir -Recurse -Force -ErrorAction SilentlyContinue
                $stagingDir = $null
            }

            # 6. Удаление исходных файлов текущей группы (ТОЛЬКО если явно указан -RemoveSource и архив этой группы успешно проверен)
            if ($RemoveSource.IsPresent) {
                Write-Log -Level 'INFO' -Message ('Ключ -RemoveSource активен: удаление заархивированных исходных файлов группы "{0}" ({1} шт.)...' -f $plan.ArchiveFileName, $planFiles.Count)
                $groupDeletedCount = 0
                $groupDeleteErrors = 0
                $deleteProcessed = 0
                Write-ConsoleProgress -Stage 'Удаление исходных' -Processed 0 -Total $planTotalFiles -Detail $plan.ArchiveFileName -ExtraCounter $archiveExtraCounter -ForceRender

                foreach ($srcFile in $planFiles) {
                    $deleteProcessed++
                    # Защита: никогда не удалять созданный архив
                    if ($createdArchivePaths.Contains($srcFile.FullName)) {
                        Write-ConsoleProgress -Stage 'Удаление исходных' -Processed $deleteProcessed -Total $planTotalFiles -Detail $srcFile.Name -ExtraCounter $archiveExtraCounter
                        continue
                    }

                    try {
                        if (Test-Path -LiteralPath $srcFile.FullName -PathType Leaf) {
                            Remove-Item -LiteralPath $srcFile.FullName -Force -Confirm:$false
                            $groupDeletedCount++
                            Write-Log -Level 'DEBUG' -Message ('Удалён исходный файл: "{0}"' -f $srcFile.FullName)
                        }
                    }
                    catch {
                        $groupDeleteErrors++
                        Write-Log -Level 'WARNING' -Message ('Не удалось удалить исходный файл "{0}" после архивации: {1}' -f $srcFile.FullName, $_.Exception.Message)
                    }

                    Write-ConsoleProgress -Stage 'Удаление исходных' -Processed $deleteProcessed -Total $planTotalFiles -Detail $srcFile.Name -ExtraCounter $archiveExtraCounter
                }
                Complete-ConsoleProgress -Stage 'Удаление исходных' -Processed $groupDeletedCount -Total $planTotalFiles -Detail $plan.ArchiveFileName -ExtraCounter $archiveExtraCounter

                $totalFilesDeleted += $groupDeletedCount
                $totalDeleteErrors += $groupDeleteErrors

                if ($groupDeleteErrors -gt 0) {
                    Write-Log -Level 'WARNING' -Message ('Удаление файлов группы "{0}" завершено с предупреждениями: удалено {1} из {2} (ошибок: {3}).' -f $plan.ArchiveFileName, $groupDeletedCount, $planFiles.Count, $groupDeleteErrors)
                }
                else {
                    Write-Log -Level 'INFO' -Message ('Исходные файлы группы "{0}" успешно удалены после архивации: {1} шт.' -f $plan.ArchiveFileName, $groupDeletedCount)
                }
            }
        }
        else {
            if ($RemoveSource.IsPresent) {
                Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): архив "{0}" не создавался (файлов: {1}, подпапки: {2}), исходные файлы не удалялись.' -f $archiveFullPath, $planFiles.Count, $resolvedFolderSortBy)
            }
            else {
                Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): архив "{0}" не создавался (файлов: {1}, подпапки: {2}).' -f $archiveFullPath, $planFiles.Count, $resolvedFolderSortBy)
            }
        }
    }

    if (-not $WhatIfPreference -and $archivePlans.Count -gt 1) {
        if ($RemoveSource.IsPresent) {
            Write-Log -Level 'INFO' -Message ('Итог архивации: обработано архивов — {0}, заархивировано файлов — {1}, удалено исходных файлов — {2} (ошибок удаления: {3}).' -f $totalArchivesProcessed, $totalFilesArchived, $totalFilesDeleted, $totalDeleteErrors)
        }
        else {
            Write-Log -Level 'INFO' -Message ('Итог архивации: обработано архивов — {0}, заархивировано файлов — {1}.' -f $totalArchivesProcessed, $totalFilesArchived)
        }
    }
}
catch {
    Write-Log -Level 'ERROR' -Message ('Критическая ошибка выполнения: {0}' -f $_.Exception.Message)
    if ($exitCode -eq 0) {
        $exitCode = 1
    }
}
finally {
    Clear-ConsoleProgress

    if (-not [string]::IsNullOrWhiteSpace($listFilePath) -and (Test-Path -LiteralPath $listFilePath -PathType Leaf)) {
        Remove-Item -LiteralPath $listFilePath -Force -ErrorAction SilentlyContinue
    }

    if (-not [string]::IsNullOrWhiteSpace($stagingDir) -and (Test-Path -LiteralPath $stagingDir -PathType Container)) {
        Remove-Item -LiteralPath $stagingDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    if (-not [string]::IsNullOrWhiteSpace($tempArchivePath) -and (Test-Path -LiteralPath $tempArchivePath -PathType Leaf)) {
        Remove-Item -LiteralPath $tempArchivePath -Force -ErrorAction SilentlyContinue
    }

    if ($null -ne $mutex) {
        if ($hasHandle) {
            try {
                $mutex.ReleaseMutex()
            }
            catch {
                # Игнорируем ошибку освобождения мьютекса при завершении
            }
        }
        $mutex.Dispose()
    }
}

exit $exitCode
