#Requires -Version 5.1
<#
.SYNOPSIS
    Архивирует одну или несколько папок в архив выбранного формата (7z, zip, gzip, bzip2, xz, tar, wim) с именем папки по умолчанию, опциональной сортировкой по подпапкам с датой/названием (-SortByDate / -SortLabel), возможностью использовать дату в качестве имени архива (-DateAsName) или суффикса (-AppendDate), а также пакетной обработкой подпапок (-EachSubfolder).

.DESCRIPTION
    Название:           Archive-FoldersTo7z.ps1
    Назначение:         Надёжная архивация каталогов (с сохранением всей вложенной структуры и пустых подпапок).
                        По умолчанию создаёт архив с именем архивируемой папки (<ИмяПапки>.<ext>, например SiteA.7z).
                        Поддерживает:
                          - сортировку архивов по подпапкам с датой или пользовательским названием в -DestinationDir
                            (-SortByDate, -SortLabel, -CustomDate, -DateFormat, -DateHierarchy, -UseFolderDate);
                          - использование текущей или пользовательской даты в качестве имени архива (-DateAsName)
                            или добавление даты к имени архива (-AppendDate);
                          - задание собственного имени архива (-ArchiveName);
                          - архивацию одной папки, списка папок или всех дочерних папок (-EachSubfolder + -FolderFilter);
                          - исключение ненужных файлов и подпапок по маскам (-Exclude) и упаковку только содержимого (-ContentsOnly);
                          - выбор формата архива (-ArchiveType: 7z, zip, gzip -> .tar.gz, bzip2 -> .tar.bz2, xz -> .tar.xz, tar, wim)
                            и проверку допустимой степени сжатия (-CompressionLevel) с подсказками [ПОДСКАЗКА];
                          - безопасное копирование заблокированных файлов во временную область, пропуск символических ссылок/junctions,
                            проверку целостности (7z t), защиту от перезаписи (-Force / -Update), защиту от опасных путей,
                            удаление исходных папок после проверки (-RemoveSource), режим Dry Run (-WhatIf), консольную анимацию
                            с прогрессом в процентах и счётчиком файлов (-NoProgress для отключения), гибкое логирование
                            (-LogPath, -LogSplit None|Day|Hour, -LogMode Append|Overwrite, -LogRetentionDays) и справку (-Help).
    Поддерживаемая ОС:  Windows 10 / 11, Windows Server 2016 / 2019 / 2022 / 2025
                        (Windows PowerShell 5.1 и PowerShell 7+).
    Требования:         Установленный архиватор 7-Zip (7z.exe).
    Необходимые права:  Права на чтение исходных каталогов и запись в целевой каталог (для -RemoveSource — права на удаление исходных папок).

    Коды завершения:
      0 — Успешное выполнение (или вывод справки -Help / режим -WhatIf).
      1 — Ошибка чтения, создания или проверки целостности архива.
      2 — Исходный путь не указан / не найден, не является папкой или нет папок для архивации.
      3 — Не найден исполняемый файл 7z.exe.
      4 — Целевой архив (или один из целевых архивов) уже существует, а ключи -Force или -Update не указаны.
      5 — Другой экземпляр скрипта уже выполняется (блокировка мьютекса).
      6 — Недопустимое значение параметра, запрещённый системный/вложенный путь или коллизия имён архивов.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -Help

    Выводит подробную справку по всем параметрам, сценариям именования/сортировки, форматам архивов и примерам запуска.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups"

    Архивирует папку SiteA в D:\Backups\SiteA.7z (имя архива по умолчанию совпадает с именем папки).

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortByDate

    Архивирует папку SiteA в подпапку с текущей датой: D:\Backups\2026-11-26\SiteA.7z.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortByDate -SortLabel "Before_Update"

    Архивирует папку SiteA в подпапку со своим названием: D:\Backups\Before_Update\SiteA.7z.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -DateAsName

    Архивирует папку SiteA в архив с именем текущей даты: D:\Backups\2026-11-26.7z.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -DateAsName -CustomDate "2026-11-20"

    Архивирует папку SiteA в архив с указанной датой в имени: D:\Backups\2026-11-20.7z.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects" -EachSubfolder -DestinationDir "D:\Backups" -SortByDate -Exclude "node_modules",".git","*.tmp"

    Архивирует каждую подпапку в C:\Projects в отдельный архив внутри D:\Backups\2026-11-26\, исключая node_modules, .git и *.tmp.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $false, HelpMessage = 'Вывести подробную справку по использованию скрипта в консоль.')]
    [Alias('h', '?', 'Usage')]
    [switch]$Help,

    [Parameter(Mandatory = $false, HelpMessage = 'Путь к одной папке или массив путей к папкам для архивации.')]
    [Alias('Path', 'FolderPath')]
    [string[]]$SourcePath,

    [Parameter(Mandatory = $false, HelpMessage = 'Целевой каталог для сохранения архивов (по умолчанию — родительский каталог исходной папки).')]
    [Alias('DestDir', 'OutDir')]
    [string]$DestinationDir,

    [Parameter(Mandatory = $false, HelpMessage = 'Своё имя архива (для одной папки заменяет имя папки; для нескольких папок используется как префикс).')]
    [Alias('CustomName', 'Name')]
    [string]$ArchiveName,

    [Parameter(Mandatory = $false, HelpMessage = 'Раскладывать архивы в подпапку с датой (или названием из -SortLabel) внутри -DestinationDir.')]
    [Alias('ByDate', 'DateFolder')]
    [switch]$SortByDate,

    [Parameter(Mandatory = $false, HelpMessage = 'Своя дата или произвольное название подпапки сортировки внутри -DestinationDir (автоматически включает -SortByDate).')]
    [Alias('SortFolder', 'SortName')]
    [string]$SortLabel,

    [Parameter(Mandatory = $false, HelpMessage = 'Своя дата (например: 2026-11-20 или 20-11-2026) для -SortByDate, -DateAsName или -AppendDate вместо текущей даты.')]
    [Alias('Date', 'TargetDate', 'SortDate')]
    [string]$CustomDate,

    [Parameter(Mandatory = $false, HelpMessage = 'Пользовательский .NET-формат даты (например: yyyy-MM-dd, dd-MM-yyyy, yyyyMMdd, yyyy-MM). По умолчанию: yyyy-MM-dd.')]
    [Alias('DatePattern')]
    [string]$DateFormat,

    [Parameter(Mandatory = $false, HelpMessage = 'Структура подпапки сортировки при -SortByDate: Flat (по умолчанию), Year, Month, YearMonth, YearMonthDay.')]
    [Alias('SortLayout')]
    [string]$DateHierarchy = 'Flat',

    [Parameter(Mandatory = $false, HelpMessage = 'Использовать дату последнего изменения (LastWriteTime) каждой исходной папки вместо текущей даты.')]
    [switch]$UseFolderDate,

    [Parameter(Mandatory = $false, HelpMessage = 'Использовать дату (текущую или из -CustomDate) в качестве имени файла архива (например: 2026-11-26.7z).')]
    [Alias('UseDateAsName', 'DateName', 'NameByDate')]
    [switch]$DateAsName,

    [Parameter(Mandatory = $false, HelpMessage = 'Добавить дату (текущую или из -CustomDate) к имени файла архива через "_" (например: SiteA_2026-11-26.7z).')]
    [Alias('DateInName')]
    [switch]$AppendDate,

    [Parameter(Mandatory = $false, HelpMessage = 'Архивировать каждую дочернюю папку первого уровня внутри -SourcePath в отдельный архив.')]
    [Alias('Subfolders')]
    [switch]$EachSubfolder,

    [Parameter(Mandatory = $false, HelpMessage = 'Маска отбора подпапок в режиме -EachSubfolder (например: site_*, project_*). По умолчанию: *.')]
    [Alias('Filter')]
    [string]$FolderFilter = '*',

    [Parameter(Mandatory = $false, HelpMessage = 'Маски исключаемых файлов и подпапок (например: "node_modules",".git","*.tmp").')]
    [Alias('ExcludePattern')]
    [string[]]$Exclude,

    [Parameter(Mandatory = $false, HelpMessage = 'Упаковывать только содержимое папки без её корневого каталога внутри архива.')]
    [switch]$ContentsOnly,

    [Parameter(Mandatory = $false, HelpMessage = 'Формат создаваемого архива: 7z, zip, gzip (gz), bzip2 (bz2), xz, tar, wim. По умолчанию: 7z.')]
    [Alias('ArchiveFormat', 'Format', 'Type')]
    [string]$ArchiveType = '7z',

    [Parameter(Mandatory = $false, HelpMessage = 'Степень сжатия (зависит от формата архива; по умолчанию 9, для tar/wim — 0).')]
    [Alias('Mx', 'Level')]
    [object]$CompressionLevel = $null,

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

    [Parameter(Mandatory = $false, HelpMessage = 'Перезаписать существующий архив (с сохранением резервной копии _prev_HHmmss).')]
    [switch]$Force,

    [Parameter(Mandatory = $false, HelpMessage = 'Атомарно дополнить/обновить существующий архив (для 7z, zip, tar, wim).')]
    [switch]$Update,

    [Parameter(Mandatory = $false, HelpMessage = 'Удалить исходную папку после успешного создания и проверки целостности архива. По умолчанию папки НЕ удаляются.')]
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
$script:DefaultDateFormat = 'yyyy-MM-dd'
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

# Спецификация форматов архивов и допустимых степеней сжатия в 7-Zip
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
        Extension    = 'tar.gz'
        AllowedLevels = @(1, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $true
        Description  = 'Архив TAR + GZip (.tar.gz; не поддерживает уровень 0 и уровень 3)'
        LevelNames   = @{
            1 = 'Скоростное (Fastest)'
            5 = 'Нормальное (Normal)'
            7 = 'Максимальное (Maximum)'
            9 = 'Ультра — самое сильное сжатие (Ultra, по умолчанию)'
        }
    }
    'bzip2' = @{
        SevenZipType = 'bzip2'
        Extension    = 'tar.bz2'
        AllowedLevels = @(1, 3, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $true
        Description  = 'Архив TAR + BZip2 (.tar.bz2; не поддерживает уровень 0)'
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
        Extension    = 'tar.xz'
        AllowedLevels = @(0, 1, 3, 5, 7, 9)
        DefaultLevel = 9
        SingleStream = $true
        Description  = 'Архив TAR + XZ (.tar.xz, LZMA2)'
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
 СПРАВКА: Archive-FoldersTo7z.ps1 — Архивация папок с сортировкой по датам
================================================================================

НАЗНАЧЕНИЕ:
  Архивирует указанную папку, список папок или все дочерние подпапки (-EachSubfolder)
  в архив выбранного формата (по умолчанию 7z со сжатием 9 — Ultra).
  По умолчанию имя архива совпадает с именем архивируемой папки (SiteA -> SiteA.7z).
  Поддерживает:
    - раскладку архивов в подпапки по дате или своему названию (-SortByDate / -SortLabel);
    - использование даты (текущей или своей) в качестве имени архива (-DateAsName);
    - добавление даты к имени архива (-AppendDate) и задание своего имени (-ArchiveName);
    - исключение файлов/подпапок по маскам (-Exclude), проверку целостности (7z t),
      безопасное чтение занятых файлов, пропуск симлинков/junctions и режим -WhatIf.

СИНТАКСИС (PowerShell):
  .\Archive-FoldersTo7z.ps1 -SourcePath <путь[, путь2]> [-DestinationDir <папка>]
      [-ArchiveName <имя>] [-SortByDate] [-SortLabel <дата_или_название>]
      [-CustomDate <дата>] [-DateFormat <формат>]
      [-DateHierarchy <Flat|Year|Month|YearMonth|YearMonthDay>] [-UseFolderDate]
      [-DateAsName] [-AppendDate] [-EachSubfolder] [-FolderFilter <маска>]
      [-Exclude <маска1,маска2>] [-ContentsOnly]
      [-ArchiveType <формат>] [-CompressionLevel <уровень>]
      [-RemoveSource] [-Update | -Force]
      [-LogPath <путь>] [-LogSplit <None|Day|Hour>] [-LogMode <Append|Overwrite>]
      [-LogRetentionDays <N>] [-NoProgress] [-WhatIf]

  .\Archive-FoldersTo7z.ps1 -Help

СИНТАКСИС (BAT / CMD):
  Archive-FoldersTo7z.bat "SourcePath" ["DestinationDir"]
      [--name <имя>] [--sort-by-date] [--sort-label <название_или_дата>]
      [--date <дата>] [--date-format <формат>] [--date-hierarchy <режим>]
      [--use-folder-date] [--date-as-name] [--append-date]
      [--subfolders] [--folder-filter <маска>] [--exclude <маски>] [--contents-only]
      [--format <тип>] [--level <уровень>] [--log <путь>]
      [--log-split <none|day|hour>] [--log-mode <append|overwrite> | --log-overwrite]
      [--log-retention <N>] [--no-progress] [--force|--update|--whatif|--delete]

  Archive-FoldersTo7z.bat --help

ОСНОВНЫЕ ПАРАМЕТРЫ:
  -Help (-h)                 Показать эту справку и выйти (код 0).
  -SourcePath (-Path)        Путь к папке или массив путей к папкам (обязательный).
  -DestinationDir (-DestDir) Целевая папка для архивов (по умолчанию — родительский каталог источника).
  -ArchiveName (-Name)       Своё имя архива:
                               1 папка  -> заменяет имя (SiteA -> MyBackup.7z)
                               >1 папки -> добавляется префиксом (MyBackup_SiteA.7z)
  -SortByDate (-ByDate)      Включить сортировку архивов в подпапку по дате внутри -DestinationDir
                             (по умолчанию текущая дата в формате yyyy-MM-dd, напр. 2026-11-26\SiteA.7z).
  -SortLabel (-SortFolder)   Своя дата или произвольное название подпапки сортировки
                             (напр. "2026-11-20" или "Before_Update"). Автоматически включает -SortByDate.
  -CustomDate (-Date)        Своя дата (напр. "2026-11-20" или "20-11-2026") для -DateAsName,
                             -AppendDate и -SortByDate (если не указан -SortLabel).
  -DateFormat (-DatePattern) Пользовательский .NET-формат даты:
                               "yyyy-MM-dd" (по умолчанию), "dd-MM-yyyy", "yyyyMMdd", "yyyy-MM" и др.
  -DateHierarchy             Структура подпапки сортировки при -SortByDate:
  (-SortLayout)                Flat         — одна папка с датой (по умолчанию: 2026-11-26\)
                               Year         — год (2026\)
                               Month        — год-месяц (2026-11\)
                               YearMonth    — год\месяц (2026\11\)
                               YearMonthDay — год\месяц\день (2026\11\26\)
  -UseFolderDate             Брать дату изменения (LastWriteTime) исходной папки вместо текущей даты.
  -DateAsName (-DateName)    Сделать дату именем самого архива (напр. 2026-11-26.7z или 2026-11-20.7z).
                             В паре с -ArchiveName формирует "<ArchiveName>_<Дата>.<ext>".
  -AppendDate (-DateInName)  Дописать дату в конец имени архива (напр. SiteA_2026-11-26.7z).
  -EachSubfolder             Архивировать каждую дочернюю папку первого уровня внутри -SourcePath
  (-Subfolders)              в отдельный архив.
  -FolderFilter (-Filter)    Маска отбора подпапок при -EachSubfolder (по умолчанию: "*").
  -Exclude                   Маски исключаемых файлов/подпапок (напр. "node_modules",".git","*.tmp").
  -ContentsOnly              Упаковать только содержимое папки без корневой папки внутри архива.
  -ArchiveType (-Format)     Формат архива: 7z (по умолчанию), zip, gzip (gz), bzip2 (bz2), xz, tar, wim.
  -CompressionLevel (-Mx)    Степень сжатия (по умолчанию 9 — Ultra; для tar/wim — 0).
  -RemoveSource              Удалить исходную папку после создания и проверки целостности архива.
                             По умолчанию исходные папки НЕ удаляются.
  -Update                    Безопасно дополнить/обновить существующий архив (7z, zip, tar, wim).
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
  -SevenZipPath              Явный путь к исполняемому файлу 7z.exe.
  -NoProgress                Отключить консольную анимацию, счётчик файлов и шкалу прогресса.
  -WhatIf                    Режим предварительного просмотра (Dry Run) без записи на диск.

ПОДДЕРЖИВАЕМЫЕ ФОРМАТЫ И СТЕПЕНИ СЖАТИЯ:
  +-------------+------------+-------------------------+--------------+
  | Тип архива  | Расширение | Допустимые уровни (-Mx) | По умолчанию |
  +-------------+------------+-------------------------+--------------+
  | 7z          | .7z        | 0, 1, 3, 5, 7, 9        | 9 (Ultra)    |
  | zip         | .zip       | 0, 1, 3, 5, 7, 9        | 9 (Ultra)    |
  | gzip (gz)   | .tar.gz    | 1, 5, 7, 9              | 9 (Ultra)    |
  | bzip2 (bz2) | .tar.bz2   | 1, 3, 5, 7, 9           | 9 (Ultra)    |
  | xz          | .tar.xz    | 0, 1, 3, 5, 7, 9        | 9 (Ultra)    |
  | tar         | .tar       | только 0 (без сжатия)   | 0 (Copy)     |
  | wim         | .wim       | только 0 (без сжатия)   | 0 (Copy)     |
  +-------------+------------+-------------------------+--------------+

КОДЫ ВОЗВРАТА:
  0 — Успех (или -Help / -WhatIf)
  1 — Ошибка чтения, упаковки или проверки целостности архива
  2 — Не указан/не найден -SourcePath, путь не является папкой или нет папок/данных для архивации
  3 — Не найден архиватор 7z.exe
  4 — Целевой архив (или один из архивов) уже существует (нужен -Update или -Force)
  5 — Параллельный запуск заблокирован мьютексом
  6 — Недопустимый параметр, запрещённый системный/вложенный путь или коллизия имён архивов

ПРИМЕРЫ ЗАПУСКА:
  1) Архивировать папку с её собственным именем (по умолчанию):
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups"
     -> D:\Backups\SiteA.7z

  2) Архивировать папку в подпапку с текущей датой:
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortByDate
     -> D:\Backups\2026-11-26\SiteA.7z

  3) Архивировать папку в подпапку со своей датой или своим названием:
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortByDate -SortLabel "Before_Update"
     -> D:\Backups\Before_Update\SiteA.7z

  4) Имя архива = текущая дата (или своя дата):
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -DateAsName
     -> D:\Backups\2026-11-26.7z
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -DateAsName -CustomDate "2026-11-20"
     -> D:\Backups\2026-11-20.7z

  5) Своё имя архива + подпапка сортировки:
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortLabel "SiteA" -DateAsName
     -> D:\Backups\SiteA\2026-11-26.7z

  6) Пакетная архивация всех подпапок в подпапку с текущей датой и исключениями:
     .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects" -EachSubfolder -DestinationDir "D:\Backups" -SortByDate -Exclude "node_modules",".git","*.tmp"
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
        '7z'      { return '7z' }
        '7zip'    { return '7z' }
        'zip'     { return 'zip' }
        'gzip'    { return 'gzip' }
        'gz'      { return 'gzip' }
        'targz'   { return 'gzip' }
        'tar.gz'  { return 'gzip' }
        'tgz'     { return 'gzip' }
        'bzip2'   { return 'bzip2' }
        'bz2'     { return 'bzip2' }
        'tarbz2'  { return 'bzip2' }
        'tar.bz2' { return 'bzip2' }
        'tbz2'    { return 'bzip2' }
        'xz'      { return 'xz' }
        'tarxz'   { return 'xz' }
        'tar.xz'  { return 'xz' }
        'txz'     { return 'xz' }
        'tar'     { return 'tar' }
        'wim'     { return 'wim' }
        default   { return $null }
    }
}

function Resolve-DateHierarchyMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputHierarchy
    )

    if ([string]::IsNullOrWhiteSpace($InputHierarchy)) {
        return 'Flat'
    }

    $cleaned = $InputHierarchy.Trim().ToLowerInvariant()
    switch ($cleaned) {
        'flat'           { return 'Flat' }
        'none'           { return 'Flat' }
        'single'         { return 'Flat' }
        'day'            { return 'Flat' }
        'year'           { return 'Year' }
        'y'              { return 'Year' }
        'month'          { return 'Month' }
        'm'              { return 'Month' }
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

function Test-ValidPathSegment {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$CandidateName,

        [Parameter(Mandatory = $true)]
        [string]$ParameterLabel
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
            Reason    = ('Значение параметра {0} не должно начинаться или заканчиваться пробелами.' -f $ParameterLabel)
        }
    }

    if ($trimmed.Contains('..')) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = ('Значение параметра {0} не должно содержать последовательность "..".' -f $ParameterLabel)
        }
    }

    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    if ($trimmed.IndexOfAny($invalidChars) -ge 0) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = ('Значение параметра {0} содержит запрещённые в Windows символы (\ / : * ? " < > |).' -f $ParameterLabel)
        }
    }

    if ($trimmed.StartsWith('.') -or $trimmed.EndsWith('.')) {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = ('Значение параметра {0} не должно начинаться или заканчиваться точкой.' -f $ParameterLabel)
        }
    }

    if ($trimmed -imatch '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') {
        return @{
            IsValid   = $false
            Sanitized = ''
            Reason    = ('Значение "{0}" для параметра {1} является зарезервированным именем устройства Windows.' -f $trimmed, $ParameterLabel)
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

function Resolve-ParsedDateOrLabel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$RawValue
    )

    $trimmed = $RawValue.Trim()
    $exactFormats = @(
        'yyyy-MM-dd',
        'yyyy.MM.dd',
        'yyyy/MM/dd',
        'yyyyMMdd',
        'dd-MM-yyyy',
        'dd.MM.yyyy',
        'dd/MM/yyyy',
        'yyyy-MM-dd_HH-mm-ss',
        'yyyy-MM-dd HH:mm:ss',
        'dd.MM.yyyy HH:mm:ss',
        'yyyy-MM',
        'MM-yyyy',
        'yyyy'
    )

    $parsedDate = [datetime]::MinValue
    foreach ($fmt in $exactFormats) {
        if ([datetime]::TryParseExact($trimmed, $fmt, $script:InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsedDate)) {
            return @{
                IsDate     = $true
                ParsedDate = $parsedDate
                RawValue   = $trimmed
            }
        }
    }

    return @{
        IsDate     = $false
        ParsedDate = $null
        RawValue   = $trimmed
    }
}

function Join-NameParts {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$First,

        [Parameter(Mandatory = $true)]
        [string]$Second
    )

    if ([string]::IsNullOrWhiteSpace($First)) {
        return $Second
    }
    if ([string]::IsNullOrWhiteSpace($Second)) {
        return $First
    }

    if ($First.EndsWith('_') -or $First.EndsWith('-') -or $First.EndsWith('.')) {
        return ('{0}{1}' -f $First, $Second)
    }

    return ('{0}_{1}' -f $First, $Second)
}

function Get-DateHierarchyRelativePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [datetime]$TargetDate,

        [Parameter(Mandatory = $true)]
        [string]$HierarchyMode,

        [Parameter(Mandatory = $true)]
        [string]$FlatDateStamp
    )

    switch ($HierarchyMode) {
        'Flat' {
            return $FlatDateStamp
        }
        'Year' {
            return $TargetDate.ToString('yyyy', $script:InvariantCulture)
        }
        'Month' {
            return $TargetDate.ToString('yyyy-MM', $script:InvariantCulture)
        }
        'YearMonth' {
            return (Join-Path -Path $TargetDate.ToString('yyyy', $script:InvariantCulture) -ChildPath $TargetDate.ToString('MM', $script:InvariantCulture))
        }
        'YearMonthDay' {
            $ym = Join-Path -Path $TargetDate.ToString('yyyy', $script:InvariantCulture) -ChildPath $TargetDate.ToString('MM', $script:InvariantCulture)
            return (Join-Path -Path $ym -ChildPath $TargetDate.ToString('dd', $script:InvariantCulture))
        }
        default {
            return $FlatDateStamp
        }
    }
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

function Get-NormalizedFullPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$RawPath
    )

    $full = [System.IO.Path]::GetFullPath($RawPath)
    if ($full.Length -gt 3) {
        $full = $full.TrimEnd('\', '/')
    }
    return $full
}

function Test-IsProtectedSystemPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FullPath
    )

    $normalized = (Get-NormalizedFullPath -RawPath $FullPath).TrimEnd('\')

    # Корень локального диска (например C:) или корень UNC-шары (\\server\share)
    if ($normalized -match '^[A-Za-z]:$' -or $normalized -match '^\\\\[^\\]+\\[^\\]+$') {
        return $true
    }

    $protectedSet = New-Object System.Collections.Generic.List[string]
    $candidates = @(
        $env:SystemDrive,
        $env:SystemRoot,
        $env:ProgramFiles,
        ${env:ProgramFiles(x86)},
        $env:ProgramData,
        $env:USERPROFILE
    )

    if (-not [string]::IsNullOrWhiteSpace($env:SystemDrive)) {
        $candidates += (Join-Path -Path ($env:SystemDrive + '\') -ChildPath 'Users')
    }

    foreach ($cand in $candidates) {
        if (-not [string]::IsNullOrWhiteSpace($cand)) {
            $cleanCand = $cand.TrimEnd('\')
            if (-not [string]::IsNullOrWhiteSpace($cleanCand)) {
                $protectedSet.Add($cleanCand)
            }
        }
    }

    foreach ($p in $protectedSet) {
        if ($normalized.Equals($p, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }

    return $false
}

function Test-PathIsSameOrChild {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ParentPath,

        [Parameter(Mandatory = $true)]
        [string]$CandidatePath
    )

    $normParent = (Get-NormalizedFullPath -RawPath $ParentPath).TrimEnd('\')
    $normCand = (Get-NormalizedFullPath -RawPath $CandidatePath).TrimEnd('\')

    if ($normCand.Equals($normParent, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    $prefix = $normParent + '\'
    return $normCand.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)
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

            $stagedItem = Get-Item -LiteralPath $DestinationPath -Force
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

function Test-ItemMatchesExclude {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ItemName,

        [Parameter(Mandatory = $true)]
        [string]$RelativePath,

        [Parameter(Mandatory = $false)]
        [string[]]$ExcludePatterns
    )

    if ($null -eq $ExcludePatterns -or $ExcludePatterns.Count -eq 0) {
        return $false
    }

    $normalizedRel = $RelativePath.Replace('/', '\')
    foreach ($pattern in $ExcludePatterns) {
        if ([string]::IsNullOrWhiteSpace($pattern)) {
            continue
        }
        $cleanPattern = $pattern.Trim().Replace('/', '\')
        if ($ItemName -like $cleanPattern -or $normalizedRel -like $cleanPattern) {
            return $true
        }
    }

    return $false
}

function Get-FolderFileCountForProgress {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.DirectoryInfo]$SourceDirInfo,

        [Parameter(Mandatory = $false)]
        [string[]]$ExcludePatterns,

        [Parameter(Mandatory = $false)]
        [string]$ExtraCounter = ''
    )

    $count = 0
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue([PSCustomObject]@{
        SrcDir = $SourceDirInfo
        RelDir = ''
    })

    Write-ConsoleProgress -Stage 'Сканирование папки' -Processed 0 -Detail $SourceDirInfo.Name -ExtraCounter $ExtraCounter -ForceRender

    while ($queue.Count -gt 0) {
        $current = $queue.Dequeue()
        $children = @(Get-ChildItem -LiteralPath $current.SrcDir.FullName -Force -ErrorAction Stop)

        foreach ($child in $children) {
            $childRelPath = if ([string]::IsNullOrWhiteSpace($current.RelDir)) {
                $child.Name
            }
            else {
                Join-Path -Path $current.RelDir -ChildPath $child.Name
            }

            if (Test-ItemMatchesExclude -ItemName $child.Name -RelativePath $childRelPath -ExcludePatterns $ExcludePatterns) {
                continue
            }

            if (($child.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                continue
            }

            if ($child.PSIsContainer) {
                $queue.Enqueue([PSCustomObject]@{
                    SrcDir = [System.IO.DirectoryInfo]$child
                    RelDir = $childRelPath
                })
            }
            else {
                $count++
                Write-ConsoleProgress -Stage 'Сканирование папки' -Processed $count -Detail $childRelPath -ExtraCounter $ExtraCounter
            }
        }
    }

    Complete-ConsoleProgress -Stage 'Сканирование папки' -Processed $count -Total $count -Detail $SourceDirInfo.Name -ExtraCounter $ExtraCounter
    return $count
}

function Copy-FolderTreeToStaging {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.DirectoryInfo]$SourceDirInfo,

        [Parameter(Mandatory = $true)]
        [string]$TargetDirPath,

        [Parameter(Mandatory = $false)]
        [string[]]$ExcludePatterns,

        [Parameter(Mandatory = $true)]
        [int]$MaxRetries,

        [Parameter(Mandatory = $true)]
        [int]$DelayMs,

        [Parameter(Mandatory = $false)]
        [int]$TotalFilesEstimate = -1,

        [Parameter(Mandatory = $false)]
        [string]$ExtraCounter = ''
    )

    if (-not (Test-Path -LiteralPath $TargetDirPath -PathType Container)) {
        $null = New-Item -Path $TargetDirPath -ItemType Directory -Force
    }

    $stats = @{
        FilesCopied         = 0
        EmptyFiles          = 0
        SubdirsCreated      = 0
        ExcludedItems       = 0
        SkippedReparseItems = 0
    }

    $queue = New-Object System.Collections.Queue
    $queue.Enqueue([PSCustomObject]@{
        SrcDir = $SourceDirInfo
        DstDir = $TargetDirPath
        RelDir = ''
    })

    if ($TotalFilesEstimate -ge 0) {
        Write-ConsoleProgress -Stage 'Подготовка' -Processed 0 -Total $TotalFilesEstimate -Detail $SourceDirInfo.Name -ExtraCounter $ExtraCounter -ForceRender
    }

    while ($queue.Count -gt 0) {
        $current = $queue.Dequeue()
        $children = @(Get-ChildItem -LiteralPath $current.SrcDir.FullName -Force -ErrorAction Stop)

        foreach ($child in $children) {
            $childRelPath = if ([string]::IsNullOrWhiteSpace($current.RelDir)) {
                $child.Name
            }
            else {
                Join-Path -Path $current.RelDir -ChildPath $child.Name
            }

            if (Test-ItemMatchesExclude -ItemName $child.Name -RelativePath $childRelPath -ExcludePatterns $ExcludePatterns) {
                $stats.ExcludedItems++
                Write-Log -Level 'DEBUG' -Message ('Исключён элемент по фильтру -Exclude: "{0}"' -f $childRelPath)
                continue
            }

            # Защита от зацикливания на символических ссылках и точках соединения (ReparsePoint)
            if (($child.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                $stats.SkippedReparseItems++
                Write-Log -Level 'WARNING' -Message ('Пропущена символическая ссылка / junction (ReparsePoint): "{0}"' -f $child.FullName)
                continue
            }

            $destChildPath = Join-Path -Path $current.DstDir -ChildPath $child.Name

            if ($child.PSIsContainer) {
                if (-not (Test-Path -LiteralPath $destChildPath -PathType Container)) {
                    $null = New-Item -Path $destChildPath -ItemType Directory -Force
                }
                $stats.SubdirsCreated++
                $queue.Enqueue([PSCustomObject]@{
                    SrcDir = [System.IO.DirectoryInfo]$child
                    DstDir = $destChildPath
                    RelDir = $childRelPath
                })
            }
            else {
                $fileInfo = [System.IO.FileInfo]$child
                if ($fileInfo.Length -eq 0) {
                    $stats.EmptyFiles++
                    Write-Log -Level 'WARNING' -Message ('Обнаружен пустой файл (0 байт): "{0}". Файл будет включён в архив.' -f $fileInfo.FullName)
                }

                $null = Copy-FileWithSharedLockRetry -SourceFile $fileInfo -DestinationPath $destChildPath -MaxRetries $MaxRetries -DelayMs $DelayMs
                $stats.FilesCopied++
                $effectiveTotal = if ($TotalFilesEstimate -gt 0) { [Math]::Max($TotalFilesEstimate, $stats.FilesCopied) } else { $TotalFilesEstimate }
                Write-ConsoleProgress -Stage 'Подготовка' -Processed $stats.FilesCopied -Total $effectiveTotal -Detail $childRelPath -ExtraCounter $ExtraCounter
            }
        }
    }

    $finalTotal = if ($TotalFilesEstimate -ge 0) { [Math]::Max($TotalFilesEstimate, $stats.FilesCopied) } else { $stats.FilesCopied }
    Complete-ConsoleProgress -Stage 'Подготовка' -Processed $stats.FilesCopied -Total $finalTotal -Detail $SourceDirInfo.Name -ExtraCounter $ExtraCounter

    return $stats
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

# Проверка вызова справки (-Help, --help, -h, /?)
if ($Help.IsPresent -or ($null -ne $SourcePath -and $SourcePath.Count -eq 1 -and $SourcePath[0] -in @('--help', '-h', '/?', '/help'))) {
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
    [Console]::Error.WriteLine('  .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -LogPath "C:\Logs\folders.log" -LogSplit Day')
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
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
    [Console]::Error.WriteLine('  .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -LogPath "C:\Logs\folders.log" -LogMode Overwrite')
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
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
        [Console]::Error.WriteLine('  .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -LogPath "C:\Logs\folders.log" -LogSplit Day -LogRetentionDays 14')
        [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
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
$cleanSourcePaths = New-Object System.Collections.Generic.List[string]
if ($null -ne $SourcePath) {
    foreach ($sp in $SourcePath) {
        if (-not [string]::IsNullOrWhiteSpace($sp)) {
            $cleanSourcePaths.Add($sp.Trim())
        }
    }
}

if ($cleanSourcePaths.Count -eq 0) {
    Write-Log -Level 'ERROR' -Message 'Не указан обязательный параметр -SourcePath (путь к папке для архивации).'
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите путь к папке для архивации, например:')
    [Console]::Error.WriteLine('  .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups"')
    [Console]::Error.WriteLine('  .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortByDate')
    [Console]::Error.WriteLine('  .\Archive-FoldersTo7z.ps1 -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -DateAsName')
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
    exit 2
}

# 0.1. Валидация типа архива (-ArchiveType)
$resolvedArchiveKey = Resolve-ArchiveTypeKey -InputType $ArchiveType
if ([string]::IsNullOrWhiteSpace($resolvedArchiveKey)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый тип архива (-ArchiveType): "{0}".' -f $ArchiveType)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Поддерживаемые типы архивов (-ArchiveType):')
    foreach ($key in $script:ArchiveFormatSpecs.Keys) {
        $specItem = $script:ArchiveFormatSpecs[$key]
        $levelsStr = $specItem.AllowedLevels -join ', '
        [Console]::Error.WriteLine(('  - {0,-6} (.{1,-7}) : уровни [{2}] (по умолчанию: {3}) — {4}' -f $key, $specItem.Extension, $levelsStr, $specItem.DefaultLevel, $specItem.Description))
    }
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -ArchiveType "7z" -CompressionLevel 9' -f $cleanSourcePaths[0]))
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
    exit 6
}

$archiveSpec = $script:ArchiveFormatSpecs[$resolvedArchiveKey]
$allowedLevels = [int[]]$archiveSpec.AllowedLevels

# 0.2. Валидация степени сжатия (-CompressionLevel)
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
        [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -ArchiveType "{1}" -CompressionLevel {2}' -f $cleanSourcePaths[0], $resolvedArchiveKey, $archiveSpec.DefaultLevel))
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
            [Console]::Error.WriteLine(('Как исправить: формат "{0}" является контейнером без сжатия. Укажите -CompressionLevel 0 или выберите 7z / zip:' -f $resolvedArchiveKey))
            [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -ArchiveType "{1}" -CompressionLevel 0' -f $cleanSourcePaths[0], $resolvedArchiveKey))
        }
        else {
            [Console]::Error.WriteLine(('Как исправить: замените -CompressionLevel {0} на ближайшее допустимое значение {1} (или максимум {2}):' -f $parsedLevel, $nearestLevel, $archiveSpec.DefaultLevel))
            [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -ArchiveType "{1}" -CompressionLevel {2}' -f $cleanSourcePaths[0], $resolvedArchiveKey, $nearestLevel))
        }
        [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
        exit 6
    }

    $effectiveCompressionLevel = $parsedLevel
}

# 0.3. Валидация структуры иерархии дат (-DateHierarchy)
$resolvedDateHierarchy = Resolve-DateHierarchyMode -InputHierarchy $DateHierarchy
if ([string]::IsNullOrWhiteSpace($resolvedDateHierarchy)) {
    Write-Log -Level 'ERROR' -Message ('Указан неподдерживаемый режим иерархии дат (-DateHierarchy): "{0}".' -f $DateHierarchy)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -DateHierarchy (для -SortByDate):')
    [Console]::Error.WriteLine('  - Flat         : одна папка с датой (по умолчанию, напр. 2026-11-26\)')
    [Console]::Error.WriteLine('  - Year         : папка года (2026\)')
    [Console]::Error.WriteLine('  - Month        : папка год-месяц (2026-11\)')
    [Console]::Error.WriteLine('  - YearMonth    : вложенная структура год\месяц (2026\11\)')
    [Console]::Error.WriteLine('  - YearMonthDay : вложенная структура год\месяц\день (2026\11\26\)')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -SortByDate -DateHierarchy YearMonth' -f $cleanSourcePaths[0]))
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
    exit 6
}

# 0.4. Валидация пользовательского имени архива (-ArchiveName)
$archiveNameCheck = Test-ValidPathSegment -CandidateName $ArchiveName -ParameterLabel '-ArchiveName'
if (-not $archiveNameCheck.IsValid) {
    Write-Log -Level 'ERROR' -Message ('Недопустимое имя архива (-ArchiveName): "{0}". {1}' -f $ArchiveName, $archiveNameCheck.Reason)
    [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите корректное имя без символов \ / : * ? " < > | и без точек/пробелов по краям.')
    [Console]::Error.WriteLine('Пример исправления:')
    [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -ArchiveName "SiteA_Backup"' -f $cleanSourcePaths[0]))
    [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
    exit 6
}
$sanitizedArchiveName = $archiveNameCheck.Sanitized

# 0.5. Валидация пользовательского формата даты (-DateFormat)
$dateFormatExplicitlyProvided = -not [string]::IsNullOrWhiteSpace($DateFormat)
$effectiveDateFormat = $script:DefaultDateFormat
if ($dateFormatExplicitlyProvided) {
    $dateFormatCheck = Test-ValidDateFormat -FormatString $DateFormat
    if (-not $dateFormatCheck.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимый формат даты (-DateFormat): "{0}". {1}' -f $DateFormat, $dateFormatCheck.Reason)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Рекомендуемые форматы даты (-DateFormat):')
        [Console]::Error.WriteLine('  - yyyy-MM-dd  (например: 2026-11-26) — по умолчанию (удобно сортируется в Проводнике)')
        [Console]::Error.WriteLine('  - dd-MM-yyyy  (например: 26-11-2026)')
        [Console]::Error.WriteLine('  - yyyyMMdd    (например: 20261126)')
        [Console]::Error.WriteLine('  - yyyy-MM     (например: 2026-11)')
        [Console]::Error.WriteLine('Пример исправления:')
        [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -SortByDate -DateFormat "yyyy-MM-dd"' -f $cleanSourcePaths[0]))
        [Console]::Error.WriteLine('Для просмотра полной справки запустите: .\Archive-FoldersTo7z.ps1 -Help')
        exit 6
    }
    $effectiveDateFormat = $DateFormat
}

# 0.6. Валидация пользовательской даты (-CustomDate) и названия подпапки сортировки (-SortLabel)
$customDateInfo = $null
if (-not [string]::IsNullOrWhiteSpace($CustomDate)) {
    $parsedCustomDate = Resolve-ParsedDateOrLabel -RawValue $CustomDate
    if ($parsedCustomDate.IsDate) {
        # Если пользователь указал дату со слэшами (напр. 20/11/2026) или явно задал -DateFormat, форматируем её
        $rawHasInvalidChars = $parsedCustomDate.RawValue.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0
        $displayStamp = if ($dateFormatExplicitlyProvided -or $rawHasInvalidChars) {
            $parsedCustomDate.ParsedDate.ToString($effectiveDateFormat, $script:InvariantCulture)
        }
        else {
            $parsedCustomDate.RawValue
        }
        $customDateInfo = @{
            IsDate       = $true
            ParsedDate   = $parsedCustomDate.ParsedDate
            DisplayStamp = $displayStamp
        }
    }
    else {
        $customDateCheck = Test-ValidPathSegment -CandidateName $CustomDate -ParameterLabel '-CustomDate'
        if (-not $customDateCheck.IsValid) {
            Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -CustomDate: "{0}". {1}' -f $CustomDate, $customDateCheck.Reason)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите дату в формате yyyy-MM-dd (напр. "2026-11-20"), dd-MM-yyyy ("20-11-2026") или безопасную текстовую метку без спецсимволов.')
            [Console]::Error.WriteLine('Пример исправления:')
            [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -DateAsName -CustomDate "2026-11-20"' -f $cleanSourcePaths[0]))
            exit 6
        }
        $customDateInfo = @{
            IsDate       = $false
            ParsedDate   = $null
            DisplayStamp = $customDateCheck.Sanitized
        }
    }
}

$sortLabelInfo = $null
$effectiveSortByDate = $SortByDate.IsPresent
if (-not [string]::IsNullOrWhiteSpace($SortLabel)) {
    $parsedSortLabel = Resolve-ParsedDateOrLabel -RawValue $SortLabel
    if ($parsedSortLabel.IsDate) {
        $rawHasInvalidChars = $parsedSortLabel.RawValue.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0
        $labelStamp = if ($dateFormatExplicitlyProvided -or $rawHasInvalidChars) {
            $parsedSortLabel.ParsedDate.ToString($effectiveDateFormat, $script:InvariantCulture)
        }
        else {
            $parsedSortLabel.RawValue
        }
        $sortLabelInfo = @{
            IsDate       = $true
            ParsedDate   = $parsedSortLabel.ParsedDate
            DisplayStamp = $labelStamp
        }
    }
    else {
        $sortLabelCheck = Test-ValidPathSegment -CandidateName $SortLabel -ParameterLabel '-SortLabel'
        if (-not $sortLabelCheck.IsValid) {
            Write-Log -Level 'ERROR' -Message ('Недопустимое название подпапки сортировки (-SortLabel): "{0}". {1}' -f $SortLabel, $sortLabelCheck.Reason)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите дату (напр. "2026-11-20") или безопасное имя подпапки (напр. "Before_Update") без символов \ / : * ? " < > |.')
            [Console]::Error.WriteLine('Пример исправления:')
            [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -SortByDate -SortLabel "Before_Update"' -f $cleanSourcePaths[0]))
            exit 6
        }
        $sortLabelInfo = @{
            IsDate       = $false
            ParsedDate   = $null
            DisplayStamp = $sortLabelCheck.Sanitized
        }
    }
    $effectiveSortByDate = $true
}

# Проверка совместимости -DateHierarchy != Flat с текстовой меткой (не датой)
if ($effectiveSortByDate -and $resolvedDateHierarchy -ne 'Flat') {
    if ($null -ne $sortLabelInfo -and -not $sortLabelInfo.IsDate) {
        Write-Log -Level 'ERROR' -Message ('Режим -DateHierarchy "{0}" требует дату, но в -SortLabel указано текстовое название "{1}".' -f $resolvedDateHierarchy, $sortLabelInfo.DisplayStamp)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Для произвольного названия подпапки используйте -DateHierarchy Flat (по умолчанию), либо укажите дату в -SortLabel (например "2026-11-20").')
        [Console]::Error.WriteLine('Пример исправления:')
        [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -SortByDate -SortLabel "{1}"' -f $cleanSourcePaths[0], $sortLabelInfo.DisplayStamp))
        exit 6
    }
    if ($null -eq $sortLabelInfo -and $null -ne $customDateInfo -and -not $customDateInfo.IsDate) {
        Write-Log -Level 'ERROR' -Message ('Режим -DateHierarchy "{0}" требует дату, но в -CustomDate указано текстовое значение "{1}".' -f $resolvedDateHierarchy, $customDateInfo.DisplayStamp)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите корректную дату (например "2026-11-20") или используйте -DateHierarchy Flat.')
        [Console]::Error.WriteLine('Пример исправления:')
        [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -SortByDate -CustomDate "2026-11-20" -DateHierarchy {1}' -f $cleanSourcePaths[0], $resolvedDateHierarchy))
        exit 6
    }
}

# Нормализация списка масок -Exclude (поддержка передачи как массивом, так и строкой через запятую/точку с запятой)
$normalizedExcludePatterns = New-Object System.Collections.Generic.List[string]
if ($null -ne $Exclude) {
    foreach ($exItem in $Exclude) {
        if ([string]::IsNullOrWhiteSpace($exItem)) {
            continue
        }
        foreach ($part in ($exItem -split '[,;]')) {
            $trimmedPart = $part.Trim()
            if (-not [string]::IsNullOrWhiteSpace($trimmedPart)) {
                $normalizedExcludePatterns.Add($trimmedPart)
            }
        }
    }
}

$mutexName = 'Global\ShellKit_ArchiveFoldersTo7z_Lock'
$mutex = $null
$hasHandle = $false
$tempArchivePath = $null
$intermediateTarPath = $null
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
        $mutex = New-Object System.Threading.Mutex($false, 'Local\ShellKit_ArchiveFoldersTo7z_Lock')
        $hasHandle = $mutex.WaitOne(0, $false)
    }

    if (-not $hasHandle) {
        Write-Log -Level 'ERROR' -Message 'Другой экземпляр скрипта Archive-FoldersTo7z уже выполняется. Завершение работы.'
        $exitCode = 5
        exit $exitCode
    }

    $nameLogLabel = if ([string]::IsNullOrWhiteSpace($sanitizedArchiveName)) { '(имя папки)' } else { $sanitizedArchiveName }
    $sortFolderLogLabel = if ($effectiveSortByDate) {
        if ($null -ne $sortLabelInfo) { $sortLabelInfo.DisplayStamp }
        elseif ($null -ne $customDateInfo) { $customDateInfo.DisplayStamp }
        elseif ($UseFolderDate.IsPresent) { '(LastWriteTime папки)' }
        else { '(текущая дата)' }
    }
    else { '(выкл)' }

    Write-Log -Level 'INFO' -Message ('Запуск архивации папок. Источников: {0}, EachSubfolder: {1}, Формат: "{2}" (.{3}), Сжатие: {4}, Имя: {5}, DateAsName: {6}, AppendDate: {7}, SortByDate: {8} ({9}, иерархия: {10}), Удаление исходных: {11}' -f $cleanSourcePaths.Count, $EachSubfolder.IsPresent, $resolvedArchiveKey, $archiveSpec.Extension, $effectiveCompressionLevel, $nameLogLabel, $DateAsName.IsPresent, $AppendDate.IsPresent, $effectiveSortByDate, $sortFolderLogLabel, $resolvedDateHierarchy, $RemoveSource.IsPresent)

    if (-not $SortByDate.IsPresent -and $null -ne $sortLabelInfo) {
        Write-Log -Level 'INFO' -Message ('Указан параметр -SortLabel "{0}": сортировка в подпапку автоматически активирована.' -f $sortLabelInfo.DisplayStamp)
    }

    # 1. Разрешение списка папок для архивации и проверка безопасности путей
    $foldersToArchive = New-Object System.Collections.Generic.List[object]
    $seenSourceDirs = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($rawSource in $cleanSourcePaths) {
        if (-not (Test-Path -LiteralPath $rawSource)) {
            Write-Log -Level 'ERROR' -Message ('Указанный исходный путь не существует: "{0}"' -f $rawSource)
            $exitCode = 2
            exit $exitCode
        }

        $sourceItem = Get-Item -LiteralPath $rawSource -Force
        if (-not $sourceItem.PSIsContainer) {
            Write-Log -Level 'ERROR' -Message ('Указанный путь "{0}" является файлом, а не папкой.' -f $sourceItem.FullName)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Скрипт Archive-FoldersTo7z.ps1 предназначен для архивации папок. Для архивации отдельных файлов используйте Archive-FilesTo7z.ps1.')
            $exitCode = 2
            exit $exitCode
        }

        if ($EachSubfolder.IsPresent) {
            $filterMask = if ([string]::IsNullOrWhiteSpace($FolderFilter)) { '*' } else { $FolderFilter.Trim() }
            $childDirs = @(
                Get-ChildItem -LiteralPath $sourceItem.FullName -Directory -Force |
                    Where-Object { $_.Name -like $filterMask } |
                    Sort-Object -Property Name
            )

            if ($childDirs.Count -eq 0) {
                Write-Log -Level 'ERROR' -Message ('В каталоге "{0}" не найдено дочерних папок, соответствующих фильтру "{1}".' -f $sourceItem.FullName, $filterMask)
                $exitCode = 2
                exit $exitCode
            }

            foreach ($childDir in $childDirs) {
                if (($childDir.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                    Write-Log -Level 'WARNING' -Message ('Пропущена дочерняя ссылка / junction (ReparsePoint): "{0}"' -f $childDir.FullName)
                    continue
                }

                if ($seenSourceDirs.Add($childDir.FullName)) {
                    $foldersToArchive.Add([PSCustomObject]@{
                        DirectoryInfo      = [System.IO.DirectoryInfo]$childDir
                        DefaultDestination = $sourceItem.FullName
                    })
                }
            }
        }
        else {
            if ($seenSourceDirs.Add($sourceItem.FullName)) {
                $parentDir = Split-Path -Path $sourceItem.FullName -Parent
                $foldersToArchive.Add([PSCustomObject]@{
                    DirectoryInfo      = [System.IO.DirectoryInfo]$sourceItem
                    DefaultDestination = $parentDir
                })
            }
        }
    }

    if ($foldersToArchive.Count -eq 0) {
        Write-Log -Level 'ERROR' -Message 'Не найдено подходящих папок для архивации.'
        $exitCode = 2
        exit $exitCode
    }

    # Проверка запрещённых системных/корневых каталогов
    foreach ($entry in $foldersToArchive) {
        $dirPath = $entry.DirectoryInfo.FullName
        if (Test-IsProtectedSystemPath -FullPath $dirPath) {
            Write-Log -Level 'ERROR' -Message ('Операция заблокирована: путь "{0}" является системным или корневым каталогом.' -f $dirPath)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите конкретный пользовательский или рабочий каталог, а не корень диска или системную папку Windows.')
            $exitCode = 6
            exit $exitCode
        }
    }

    Write-Log -Level 'INFO' -Message ('Найдено папок для архивации: {0}' -f $foldersToArchive.Count)

    # 2. Формирование плана архивации (целевой каталог, подпапка сортировки и имя архива для каждой папки)
    $runNow = Get-Date
    $archivePlans = New-Object System.Collections.Generic.List[object]
    $isMultipleFolders = $foldersToArchive.Count -gt 1

    foreach ($entry in $foldersToArchive) {
        $dirInfo = [System.IO.DirectoryInfo]$entry.DirectoryInfo

        # Базовый целевой каталог
        $baseDestDir = if ([string]::IsNullOrWhiteSpace($DestinationDir)) {
            $entry.DefaultDestination
        }
        else {
            $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($DestinationDir)
        }

        if ([string]::IsNullOrWhiteSpace($baseDestDir)) {
            Write-Log -Level 'ERROR' -Message ('Не удалось определить целевой каталог для "{0}". Укажите параметр -DestinationDir явно.' -f $dirInfo.FullName)
            $exitCode = 6
            exit $exitCode
        }

        # Эффективная дата/метка для имени архива (-DateAsName / -AppendDate)
        $nameDateRef = $runNow
        $nameDateStamp = $null
        if ($null -ne $customDateInfo) {
            $nameDateStamp = $customDateInfo.DisplayStamp
            if ($customDateInfo.IsDate) {
                $nameDateRef = [datetime]$customDateInfo.ParsedDate
            }
        }
        elseif ($UseFolderDate.IsPresent) {
            $nameDateRef = $dirInfo.LastWriteTime
            $nameDateStamp = $nameDateRef.ToString($effectiveDateFormat, $script:InvariantCulture)
        }
        else {
            $nameDateRef = $runNow
            $nameDateStamp = $nameDateRef.ToString($effectiveDateFormat, $script:InvariantCulture)
        }

        # Определение подпапки сортировки при -SortByDate
        $targetDirForFolder = $baseDestDir
        $sortRelativeSubdir = ''
        if ($effectiveSortByDate) {
            if ($null -ne $sortLabelInfo) {
                if ($sortLabelInfo.IsDate) {
                    $sortRelativeSubdir = Get-DateHierarchyRelativePath -TargetDate $sortLabelInfo.ParsedDate -HierarchyMode $resolvedDateHierarchy -FlatDateStamp $sortLabelInfo.DisplayStamp
                }
                else {
                    $sortRelativeSubdir = $sortLabelInfo.DisplayStamp
                }
            }
            elseif ($null -ne $customDateInfo) {
                if ($customDateInfo.IsDate) {
                    $sortRelativeSubdir = Get-DateHierarchyRelativePath -TargetDate $customDateInfo.ParsedDate -HierarchyMode $resolvedDateHierarchy -FlatDateStamp $customDateInfo.DisplayStamp
                }
                else {
                    $sortRelativeSubdir = $customDateInfo.DisplayStamp
                }
            }
            else {
                $sortRefDate = if ($UseFolderDate.IsPresent) { $dirInfo.LastWriteTime } else { $runNow }
                $sortFlatStamp = $sortRefDate.ToString($effectiveDateFormat, $script:InvariantCulture)
                $sortRelativeSubdir = Get-DateHierarchyRelativePath -TargetDate $sortRefDate -HierarchyMode $resolvedDateHierarchy -FlatDateStamp $sortFlatStamp
            }

            $targetDirForFolder = Join-Path -Path $baseDestDir -ChildPath $sortRelativeSubdir
        }

        # Защита: целевой каталог не должен совпадать с архивируемой папкой или находиться внутри неё
        if (Test-PathIsSameOrChild -ParentPath $dirInfo.FullName -CandidatePath $targetDirForFolder) {
            Write-Log -Level 'ERROR' -Message ('Целевой каталог "{0}" находится внутри архивируемой папки "{1}" (или совпадает с ней).' -f $targetDirForFolder, $dirInfo.FullName)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите -DestinationDir за пределами исходной папки, чтобы архив не пытался упаковать сам себя.')
            [Console]::Error.WriteLine('Пример исправления:')
            [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -DestinationDir "D:\Backups"' -f $dirInfo.FullName))
            $exitCode = 6
            exit $exitCode
        }

        # Формирование базового имени архива
        $archiveBaseName = $null
        if ($DateAsName.IsPresent) {
            if (-not [string]::IsNullOrWhiteSpace($sanitizedArchiveName)) {
                $archiveBaseName = Join-NameParts -First $sanitizedArchiveName -Second $nameDateStamp
            }
            else {
                $archiveBaseName = $nameDateStamp
            }
        }
        else {
            if ([string]::IsNullOrWhiteSpace($sanitizedArchiveName)) {
                $archiveBaseName = $dirInfo.Name
            }
            elseif ($isMultipleFolders) {
                $archiveBaseName = Join-NameParts -First $sanitizedArchiveName -Second $dirInfo.Name
            }
            else {
                $archiveBaseName = $sanitizedArchiveName
            }

            if ($AppendDate.IsPresent) {
                $archiveBaseName = Join-NameParts -First $archiveBaseName -Second $nameDateStamp
            }
        }

        $archiveFileName = '{0}.{1}' -f $archiveBaseName, $archiveSpec.Extension
        $archiveFullPath = Join-Path -Path $targetDirForFolder -ChildPath $archiveFileName

        $archivePlans.Add([PSCustomObject]@{
            SourceDir          = $dirInfo
            TargetDir          = $targetDirForFolder
            SortRelativeSubdir = $sortRelativeSubdir
            ArchiveBaseName    = $archiveBaseName
            ArchiveFileName    = $archiveFileName
            ArchiveFullPath    = $archiveFullPath
        })
    }

    # 2.1. Защита от коллизии имён архивов
    $seenArchivePaths = @{}
    foreach ($plan in $archivePlans) {
        $pathKey = (Get-NormalizedFullPath -RawPath $plan.ArchiveFullPath).ToLowerInvariant()
        if ($seenArchivePaths.ContainsKey($pathKey)) {
            $firstFolder = $seenArchivePaths[$pathKey]
            Write-Log -Level 'ERROR' -Message ('Коллизия имён архивов: папки "{0}" и "{1}" дают одинаковый путь архива "{2}".' -f $firstFolder, $plan.SourceDir.FullName, $plan.ArchiveFullPath)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] При архивации нескольких папок каждый архив должен иметь уникальное имя.')
            if ($DateAsName.IsPresent) {
                [Console]::Error.WriteLine('Флаг -DateAsName задаёт одинаковое имя-дату для всех папок в одном каталоге. Используйте -AppendDate (ИмяПапки_Дата) вместо -DateAsName или архивируйте папки по отдельности.')
                [Console]::Error.WriteLine('Пример исправления:')
                [Console]::Error.WriteLine(('  .\Archive-FoldersTo7z.ps1 -SourcePath "{0}" -DestinationDir "{1}" -AppendDate' -f $cleanSourcePaths[0], $DestinationDir))
            }
            else {
                [Console]::Error.WriteLine('Проверьте, что архивируемые папки имеют разные имена, либо задайте отдельные вызовы с уникальным -ArchiveName.')
            }
            $exitCode = 6
            exit $exitCode
        }
        $seenArchivePaths[$pathKey] = $plan.SourceDir.FullName
    }

    # 3. Проверка наличия архиватора 7z.exe
    $sevenZipExe = Resolve-SevenZipExecutable -ExplicitPath $SevenZipPath
    if ([string]::IsNullOrWhiteSpace($sevenZipExe)) {
        Write-Log -Level 'ERROR' -Message 'Не найден архиватор 7z.exe. Установите 7-Zip или укажите путь через параметр -SevenZipPath.'
        $exitCode = 3
        exit $exitCode
    }
    Write-Log -Level 'DEBUG' -Message ('Используется 7-Zip: "{0}"' -f $sevenZipExe)

    # 4. Предварительная проверка конфликтов (защита от случайной перезаписи до любых изменений)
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

    # 5. Выполнение архивации по плану с поддержкой -WhatIf / -Confirm (Dry Run)
    $typeArg = '-t{0}' -f $archiveSpec.SevenZipType
    $mxArg = '-mx={0}' -f $effectiveCompressionLevel
    $totalArchivesProcessed = 0
    $totalFoldersDeleted = 0
    $totalDeleteErrors = 0

    $totalFoldersPlanned = $archivePlans.Count
    $currentFolderIdx = 0

    foreach ($plan in $archivePlans) {
        $currentFolderIdx++
        $srcDir = [System.IO.DirectoryInfo]$plan.SourceDir
        $targetDir = $plan.TargetDir
        $archiveFullPath = $plan.ArchiveFullPath
        $archiveExists = Test-Path -LiteralPath $archiveFullPath -PathType Leaf
        $folderExtraCounter = if ($totalFoldersPlanned -gt 1) { 'папка: {0}/{1}' -f $currentFolderIdx, $totalFoldersPlanned } else { '' }

        $removeNotice = if ($RemoveSource.IsPresent) { ', с последующим удалением исходной папки' } else { ', исходная папка сохраняется' }
        $contentsNotice = if ($ContentsOnly.IsPresent) { ', только содержимое (без корневой папки)' } else { ', с корневой папкой' }
        $actionDescription = 'Архивация папки "{0}" в {1}-архив "{2}" (сжатие: {3}{4}{5})' -f $srcDir.FullName, $resolvedArchiveKey, $archiveFullPath, $mxArg, $contentsNotice, $removeNotice

        if ($PSCmdlet.ShouldProcess($archiveFullPath, $actionDescription)) {
            if (-not (Test-Path -LiteralPath $targetDir -PathType Container)) {
                Write-Log -Level 'INFO' -Message ('Создание целевого каталога: "{0}"' -f $targetDir)
                $null = New-Item -Path $targetDir -ItemType Directory -Force
            }

            $runId = [guid]::NewGuid().ToString('N').Substring(0, 8)
            $stagingDir = Join-Path -Path $env:TEMP -ChildPath ('folder_stage_{0}' -f $runId)
            $null = New-Item -Path $stagingDir -ItemType Directory -Force

            $stageTargetPath = if ($ContentsOnly.IsPresent) {
                $stagingDir
            }
            else {
                Join-Path -Path $stagingDir -ChildPath $srcDir.Name
            }

            Write-Log -Level 'INFO' -Message ('Подготовка снимка папки "{0}" во временной области...' -f $srcDir.FullName)
            $estimatedFileCount = Get-FolderFileCountForProgress -SourceDirInfo $srcDir -ExcludePatterns $normalizedExcludePatterns.ToArray() -ExtraCounter $folderExtraCounter
            $copyStats = Copy-FolderTreeToStaging -SourceDirInfo $srcDir -TargetDirPath $stageTargetPath -ExcludePatterns $normalizedExcludePatterns.ToArray() -MaxRetries $RetryCount -DelayMs $RetryDelayMs -TotalFilesEstimate $estimatedFileCount -ExtraCounter $folderExtraCounter

            if ($copyStats.FilesCopied -eq 0 -and $copyStats.SubdirsCreated -eq 0) {
                Write-Log -Level 'WARNING' -Message ('Исходная папка "{0}" пуста (файлов: 0, подпапок: 0, исключено: {1}).' -f $srcDir.FullName, $copyStats.ExcludedItems)
            }
            else {
                Write-Log -Level 'INFO' -Message ('Подготовлено для "{0}": файлов — {1} (пустых: {2}), подпапок — {3}, исключено — {4}, пропущено ссылок — {5}.' -f $srcDir.Name, $copyStats.FilesCopied, $copyStats.EmptyFiles, $copyStats.SubdirsCreated, $copyStats.ExcludedItems, $copyStats.SkippedReparseItems)
            }

            # Формируем список корневых элементов внутри $stagingDir для передачи 7-Zip через UTF-8 listfile
            $itemsToPack = New-Object System.Collections.Generic.List[string]
            if ($ContentsOnly.IsPresent) {
                $stagedTopItems = @(Get-ChildItem -LiteralPath $stagingDir -Force)
                if ($stagedTopItems.Count -eq 0) {
                    Write-Log -Level 'ERROR' -Message ('После применения -ContentsOnly (и фильтров -Exclude) в папке "{0}" не осталось элементов для упаковки.' -f $srcDir.FullName)
                    [Console]::Error.WriteLine('[ПОДСКАЗКА] Уберите флаг -ContentsOnly (чтобы заархивировать саму пустую папку) или скорректируйте -Exclude.')
                    $exitCode = 2
                    exit $exitCode
                }
                foreach ($topItem in $stagedTopItems) {
                    $itemsToPack.Add($topItem.Name)
                }
            }
            else {
                $itemsToPack.Add($srcDir.Name)
            }

            $listFilePath = Join-Path -Path $env:TEMP -ChildPath ('folder_list_{0}.txt' -f $runId)
            Write-Utf8NoBomLines -Path $listFilePath -Lines $itemsToPack.ToArray()

            $tempArchiveName = '{0}.tmp_{1}.{2}' -f $plan.ArchiveBaseName, $runId, $archiveSpec.Extension
            $tempArchivePath = Join-Path -Path $targetDir -ChildPath $tempArchiveName

            $sevenZipCommand = 'a'
            $createOutput = $null
            $createExitCode = 0
            $filesCountForProgress = [int]$copyStats.FilesCopied

            if ($archiveSpec.SingleStream) {
                # Для gzip / bzip2 / xz сначала упаковываем дерево каталогов в промежуточный TAR
                $intermediateTarDir = Join-Path -Path $env:TEMP -ChildPath ('folder_tar_{0}' -f $runId)
                $null = New-Item -Path $intermediateTarDir -ItemType Directory -Force
                $intermediateTarName = '{0}.tar' -f $plan.ArchiveBaseName
                $intermediateTarPath = Join-Path -Path $intermediateTarDir -ChildPath $intermediateTarName

                Write-Log -Level 'INFO' -Message ('Формат "{0}" является однопоточным: упаковка папки "{1}" в промежуточный TAR-контейнер...' -f $resolvedArchiveKey, $srcDir.Name)
                $tarArgs = @('a', '-ttar', '-mx=0', '-scsUTF-8', '-y', $intermediateTarPath, ('@{0}' -f $listFilePath))
                $tarRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments $tarArgs -WorkingDirectory $stagingDir -Stage 'Упаковка TAR' -ProcessedFiles $filesCountForProgress -TotalFiles $filesCountForProgress -Detail $intermediateTarName -ExtraCounter $folderExtraCounter
                if ($tarRes.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $intermediateTarPath -PathType Leaf)) {
                    Write-Log -Level 'ERROR' -Message ('Ошибка создания промежуточного TAR-контейнера: {0}' -f $tarRes.Output)
                    $exitCode = 1
                    exit $exitCode
                }

                # Сжимаем промежуточный TAR в .tar.gz / .tar.bz2 / .tar.xz
                $tarListPath = Join-Path -Path $env:TEMP -ChildPath ('folder_tarlist_{0}.txt' -f $runId)
                Write-Utf8NoBomLines -Path $tarListPath -Lines @($intermediateTarName)

                try {
                    $sevenZipArgs = @(
                        'a',
                        $typeArg,
                        $mxArg,
                        '-scsUTF-8',
                        '-y',
                        $tempArchivePath,
                        ('@{0}' -f $tarListPath)
                    )
                    Write-Log -Level 'INFO' -Message ('Сжатие ({0}, {1}) в "{2}"...' -f $typeArg, $mxArg, $archiveFullPath)
                    $compressStageLabel = 'Сжатие {0}' -f $resolvedArchiveKey
                    $createRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments $sevenZipArgs -WorkingDirectory $intermediateTarDir -Stage $compressStageLabel -ProcessedFiles $filesCountForProgress -TotalFiles $filesCountForProgress -Detail $plan.ArchiveFileName -ExtraCounter $folderExtraCounter
                    $createOutput = $createRes.Output
                    $createExitCode = $createRes.ExitCode
                }
                finally {
                    if (Test-Path -LiteralPath $tarListPath -PathType Leaf) {
                        Remove-Item -LiteralPath $tarListPath -Force -ErrorAction SilentlyContinue
                    }
                    if (Test-Path -LiteralPath $intermediateTarDir -PathType Container) {
                        Remove-Item -LiteralPath $intermediateTarDir -Recurse -Force -ErrorAction SilentlyContinue
                    }
                    $intermediateTarPath = $null
                }
            }
            else {
                if ($archiveExists -and $Update.IsPresent) {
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

                Write-Log -Level 'INFO' -Message ('Архивация ({0}, {1}, {2}) папки "{3}" в "{4}"...' -f $sevenZipCommand, $typeArg, $mxArg, $srcDir.Name, $archiveFullPath)
                $archiveStageLabel = 'Архивация {0}' -f $resolvedArchiveKey
                $createRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments $sevenZipArgs -WorkingDirectory $stagingDir -Stage $archiveStageLabel -ProcessedFiles $filesCountForProgress -TotalFiles $filesCountForProgress -Detail $plan.ArchiveFileName -ExtraCounter $folderExtraCounter
                $createOutput = $createRes.Output
                $createExitCode = $createRes.ExitCode
            }

            if ($createExitCode -ne 0 -or -not (Test-Path -LiteralPath $tempArchivePath -PathType Leaf)) {
                Write-Log -Level 'ERROR' -Message ('Ошибка 7-Zip при создании архива (код {0}): {1}' -f $createExitCode, $createOutput)
                $exitCode = 1
                exit $exitCode
            }

            # Проверка целостности созданного архива (7z t)
            Write-Log -Level 'INFO' -Message ('Проверка целостности созданного архива "{0}"...' -f $plan.ArchiveFileName)
            $testRes = Invoke-SevenZipWithProgress -SevenZipExe $sevenZipExe -Arguments @('t', '-y', '--', $tempArchivePath) -Stage 'Проверка архива' -ProcessedFiles $filesCountForProgress -TotalFiles $filesCountForProgress -Detail $plan.ArchiveFileName -ExtraCounter $folderExtraCounter
            $testExitCode = $testRes.ExitCode

            if ($testExitCode -ne 0) {
                Write-Log -Level 'ERROR' -Message ('Проверка целостности архива завершилась с ошибкой (код {0}): {1}' -f $testExitCode, $testRes.Output)
                $exitCode = 1
                exit $exitCode
            }

            # Если архив уже существовал и указан -Force (или -Update для однопоточного архива), сохраняем резервную копию
            if ($archiveExists -and ($Force.IsPresent -or $archiveSpec.SingleStream) -and (-not $Update.IsPresent -or $archiveSpec.SingleStream)) {
                $backupArchiveName = '{0}_prev_{1}.{2}' -f $plan.ArchiveBaseName, (Get-Date).ToString('HHmmss'), $archiveSpec.Extension
                $backupArchivePath = Join-Path -Path $targetDir -ChildPath $backupArchiveName
                Copy-Item -LiteralPath $archiveFullPath -Destination $backupArchivePath -Force
                Write-Log -Level 'WARNING' -Message ('Предыдущий архив сохранён в резервную копию: "{0}".' -f $backupArchivePath)
            }

            Move-Item -LiteralPath $tempArchivePath -Destination $archiveFullPath -Force
            $tempArchivePath = $null

            $finalArchiveInfo = Get-Item -LiteralPath $archiveFullPath
            $totalArchivesProcessed++

            Write-Log -Level 'INFO' -Message ('Архив успешно создан и проверен: "{0}" (формат: {1}, размер: {2} байт, сжатие: {3}).' -f $finalArchiveInfo.FullName, $resolvedArchiveKey, $finalArchiveInfo.Length, $mxArg)

            # Очистка временных ресурсов текущей папки сразу после завершения
            if (-not [string]::IsNullOrWhiteSpace($listFilePath) -and (Test-Path -LiteralPath $listFilePath -PathType Leaf)) {
                Remove-Item -LiteralPath $listFilePath -Force -ErrorAction SilentlyContinue
                $listFilePath = $null
            }
            if (-not [string]::IsNullOrWhiteSpace($stagingDir) -and (Test-Path -LiteralPath $stagingDir -PathType Container)) {
                Remove-Item -LiteralPath $stagingDir -Recurse -Force -ErrorAction SilentlyContinue
                $stagingDir = $null
            }

            # 6. Удаление исходной папки (ТОЛЬКО если явно указан -RemoveSource и архив проверен)
            if ($RemoveSource.IsPresent) {
                if (Test-IsProtectedSystemPath -FullPath $srcDir.FullName) {
                    Write-Log -Level 'ERROR' -Message ('Защита от удаления: отказано в удалении системного/корневого каталога "{0}".' -f $srcDir.FullName)
                    $totalDeleteErrors++
                }
                elseif (Test-PathIsSameOrChild -ParentPath $srcDir.FullName -CandidatePath $finalArchiveInfo.FullName) {
                    Write-Log -Level 'ERROR' -Message ('Защита от удаления: созданный архив "{0}" находится внутри "{1}". Удаление отменено.' -f $finalArchiveInfo.FullName, $srcDir.FullName)
                    $totalDeleteErrors++
                }
                else {
                    Write-Log -Level 'INFO' -Message ('Ключ -RemoveSource активен: удаление исходной папки "{0}"...' -f $srcDir.FullName)
                    Write-ConsoleProgress -Stage 'Удаление папки' -Processed 0 -Total $filesCountForProgress -Percent 0 -Detail $srcDir.Name -ExtraCounter $folderExtraCounter -ForceRender
                    try {
                        if (Test-Path -LiteralPath $srcDir.FullName -PathType Container) {
                            Remove-Item -LiteralPath $srcDir.FullName -Recurse -Force -Confirm:$false
                            $totalFoldersDeleted++
                            Complete-ConsoleProgress -Stage 'Удаление папки' -Processed $filesCountForProgress -Total $filesCountForProgress -Detail $srcDir.Name -ExtraCounter $folderExtraCounter
                            Write-Log -Level 'INFO' -Message ('Исходная папка успешно удалена после архивации: "{0}"' -f $srcDir.FullName)
                        }
                    }
                    catch {
                        Clear-ConsoleProgress
                        $totalDeleteErrors++
                        Write-Log -Level 'WARNING' -Message ('Не удалось удалить исходную папку "{0}" после архивации: {1}' -f $srcDir.FullName, $_.Exception.Message)
                    }
                }
            }
        }
        else {
            if ($RemoveSource.IsPresent) {
                Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): папка "{0}" -> архив "{1}" не создавался, исходная папка не удалялась.' -f $srcDir.FullName, $archiveFullPath)
            }
            else {
                Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): папка "{0}" -> архив "{1}" не создавался.' -f $srcDir.FullName, $archiveFullPath)
            }
        }
    }

    if (-not $WhatIfPreference -and $archivePlans.Count -gt 1) {
        if ($RemoveSource.IsPresent) {
            Write-Log -Level 'INFO' -Message ('Итог архивации: обработано архивов — {0}, удалено исходных папок — {1} (ошибок удаления: {2}).' -f $totalArchivesProcessed, $totalFoldersDeleted, $totalDeleteErrors)
        }
        else {
            Write-Log -Level 'INFO' -Message ('Итог архивации: обработано архивов — {0}.' -f $totalArchivesProcessed)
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

    if (-not [string]::IsNullOrWhiteSpace($intermediateTarPath)) {
        $tarParentDir = Split-Path -Path $intermediateTarPath -Parent
        if (-not [string]::IsNullOrWhiteSpace($tarParentDir) -and (Test-Path -LiteralPath $tarParentDir -PathType Container)) {
            Remove-Item -LiteralPath $tarParentDir -Recurse -Force -ErrorAction SilentlyContinue
        }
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
