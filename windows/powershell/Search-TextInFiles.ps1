#Requires -Version 5.1
<#
.SYNOPSIS
    Выполняет поиск указанного текстового значения (подстроки или регулярного выражения) в файлах и внутри архивов указанной папки, выводя полный путь к файлу (или архиву и внутреннему файлу) и точные места совпадений (номер строки, позиции символов и фрагмент строки).

.DESCRIPTION
    Название:           Search-TextInFiles.ps1
    Назначение:         Надёжный и безопасный поисковик текста внутри файлов и архивов на Windows.
                        По умолчанию ищет указанное значение как подстроку (не только целые слова)
                        без учёта регистра, поэтому поиск «Андрей» находит также слитные строки
                        вроде «АндрейАндреич», «КлиентАндрей123», «андрей_иванов».
                        При обнаружении поддерживаемого архива автоматически заглядывает внутрь него
                        (включая вложенные архивы, такие как .tar.gz, .tar.bz2, .tar.xz или архивы
                        внутри архивов, до глубины -MaxArchiveDepth; отключается ключом -SkipArchives).
                        Для каждого совпадения выводит:
                          - полный путь к файлу (для файла внутри архива — "<ПолныйПутьКАрхиву> -> <ПутьВнутриАрхива>");
                          - номер строки (1-based) и точные позиции (столбцы) всех вхождений в строке;
                          - содержимое строки (с безопасным усечением вокруг совпадения для очень длинных строк)
                            и при необходимости соседние строки контекста (-ContextLines).
                        Поддерживает:
                          - рекурсивный поиск по всем подпапкам (или только в корне через -NoRecurse);
                          - поиск внутри архивов:
                              * .zip — встроенными средствами .NET (без внешних зависимостей и без распаковки на диск);
                              * .7z, .rar, .tar, .gz, .tgz, .bz2, .tbz2, .xz, .txz, .wim, .cab — через 7-Zip (7z.exe)
                                с безопасной временной распаковкой, защитой от zip-бомб (-MaxArchiveExtractMB),
                                безопасным пропуском зашифрованных архивов (без зависания на вводе пароля) и автоочисткой;
                          - фильтрацию файлов по маскам и расширениям (-Include) и исключение файлов/папок (-Exclude),
                            включая применение фильтров к файлам внутри архивов;
                          - автоопределение кодировки (-Encoding Auto: UTF-8 с/без BOM, UTF-16 LE/BE, UTF-32, Windows-1251)
                            и явный выбор кодировки (UTF8, Windows1251, OEM866, Unicode, BigEndianUnicode, ASCII);
                          - безопасное потоковое чтение заблокированных файлов (FileShare.ReadWrite | Delete)
                            без загрузки всего файла в память;
                          - автоматический пропуск бинарных файлов (отключается через -IncludeBinary),
                            символических ссылок/junctions (ReparsePoint) и файлов сверх лимита -MaxFileSizeMB;
                          - точные режимы поиска: -CaseSensitive, -WholeWord, -Regex, -FilesOnly, -MaxMatches;
                          - сохранение отчёта в файл (-OutputPath, форматы Text / CSV / JSON) с защитой от перезаписи
                            (-Force), блокировкой мьютексом и поддержкой -WhatIf (Dry Run);
                          - передачу структурированных объектов в конвейер PowerShell (-PassThru);
                          - консольную анимацию с прогрессом в процентах и счётчиком обработанных файлов (-NoProgress для отключения);
                          - стандартное логирование ShellKit (-LogPath, -LogSplit None|Day|Hour,
                            -LogMode Append|Overwrite, -LogRetentionDays) и встроенную справку (-Help).
    Поддерживаемая ОС:  Windows 10 / 11, Windows Server 2016 / 2019 / 2022 / 2025
                        (Windows PowerShell 5.1 и PowerShell 7+).
    Требования:         Для обычных файлов и архивов .zip внешних зависимостей нет.
                        Для поиска внутри архивов .7z, .rar, .tar, .gz, .bz2, .xz, .wim, .cab требуется 7-Zip (7z.exe).
    Необходимые права:  Права на чтение проверяемых каталогов и файлов; права на запись во временный каталог (%TEMP%)
                        при проверке не-ZIP архивов через 7z.exe, а также в целевые папки при -OutputPath / -LogPath.

    Коды завершения:
      0 — Поиск выполнен успешно (или выведена справка -Help / выполнен режим -WhatIf).
      1 — Критическая ошибка чтения/записи отчёта или совпадения не найдены при активном флаге -FailOnNoMatch.
      2 — Не указан или не найден путь -Path, либо не указано искомое значение -Query.
      3 — Явно указанный в -SevenZipPath исполняемый файл 7z.exe не найден.
      4 — Целевой файл отчёта -OutputPath уже существует, а ключ -Force не указан.
      5 — Параллельная запись в тот же файл -OutputPath заблокирована мьютексом.
      6 — Недопустимое значение параметра (кодировка, формат отчёта, глубина/размер архивов, regex, параметры логирования и т.д.).

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Search-TextInFiles.ps1" -Help

    Выводит подробную справку по всем параметрам, примерам запуска и кодам возврата.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Search-TextInFiles.ps1" -Path "C:\Data\Docs" -Query "Андрей"

    Рекурсивно ищет подстроку «Андрей» (включая «АндрейАндреич») во всех текстовых файлах и внутри поддерживаемых архивов в C:\Data\Docs.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Search-TextInFiles.ps1" -Path "C:\Backups" -Query "Андрей" -Include "*.txt","*.log","*.xml"

    Ищет «Андрей» в файлах .txt, .log, .xml как напрямую в папке C:\Backups, так и внутри найденных архивов (.zip, .7z, .tar.gz и др.).

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\Search-TextInFiles.ps1" -Path "C:\Data" -Query "ERROR_TIMEOUT" -SkipArchives -Exclude "backup","*.bak"

    Ищет только в обычных файлах, пропуская архивы, папку backup и файлы .bak.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory = $false, HelpMessage = 'Вывести подробную справку по использованию скрипта в консоль.')]
    [Alias('h', '?', 'Usage')]
    [switch]$Help,

    [Parameter(Mandatory = $false, Position = 0, HelpMessage = 'Путь к папке (или список путей к папкам/файлам/архивам), в которой выполняется поиск.')]
    [Alias('SearchPath', 'SourcePath', 'FolderPath', 'Dir')]
    [string[]]$Path,

    [Parameter(Mandatory = $false, Position = 1, HelpMessage = 'Искомое текстовое значение (по умолчанию ищется как подстрока, включая слитный текст).')]
    [Alias('Pattern', 'SearchText', 'Value', 'Text', 'Find')]
    [string]$Query,

    [Parameter(Mandatory = $false, HelpMessage = 'Маски или расширения файлов для поиска (например: "*.txt","*.log" или "txt,xml"). По умолчанию: * (все файлы).')]
    [Alias('FileFilter', 'Filter', 'Mask')]
    [string[]]$Include,

    [Parameter(Mandatory = $false, HelpMessage = 'Маски исключаемых файлов и подпапок (например: ".git","node_modules","*.bak").')]
    [Alias('ExcludePattern')]
    [string[]]$Exclude,

    [Parameter(Mandatory = $false, HelpMessage = 'Искать только в корне указанной папки без обхода вложенных подпапок.')]
    [Alias('TopDirectoryOnly')]
    [switch]$NoRecurse,

    [Parameter(Mandatory = $false, HelpMessage = 'Учитывать регистр букв при поиске (по умолчанию регистр не учитывается).')]
    [Alias('MatchCase', 'cs')]
    [switch]$CaseSensitive,

    [Parameter(Mandatory = $false, HelpMessage = 'Искать только целое слово (по умолчанию ищется любая подстрока, включая слитные слова).')]
    [Alias('Word')]
    [switch]$WholeWord,

    [Parameter(Mandatory = $false, HelpMessage = 'Интерпретировать -Query как регулярное выражение .NET.')]
    [Alias('UseRegex')]
    [switch]$Regex,

    [Parameter(Mandatory = $false, HelpMessage = 'Кодировка чтения файлов: Auto (по умолчанию), UTF8, Windows1251, OEM866, Unicode, BigEndianUnicode, ASCII.')]
    [Alias('CodePage')]
    [string]$Encoding = 'Auto',

    [Parameter(Mandatory = $false, HelpMessage = 'Включить проверку бинарных файлов (по умолчанию бинарные файлы с нулевыми байтами пропускаются).')]
    [switch]$IncludeBinary,

    [Parameter(Mandatory = $false, HelpMessage = 'Не искать внутри архивов (.zip, .7z, .tar, .gz, .rar и др.). По умолчанию поиск внутри архивов включён.')]
    [Alias('NoArchives')]
    [switch]$SkipArchives,

    [Parameter(Mandatory = $false, HelpMessage = 'Максимальная глубина вложенных архивов (1..10; по умолчанию 3 — поддерживает .tar.gz и архивы в архивах).')]
    [object]$MaxArchiveDepth = 3,

    [Parameter(Mandatory = $false, HelpMessage = 'Максимальный распакованный размер одного архива в МБ для защиты от zip-бомб (0 — без лимита). По умолчанию: 512.')]
    [Alias('MaxArchiveMB')]
    [object]$MaxArchiveExtractMB = 512,

    [Parameter(Mandatory = $false, HelpMessage = 'Явный путь к исполняемому файлу 7z.exe (для поиска внутри .7z, .rar, .tar, .gz, .bz2, .xz, .wim, .cab).')]
    [string]$SevenZipPath,

    [Parameter(Mandatory = $false, HelpMessage = 'Максимальный размер одного проверяемого файла в МБ (0 — без ограничения). По умолчанию: 100.')]
    [object]$MaxFileSizeMB = 100,

    [Parameter(Mandatory = $false, HelpMessage = 'Количество соседних строк контекста до и после найденной строки (0..20). По умолчанию: 0.')]
    [Alias('Context')]
    [object]$ContextLines = 0,

    [Parameter(Mandatory = $false, HelpMessage = 'Максимальное количество совпадений, после которого поиск останавливается (0 — без ограничения).')]
    [Alias('Limit')]
    [object]$MaxMatches = 0,

    [Parameter(Mandatory = $false, HelpMessage = 'Максимальная длина отображаемого фрагмента строки в консоли/текстовом отчёте (0 — без обрезки). По умолчанию: 300.')]
    [object]$MaxLinePreview = 300,

    [Parameter(Mandatory = $false, HelpMessage = 'Выводить только полные пути файлов/архивов с совпадениями без деталей по строкам.')]
    [Alias('ListFiles')]
    [switch]$FilesOnly,

    [Parameter(Mandatory = $false, HelpMessage = 'Путь к файлу для сохранения результатов поиска.')]
    [Alias('ReportPath', 'OutFile')]
    [string]$OutputPath,

    [Parameter(Mandatory = $false, HelpMessage = 'Формат файла отчёта при -OutputPath: Text (по умолчанию), CSV, JSON.')]
    [Alias('ReportFormat', 'Format')]
    [string]$OutputFormat = 'Text',

    [Parameter(Mandatory = $false, HelpMessage = 'Перезаписать существующий файл отчёта -OutputPath.')]
    [switch]$Force,

    [Parameter(Mandatory = $false, HelpMessage = 'Завершить работу с кодом 1, если совпадения не найдены (по умолчанию при отсутствии ошибок возвращается 0).')]
    [switch]$FailOnNoMatch,

    [Parameter(Mandatory = $false, HelpMessage = 'Возвращать найденные совпадения как объекты PowerShell в конвейер.')]
    [switch]$PassThru,

    [Parameter(Mandatory = $false, HelpMessage = 'Путь к лог-файлу.')]
    [string]$LogPath,

    [Parameter(Mandatory = $false, HelpMessage = 'Разделение логов по времени: None (по умолчанию — один файл), Day (name_yyyy-MM-dd.log), Hour (name_yyyy-MM-dd_HH.log).')]
    [Alias('LogPeriod', 'LogInterval', 'LogRotation')]
    [string]$LogSplit = 'None',

    [Parameter(Mandatory = $false, HelpMessage = 'Режим записи в лог при старте: Append (по умолчанию — дописывать) или Overwrite (очистить и записать заново).')]
    [Alias('LogWriteMode')]
    [string]$LogMode = 'Append',

    [Parameter(Mandatory = $false, HelpMessage = 'Удалять старые лог-файлы этой задачи старше N дней (0 или не задано — не удалять).')]
    [Alias('LogMaxAgeDays', 'LogKeepDays', 'KeepLogDays')]
    [object]$LogRetentionDays = $null,

    [Parameter(Mandatory = $false, HelpMessage = 'Отключить консольную анимацию, счётчик файлов и шкалу прогресса в процентах.')]
    [switch]$NoProgress
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Подключаем сборки .NET для встроенного чтения ZIP-архивов
try {
    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
}
catch {
    Write-Verbose -Message ('Предупреждение при загрузке System.IO.Compression: {0}' -f $_.Exception.Message)
}

# Регистрация кодовых страниц Windows-1251 / OEM866 для PowerShell 7+ (.NET Core / .NET 5+)
try {
    $cpProviderType = [System.Type]::GetType('System.Text.CodePagesEncodingProvider, System.Text.Encoding.CodePages')
    if ($null -ne $cpProviderType) {
        $instanceProp = $cpProviderType.GetProperty('Instance', [System.Reflection.BindingFlags]::Public -bor [System.Reflection.BindingFlags]::Static)
        if ($null -ne $instanceProp) {
            [System.Text.Encoding]::RegisterProvider($instanceProp.GetValue($null, $null))
        }
    }
}
catch {
    Write-Verbose -Message ('Регистрация CodePagesEncodingProvider пропущена: {0}' -f $_.Exception.Message)
}

$script:MaxLogSizeBytes = 5 * 1024 * 1024
$script:InvariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
$script:ResolvedLogPath = $null
$script:ResolvedLogSplit = 'None'
$script:ResolvedLogMode = 'Append'
$script:EffectiveLogRetentionDays = 0
$script:ArchiveTempRoot = $null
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

$script:SupportedArchiveExtensions = @(
    '.zip',
    '.7z',
    '.rar',
    '.tar',
    '.gz',
    '.tgz',
    '.bz2',
    '.tbz2',
    '.xz',
    '.txz',
    '.wim',
    '.cab'
)

function Show-ConsoleHelp {
    $helpText = @"
================================================================================
 СПРАВКА: Search-TextInFiles.ps1 — Поиск текста в файлах и внутри архивов
================================================================================

НАЗНАЧЕНИЕ:
  Ищет указанное текстовое значение внутри файлов и архивов в заданной папке
  (рекурсивно по умолчанию) и выводит:
    - полный путь к каждому файлу (для файла в архиве: "<Архив> -> <ВнутреннийПуть>");
    - точное место в файле: номер строки и позиции (столбцы) всех вхождений;
    - содержимое найденной строки (при желании — с соседними строками контекста).

  По умолчанию:
    - поиск работает по ПОДСТРОКЕ без учёта регистра — запрос «Андрей» найдёт
      как «Андрей», так и слитные варианты («АндрейАндреич», «КлиентАндрей01»);
    - при встрече архива скрипт автоматически ищет внутри него:
        * .zip — встроенно через .NET (без внешних зависимостей и без записи на диск);
        * .7z, .rar, .tar, .gz, .tgz, .bz2, .tbz2, .xz, .txz, .wim, .cab — через 7z.exe;
        * поддерживаются вложенные архивы (.tar.gz, .tar.bz2, .tar.xz, архив в архиве).

СИНТАКСИС (PowerShell):
  .\Search-TextInFiles.ps1 -Path <папка[, папка2]> -Query <значение>
      [-Include <маски>] [-Exclude <маски>] [-NoRecurse]
      [-CaseSensitive] [-WholeWord | -Regex]
      [-Encoding <Auto|UTF8|Windows1251|OEM866|Unicode|BigEndianUnicode|ASCII>]
      [-IncludeBinary] [-SkipArchives] [-MaxArchiveDepth <1..10>]
      [-MaxArchiveExtractMB <МБ>] [-SevenZipPath <путь_к_7z.exe>]
      [-MaxFileSizeMB <МБ>] [-ContextLines <0..20>]
      [-MaxMatches <N>] [-MaxLinePreview <символов>] [-FilesOnly]
      [-OutputPath <файл> [-OutputFormat <Text|CSV|JSON>] [-Force]]
      [-FailOnNoMatch] [-PassThru]
      [-LogPath <путь>] [-LogSplit <None|Day|Hour>] [-LogMode <Append|Overwrite>]
      [-LogRetentionDays <N>] [-NoProgress] [-WhatIf]

  .\Search-TextInFiles.ps1 -Help

СИНТАКСИС (BAT / CMD):
  Search-TextInFiles.bat "Path" "Query"
      [--include <маски>] [--exclude <маски>] [--no-recurse]
      [--case-sensitive] [--whole-word | --regex] [--encoding <кодировка>]
      [--include-binary] [--skip-archives] [--max-archive-depth <1..10>]
      [--max-archive-mb <МБ>] [--7z <путь_к_7z.exe>]
      [--max-size-mb <МБ>] [--context <N>]
      [--max-matches <N>] [--max-preview <N>] [--files-only]
      [--output <файл>] [--format <Text|CSV|JSON>] [--force]
      [--fail-on-no-match] [--no-progress] [--whatif | --dry-run]
      [--log <путь>] [--log-split <none|day|hour>]
      [--log-mode <append|overwrite> | --log-overwrite] [--log-retention <N>]

  Search-TextInFiles.bat --help

ОСНОВНЫЕ ПАРАМЕТРЫ:
  -Help (-h, -?)             Показать эту справку и выйти (код 0).
  -Path (-SearchPath)        Путь к папке (или список папок/файлов/архивов) [обязательный].
  -Query (-Pattern, -Text)   Искомое значение [обязательный].
  -Include (-FileFilter)     Маски/расширения файлов для проверки (напр.: "*.txt","*.log"
                             или "txt,xml,json"). Применяется и внутри архивов.
  -Exclude                   Маски исключаемых файлов и подпапок (напр.: ".git","node_modules","*.bak").
  -NoRecurse                 Искать только в корне папки, без обхода подпапок.
  -CaseSensitive (-cs)       Учитывать регистр букв (по умолчанию поиск без учёта регистра).
  -WholeWord (-Word)         Искать только целое слово (по умолчанию ищется любая подстрока).
  -Regex (-UseRegex)         Интерпретировать -Query как регулярное выражение .NET.
  -Encoding (-CodePage)      Кодировка чтения файлов:
                               Auto             — автоопределение (UTF-8 / BOM / Windows-1251, по умолч.)
                               UTF8             — UTF-8
                               Windows1251      — Windows-1251 (CP1251, кириллица Windows)
                               OEM866           — OEM 866 (CP866, кириллица DOS/CMD)
                               Unicode          — UTF-16 LE
                               BigEndianUnicode — UTF-16 BE
                               ASCII            — 7-битный ASCII
  -IncludeBinary             Проверять также бинарные файлы (по умолчанию пропускаются).
  -SkipArchives (-NoArchives)Отключить поиск внутри архивов (по умолчанию поиск в архивах включён).
  -MaxArchiveDepth           Макс. глубина вложенных архивов (1..10; по умолчанию 3).
  -MaxArchiveExtractMB       Макс. распакованный размер одного архива в МБ (защита от zip-бомб;
                             0 — без лимита; по умолчанию 512).
  -SevenZipPath              Явный путь к 7z.exe (для .7z, .rar, .tar, .gz, .bz2, .xz, .wim, .cab).
  -MaxFileSizeMB             Макс. размер одного файла в МБ (0 — без лимита; по умолч. 100).
  -ContextLines (-Context)   Число соседних строк контекста до/после совпадения (0..20; по умолч. 0).
  -MaxMatches (-Limit)       Остановить поиск после N совпадений (0 — без лимита).
  -MaxLinePreview            Макс. длина фрагмента строки на экране (0 — целиком; по умолч. 300).
  -FilesOnly (-ListFiles)    Показать только полные пути найденных файлов/архивов и число совпадений.
  -OutputPath (-OutFile)     Сохранить результаты поиска в файл.
  -OutputFormat (-Format)    Формат файла отчёта: Text (по умолч.), CSV, JSON.
  -Force                     Перезаписать существующий файл отчёта -OutputPath.
  -FailOnNoMatch             Вернуть код 1, если совпадений не найдено (по умолчанию 0).
  -PassThru                  Вернуть объекты совпадений в конвейер PowerShell.
  -LogPath                   Путь к лог-файлу (UTF-8, авторотация при 5 МБ в .old).
  -LogSplit (-LogPeriod)     Деление логов по времени: None (по умолч.), Day, Hour.
  -LogMode (-LogWriteMode)   Режим записи лога при старте: Append (по умолч.) или Overwrite.
  -LogRetentionDays          Удалять старые логи этой задачи старше N дней (0 — выкл.).
  -NoProgress                Отключить консольную анимацию, счётчик файлов и шкалу прогресса.
  -WhatIf                    Режим Dry Run: показать список файлов и архивов для проверки
                             без чтения, без распаковки и без записи на диск.

КОДЫ ВОЗВРАТА:
  0 — Поиск выполнен успешно (или -Help / -WhatIf)
  1 — Критическая ошибка чтения/записи отчёта (или 0 совпадений при -FailOnNoMatch)
  2 — Не указан/не найден путь -Path либо не указано искомое значение -Query
  3 — Явно указанный в -SevenZipPath файл 7z.exe не найден
  4 — Файл отчёта -OutputPath уже существует (требуется -Force)
  5 — Параллельная запись в -OutputPath заблокирована мьютексом
  6 — Недопустимое значение параметра (кодировка, формат, regex, глубина архива, логи и т.п.)

ПРИМЕРЫ ЗАПУСКА:
  1) Поиск «Андрей» в обычных файлах и внутри архивов (.zip, .7z, .tar.gz и др.):
     .\Search-TextInFiles.ps1 -Path "C:\Data\Docs" -Query "Андрей"

  2) Поиск только в .txt и .log (включая .txt/.log внутри архивов), исключая backup:
     .\Search-TextInFiles.ps1 -Path "C:\Backups" -Query "Андрей" -Include "*.txt","*.log" -Exclude "backup"

  3) Поиск без захода внутрь архивов:
     .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -SkipArchives

  4) Поиск с сохранением подробного отчёта в CSV и дневным логированием:
     .\Search-TextInFiles.ps1 -Path "C:\Backups" -Query "Андрей" -OutputPath "C:\Reports\andrey.csv" -OutputFormat CSV -Force -LogPath "C:\Logs\search.log" -LogSplit Day
================================================================================
"@
    [Console]::Out.WriteLine($helpText)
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

function Format-SearchProgressExtra {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$State
    )

    $parts = New-Object System.Collections.Generic.List[string]
    if ($State.ScannedArchiveFiles -gt 0) {
        $parts.Add(('в архивах: {0}' -f $State.ScannedArchiveFiles))
    }
    $parts.Add(('совп.: {0}' -f $State.TotalMatches))
    return ($parts.ToArray() -join ', ')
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

function Resolve-EncodingMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputEncoding
    )

    if ([string]::IsNullOrWhiteSpace($InputEncoding)) {
        return 'Auto'
    }

    switch ($InputEncoding.Trim().ToLowerInvariant()) {
        'auto'             { return 'Auto' }
        'utf8'             { return 'UTF8' }
        'utf-8'            { return 'UTF8' }
        'windows1251'      { return 'Windows1251' }
        'windows-1251'     { return 'Windows1251' }
        'cp1251'           { return 'Windows1251' }
        '1251'             { return 'Windows1251' }
        'ansi'             { return 'Windows1251' }
        'oem866'           { return 'OEM866' }
        'cp866'            { return 'OEM866' }
        'ibm866'           { return 'OEM866' }
        '866'              { return 'OEM866' }
        'dos'              { return 'OEM866' }
        'unicode'          { return 'Unicode' }
        'utf16'            { return 'Unicode' }
        'utf-16'           { return 'Unicode' }
        'utf16le'          { return 'Unicode' }
        'utf-16le'         { return 'Unicode' }
        'bigendianunicode' { return 'BigEndianUnicode' }
        'utf16be'          { return 'BigEndianUnicode' }
        'utf-16be'         { return 'BigEndianUnicode' }
        'ascii'            { return 'ASCII' }
        default            { return $null }
    }
}

function Resolve-OutputFormatMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$InputFormat
    )

    if ([string]::IsNullOrWhiteSpace($InputFormat)) {
        return 'Text'
    }

    switch ($InputFormat.Trim().ToLowerInvariant()) {
        'text' { return 'Text' }
        'txt'  { return 'Text' }
        'csv'  { return 'CSV' }
        'json' { return 'JSON' }
        default { return $null }
    }
}

function ConvertTo-NonNegativeInt {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [object]$RawValue,

        [Parameter(Mandatory = $true)]
        [int]$DefaultValue,

        [Parameter(Mandatory = $true)]
        [int]$MinValue,

        [Parameter(Mandatory = $true)]
        [int]$MaxValue
    )

    if ($null -eq $RawValue) {
        return [pscustomobject]@{ IsValid = $true; Value = $DefaultValue }
    }

    $strVal = ([string]$RawValue).Trim()
    if ([string]::IsNullOrWhiteSpace($strVal)) {
        return [pscustomobject]@{ IsValid = $true; Value = $DefaultValue }
    }

    $parsed = 0
    if (-not [int]::TryParse($strVal, [System.Globalization.NumberStyles]::Integer, $script:InvariantCulture, [ref]$parsed)) {
        return [pscustomobject]@{ IsValid = $false; Value = $DefaultValue }
    }

    if ($parsed -lt $MinValue -or $parsed -gt $MaxValue) {
        return [pscustomobject]@{ IsValid = $false; Value = $DefaultValue }
    }

    return [pscustomobject]@{ IsValid = $true; Value = $parsed }
}

function ConvertTo-NormalizedPatterns {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string[]]$RawPatterns,

        [Parameter(Mandatory = $false)]
        [switch]$NormalizeBareExtensions
    )

    $result = New-Object System.Collections.Generic.List[string]
    if ($null -eq $RawPatterns -or $RawPatterns.Count -eq 0) {
        return ,$result
    }

    foreach ($entry in $RawPatterns) {
        if ([string]::IsNullOrWhiteSpace($entry)) {
            continue
        }

        $parts = $entry -split '[,;]'
        foreach ($part in $parts) {
            $trimmed = $part.Trim()
            if ([string]::IsNullOrWhiteSpace($trimmed)) {
                continue
            }

            if ($NormalizeBareExtensions.IsPresent) {
                $hasWildcard = ($trimmed.IndexOf('*') -ge 0) -or ($trimmed.IndexOf('?') -ge 0)
                if (-not $hasWildcard) {
                    if ($trimmed.StartsWith('.')) {
                        $trimmed = '*' + $trimmed
                    }
                    elseif ($trimmed.IndexOf('.') -lt 0) {
                        $trimmed = '*.' + $trimmed
                    }
                }
            }

            $result.Add($trimmed)
        }
    }

    return ,$result
}

function Test-MatchesAnyWildcard {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$CandidateName,

        [Parameter(Mandatory = $false)]
        [string[]]$Patterns
    )

    if ($null -eq $Patterns -or $Patterns.Count -eq 0) {
        return $false
    }

    foreach ($pat in $Patterns) {
        if ($CandidateName -ilike $pat) {
            return $true
        }
    }

    return $false
}

function Test-IsArchiveFileName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName
    )

    $ext = [System.IO.Path]::GetExtension($FileName)
    if ([string]::IsNullOrWhiteSpace($ext)) {
        return $false
    }

    $lowerExt = $ext.ToLowerInvariant()
    foreach ($supportedExt in $script:SupportedArchiveExtensions) {
        if ($lowerExt -eq $supportedExt) {
            return $true
        }
    }

    return $false
}

function Test-PatternTargetsArchive {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Pattern
    )

    $lower = $Pattern.Trim().ToLowerInvariant()
    foreach ($ext in $script:SupportedArchiveExtensions) {
        if ($lower.EndsWith($ext)) {
            return $true
        }
    }
    return $false
}

function Resolve-SevenZipExecutable {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$ExplicitPath
    )

    if (-not [string]::IsNullOrWhiteSpace($ExplicitPath)) {
        $fullExplicit = [System.IO.Path]::GetFullPath($ExplicitPath.Trim())
        if (Test-Path -LiteralPath $fullExplicit -PathType Leaf) {
            return $fullExplicit
        }
        return $null
    }

    $candidates = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($env:ProgramFiles)) {
        $candidates.Add((Join-Path -Path $env:ProgramFiles -ChildPath '7-Zip\7z.exe'))
    }
    if (-not [string]::IsNullOrWhiteSpace(${env:ProgramFiles(x86)})) {
        $candidates.Add((Join-Path -Path ${env:ProgramFiles(x86)} -ChildPath '7-Zip\7z.exe'))
    }

    foreach ($cand in $candidates) {
        if (Test-Path -LiteralPath $cand -PathType Leaf) {
            return $cand
        }
    }

    $cmd = Get-Command -Name '7z.exe' -ErrorAction SilentlyContinue
    if ($null -ne $cmd -and -not [string]::IsNullOrWhiteSpace($cmd.Source)) {
        return $cmd.Source
    }

    return $null
}

function Get-TextEncodingInstance {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$EncodingName
    )

    switch ($EncodingName) {
        'UTF8'             { return (New-Object System.Text.UTF8Encoding($false, $false)) }
        'Windows1251'      { return [System.Text.Encoding]::GetEncoding(1251) }
        'OEM866'           { return [System.Text.Encoding]::GetEncoding(866) }
        'Unicode'          { return [System.Text.Encoding]::Unicode }
        'BigEndianUnicode' { return [System.Text.Encoding]::BigEndianUnicode }
        'ASCII'            { return [System.Text.Encoding]::ASCII }
        default            { return (New-Object System.Text.UTF8Encoding($false, $false)) }
    }
}

function Get-FileInspectionResult {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Stream]$Stream,

        [Parameter(Mandatory = $true)]
        [string]$RequestedEncoding,

        [Parameter(Mandatory = $true)]
        [bool]$AllowBinary
    )

    $sampleSize = 8192
    $buffer = New-Object byte[] $sampleSize
    $bytesRead = $Stream.Read($buffer, 0, $sampleSize)
    $null = $Stream.Seek(0, [System.IO.SeekOrigin]::Begin)

    if ($bytesRead -eq 0) {
        $emptyEnc = if ($RequestedEncoding -eq 'Auto') {
            New-Object System.Text.UTF8Encoding($false, $false)
        }
        else {
            Get-TextEncodingInstance -EncodingName $RequestedEncoding
        }
        return [pscustomobject]@{
            IsBinary = $false
            Encoding = $emptyEnc
            HasBom   = $false
        }
    }

    # Проверка BOM (Byte Order Mark)
    $bomEncoding = $null
    $hasBom = $false
    if ($bytesRead -ge 4 -and $buffer[0] -eq 0xFF -and $buffer[1] -eq 0xFE -and $buffer[2] -eq 0x00 -and $buffer[3] -eq 0x00) {
        $bomEncoding = [System.Text.Encoding]::UTF32
        $hasBom = $true
    }
    elseif ($bytesRead -ge 4 -and $buffer[0] -eq 0x00 -and $buffer[1] -eq 0x00 -and $buffer[2] -eq 0xFE -and $buffer[3] -eq 0xFF) {
        $bomEncoding = New-Object System.Text.UTF32Encoding($true, $true)
        $hasBom = $true
    }
    elseif ($bytesRead -ge 3 -and $buffer[0] -eq 0xEF -and $buffer[1] -eq 0xBB -and $buffer[2] -eq 0xBF) {
        $bomEncoding = New-Object System.Text.UTF8Encoding($true, $false)
        $hasBom = $true
    }
    elseif ($bytesRead -ge 2 -and $buffer[0] -eq 0xFF -and $buffer[1] -eq 0xFE) {
        $bomEncoding = [System.Text.Encoding]::Unicode
        $hasBom = $true
    }
    elseif ($bytesRead -ge 2 -and $buffer[0] -eq 0xFE -and $buffer[1] -eq 0xFF) {
        $bomEncoding = [System.Text.Encoding]::BigEndianUnicode
        $hasBom = $true
    }

    # Проверка на бинарный файл (нулевые байты при отсутствии UTF-16/UTF-32 BOM и не-UTF16 явной кодировке)
    $isUtf16Explicit = ($RequestedEncoding -eq 'Unicode' -or $RequestedEncoding -eq 'BigEndianUnicode')
    if (-not $AllowBinary -and -not $hasBom -and -not $isUtf16Explicit) {
        for ($i = 0; $i -lt $bytesRead; $i++) {
            if ($buffer[$i] -eq 0) {
                return [pscustomobject]@{
                    IsBinary = $true
                    Encoding = $null
                    HasBom   = $false
                }
            }
        }
    }

    if ($RequestedEncoding -ne 'Auto') {
        return [pscustomobject]@{
            IsBinary = $false
            Encoding = (Get-TextEncodingInstance -EncodingName $RequestedEncoding)
            HasBom   = $hasBom
        }
    }

    if ($hasBom -and $null -ne $bomEncoding) {
        return [pscustomobject]@{
            IsBinary = $false
            Encoding = $bomEncoding
            HasBom   = $true
        }
    }

    # Автоопределение между UTF-8 (без BOM) и Windows-1251
    $checkLen = $bytesRead
    if ($bytesRead -eq $sampleSize) {
        $trim = 0
        while ($trim -lt 3 -and ($checkLen - 1 - $trim) -ge 0) {
            $b = $buffer[$checkLen - 1 - $trim]
            if (($b -band 0x80) -eq 0) {
                break
            }
            $trim++
            if (($b -band 0xC0) -eq 0xC0) {
                $checkLen -= $trim
                break
            }
        }
    }

    $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
    try {
        $null = $strictUtf8.GetString($buffer, 0, $checkLen)
        return [pscustomobject]@{
            IsBinary = $false
            Encoding = (New-Object System.Text.UTF8Encoding($false, $false))
            HasBom   = $false
        }
    }
    catch [System.Text.DecoderFallbackException] {
        return [pscustomobject]@{
            IsBinary = $false
            Encoding = [System.Text.Encoding]::GetEncoding(1251)
            HasBom   = $false
        }
    }
}

function Find-MatchesInLine {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$LineText,

        [Parameter(Mandatory = $true)]
        [string]$SearchQuery,

        [Parameter(Mandatory = $false)]
        [System.Text.RegularExpressions.Regex]$CompiledRegex,

        [Parameter(Mandatory = $true)]
        [System.StringComparison]$StringComparison
    )

    $hits = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrEmpty($LineText)) {
        return ,$hits
    }

    if ($null -ne $CompiledRegex) {
        $rxMatches = $CompiledRegex.Matches($LineText)
        foreach ($m in $rxMatches) {
            if ($m.Success) {
                $hits.Add([pscustomobject]@{
                    Column = ($m.Index + 1)
                    Length = $m.Length
                    Value  = $m.Value
                })
            }
        }
    }
    else {
        $queryLen = $SearchQuery.Length
        $searchStart = 0
        while ($searchStart -le ($LineText.Length - $queryLen)) {
            $idx = $LineText.IndexOf($SearchQuery, $searchStart, $StringComparison)
            if ($idx -lt 0) {
                break
            }
            $hits.Add([pscustomobject]@{
                Column = ($idx + 1)
                Length = $queryLen
                Value  = $LineText.Substring($idx, $queryLen)
            })
            $searchStart = $idx + [Math]::Max(1, $queryLen)
        }
    }

    return ,$hits
}

function Format-LinePreview {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$LineText,

        [Parameter(Mandatory = $true)]
        [int]$FirstMatchColumn,

        [Parameter(Mandatory = $true)]
        [int]$MaxPreviewLength
    )

    $clean = $LineText.Replace("`r", '').Replace("`n", '')

    if ($MaxPreviewLength -le 0 -or $clean.Length -le $MaxPreviewLength) {
        return $clean
    }

    $matchZeroIdx = [Math]::Max(0, $FirstMatchColumn - 1)
    $half = [int][Math]::Floor($MaxPreviewLength / 2)
    $start = [Math]::Max(0, $matchZeroIdx - $half)
    if (($start + $MaxPreviewLength) -gt $clean.Length) {
        $start = [Math]::Max(0, $clean.Length - $MaxPreviewLength)
    }

    $slice = $clean.Substring($start, [Math]::Min($MaxPreviewLength, $clean.Length - $start))
    $prefix = if ($start -gt 0) { '...' } else { '' }
    $suffix = if (($start + $slice.Length) -lt $clean.Length) { '...' } else { '' }
    return ('{0}{1}{2}' -f $prefix, $slice, $suffix)
}

function Test-ArchiveEntryAllowed {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$EntryRelativePath,

        [Parameter(Mandatory = $true)]
        [bool]$IsNestedArchive,

        [Parameter(Mandatory = $false)]
        [string[]]$InnerIncludePatterns,

        [Parameter(Mandatory = $false)]
        [string[]]$ExcludePatterns
    )

    $normalized = $EntryRelativePath.Replace('/', '\').TrimStart('\')
    $segments = @($normalized -split '\\' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($segments.Count -eq 0) {
        return $false
    }

    $fileName = $segments[$segments.Count - 1]

    if ($null -ne $ExcludePatterns -and $ExcludePatterns.Count -gt 0) {
        foreach ($seg in $segments) {
            if (Test-MatchesAnyWildcard -CandidateName $seg -Patterns $ExcludePatterns) {
                return $false
            }
        }
    }

    if (-not $IsNestedArchive -and $null -ne $InnerIncludePatterns -and $InnerIncludePatterns.Count -gt 0) {
        if (-not (Test-MatchesAnyWildcard -CandidateName $fileName -Patterns $InnerIncludePatterns)) {
            return $false
        }
    }

    return $true
}

function Search-ReadableStream {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Stream]$Stream,

        [Parameter(Mandatory = $true)]
        [string]$DisplayPath,

        [Parameter(Mandatory = $false)]
        [string]$ArchivePath,

        [Parameter(Mandatory = $false)]
        [string]$ArchiveEntry,

        [Parameter(Mandatory = $true)]
        [hashtable]$Config,

        [Parameter(Mandatory = $true)]
        [hashtable]$State
    )

    if ($State.LimitReached) {
        return
    }

    $inspection = Get-FileInspectionResult -Stream $Stream -RequestedEncoding $Config.Encoding -AllowBinary $Config.IncludeBinary
    if ($inspection.IsBinary) {
        $State.SkippedBinary++
        Write-Log -Level 'DEBUG' -Message ('Пропущен бинарный файл: "{0}"' -f $DisplayPath)
        return
    }

    $State.ScannedFiles++
    if (-not [string]::IsNullOrWhiteSpace($ArchivePath)) {
        $State.ScannedArchiveFiles++
    }

    $streamReader = $null
    try {
        # leaveOpen = $true, чтобы вызывающий код сам управлял жизненным циклом базового потока
        $streamReader = New-Object System.IO.StreamReader($Stream, $inspection.Encoding, $true, 4096, $true)

        $fileMatches = New-Object System.Collections.Generic.List[object]
        $fileDisplayBlocks = New-Object System.Collections.Generic.List[string]
        $beforeQueue = New-Object System.Collections.Generic.Queue[object]
        $lastPrintedLineNum = 0
        $afterRemaining = 0
        $lineNumber = 0
        $fileMatchOccurrences = 0

        while ($null -ne ($line = $streamReader.ReadLine())) {
            $lineNumber++
            $hits = Find-MatchesInLine -LineText $line -SearchQuery $Config.Query -CompiledRegex $Config.CompiledRegex -StringComparison $Config.StringComparison

            if ($hits.Count -gt 0) {
                $columns = New-Object System.Collections.Generic.List[int]
                $matchedValues = New-Object System.Collections.Generic.List[string]
                foreach ($h in $hits) {
                    $columns.Add([int]$h.Column)
                    $matchedValues.Add([string]$h.Value)
                }

                $previewText = Format-LinePreview -LineText $line -FirstMatchColumn $columns[0] -MaxPreviewLength $Config.MaxPreview

                $matchObj = [pscustomobject]@{
                    FilePath     = $DisplayPath
                    ArchivePath  = if ([string]::IsNullOrWhiteSpace($ArchivePath)) { $null } else { $ArchivePath }
                    ArchiveEntry = if ([string]::IsNullOrWhiteSpace($ArchiveEntry)) { $null } else { $ArchiveEntry }
                    LineNumber   = $lineNumber
                    Columns      = $columns.ToArray()
                    MatchCount   = $hits.Count
                    Matches      = $matchedValues.ToArray()
                    LineText     = $previewText
                }

                $fileMatches.Add($matchObj)
                $State.AllResults.Add($matchObj)
                $fileMatchOccurrences += $hits.Count
                $State.TotalMatches += $hits.Count

                if (-not $Config.FilesOnly) {
                    if ($Config.ContextLines -gt 0 -and $beforeQueue.Count -gt 0) {
                        foreach ($ctxItem in $beforeQueue) {
                            if ($ctxItem.LineNumber -gt $lastPrintedLineNum) {
                                $ctxPreview = Format-LinePreview -LineText $ctxItem.Text -FirstMatchColumn 1 -MaxPreviewLength $Config.MaxPreview
                                $fileDisplayBlocks.Add(('    [контекст] Строка {0}: {1}' -f $ctxItem.LineNumber, $ctxPreview))
                                $lastPrintedLineNum = $ctxItem.LineNumber
                            }
                        }
                    }

                    $posLabel = if ($columns.Count -eq 1) {
                        'поз. {0}' -f $columns[0]
                    }
                    else {
                        'поз. {0}' -f ($columns -join ', ')
                    }

                    $fileDisplayBlocks.Add(('  Строка {0}, {1}: {2}' -f $lineNumber, $posLabel, $previewText))
                    $lastPrintedLineNum = $lineNumber
                    $afterRemaining = $Config.ContextLines
                }

                if ($Config.MaxMatches -gt 0 -and $State.TotalMatches -ge $Config.MaxMatches) {
                    $State.LimitReached = $true
                    break
                }
            }
            elseif ($afterRemaining -gt 0 -and -not $Config.FilesOnly) {
                if ($lineNumber -gt $lastPrintedLineNum) {
                    $ctxPreview = Format-LinePreview -LineText $line -FirstMatchColumn 1 -MaxPreviewLength $Config.MaxPreview
                    $fileDisplayBlocks.Add(('    [контекст] Строка {0}: {1}' -f $lineNumber, $ctxPreview))
                    $lastPrintedLineNum = $lineNumber
                }
                $afterRemaining--
            }

            if ($Config.ContextLines -gt 0) {
                $beforeQueue.Enqueue([pscustomobject]@{ LineNumber = $lineNumber; Text = $line })
                while ($beforeQueue.Count -gt $Config.ContextLines) {
                    $null = $beforeQueue.Dequeue()
                }
            }
        }

        if ($fileMatches.Count -gt 0) {
            Clear-ConsoleProgress
            $State.MatchedFiles++
            $State.ReportLines.Add('')
            [Console]::Out.WriteLine('')

            $fileTitle = '[ФАЙЛ #{0}] {1} (совпадений: {2}, строк: {3})' -f $State.MatchedFiles, $DisplayPath, $fileMatchOccurrences, $fileMatches.Count
            $State.ReportLines.Add($fileTitle)
            [Console]::Out.WriteLine($fileTitle)

            if (-not $Config.FilesOnly) {
                foreach ($dispLine in $fileDisplayBlocks) {
                    $State.ReportLines.Add($dispLine)
                    [Console]::Out.WriteLine($dispLine)
                }
            }
        }
    }
    finally {
        if ($null -ne $streamReader) {
            $streamReader.Dispose()
        }
    }
}

function Copy-StreamWithLimit {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Stream]$SourceStream,

        [Parameter(Mandatory = $true)]
        [int64]$MaxBytes
    )

    $memStream = New-Object System.IO.MemoryStream
    $buf = New-Object byte[] 65536
    $totalRead = [int64]0

    while ($true) {
        $readCount = $SourceStream.Read($buf, 0, $buf.Length)
        if ($readCount -le 0) {
            break
        }
        $totalRead += $readCount
        if ($MaxBytes -gt 0 -and $totalRead -gt $MaxBytes) {
            $memStream.Dispose()
            return $null
        }
        $memStream.Write($buf, 0, $readCount)
    }

    $null = $memStream.Seek(0, [System.IO.SeekOrigin]::Begin)
    return $memStream
}

function Initialize-ArchiveTempRoot {
    [CmdletBinding()]
    param()

    if ([string]::IsNullOrWhiteSpace($script:ArchiveTempRoot)) {
        $runId = [System.Guid]::NewGuid().ToString('N').Substring(0, 10)
        $script:ArchiveTempRoot = Join-Path -Path $env:TEMP -ChildPath ('ShellKit_SearchArc_{0}' -f $runId)
    }
    if (-not (Test-Path -LiteralPath $script:ArchiveTempRoot -PathType Container)) {
        $null = New-Item -Path $script:ArchiveTempRoot -ItemType Directory -Force -Confirm:$false
    }
    return $script:ArchiveTempRoot
}

function Search-ZipArchiveStream {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Stream]$ArchiveStream,

        [Parameter(Mandatory = $true)]
        [string]$RootArchivePath,

        [Parameter(Mandatory = $true)]
        [string]$DisplayPrefix,

        [Parameter(Mandatory = $false)]
        [string]$EntryPrefix,

        [Parameter(Mandatory = $true)]
        [int]$CurrentDepth,

        [Parameter(Mandatory = $true)]
        [hashtable]$Config,

        [Parameter(Mandatory = $true)]
        [hashtable]$State
    )

    $zipArchive = $null
    try {
        $zipArchive = New-Object System.IO.Compression.ZipArchive($ArchiveStream, [System.IO.Compression.ZipArchiveMode]::Read, $true)
        $State.ArchivesInspected++

        $totalArchiveReadBytes = [int64]0

        foreach ($entry in $zipArchive.Entries) {
            if ($State.LimitReached) {
                break
            }

            # Пропускаем каталоги внутри ZIP
            if ([string]::IsNullOrEmpty($entry.Name) -or $entry.FullName.EndsWith('/') -or $entry.FullName.EndsWith('\')) {
                continue
            }

            $cleanEntryPath = $entry.FullName.Replace('/', '\').TrimStart('\')
            $isNestedArchive = Test-IsArchiveFileName -FileName $entry.Name

            if (-not (Test-ArchiveEntryAllowed -EntryRelativePath $cleanEntryPath -IsNestedArchive $isNestedArchive -InnerIncludePatterns $Config.InnerIncludePatterns -ExcludePatterns $Config.ExcludePatterns)) {
                continue
            }

            $entryDisplayPath = '{0} -> {1}' -f $DisplayPrefix, $cleanEntryPath
            $combinedEntry = if ([string]::IsNullOrWhiteSpace($EntryPrefix)) {
                $cleanEntryPath
            }
            else {
                '{0} -> {1}' -f $EntryPrefix, $cleanEntryPath
            }

            # Проверка лимита размера отдельного файла и суммарного лимита архива
            if (-not $isNestedArchive -and $Config.MaxFileSizeBytes -gt 0 -and $entry.Length -gt $Config.MaxFileSizeBytes) {
                $State.SkippedTooLarge++
                Write-Log -Level 'DEBUG' -Message ('Пропущен слишком большой файл внутри архива ({0} байт): "{1}"' -f $entry.Length, $entryDisplayPath)
                continue
            }

            if ($Config.MaxArchiveExtractBytes -gt 0 -and ($totalArchiveReadBytes + $entry.Length) -gt $Config.MaxArchiveExtractBytes) {
                $State.SkippedArchives++
                Write-Log -Level 'WARNING' -Message ('Архив "{0}" превышает лимит -MaxArchiveExtractMB ({1} МБ): дальнейшее чтение архива остановлено.' -f $DisplayPrefix, $Config.MaxArchiveExtractMB)
                break
            }

            if ($isNestedArchive) {
                if ($CurrentDepth -ge $Config.MaxArchiveDepth) {
                    $State.SkippedArchives++
                    Write-Log -Level 'DEBUG' -Message ('Достигнута максимальная глубина вложенных архивов ({0}), пропущен: "{1}"' -f $Config.MaxArchiveDepth, $entryDisplayPath)
                    continue
                }

                $nestedLimit = if ($Config.MaxArchiveExtractBytes -gt 0) { $Config.MaxArchiveExtractBytes } else { [int64]0 }
                $entryStream = $null
                $memStream = $null
                $tempNestedPath = $null
                try {
                    $entryStream = $entry.Open()
                    $memStream = Copy-StreamWithLimit -SourceStream $entryStream -MaxBytes $nestedLimit
                    if ($null -eq $memStream) {
                        $State.SkippedArchives++
                        Write-Log -Level 'WARNING' -Message ('Вложенный архив превышает лимит размера и пропущен: "{0}"' -f $entryDisplayPath)
                        continue
                    }
                    $totalArchiveReadBytes += $memStream.Length

                    $nestedExt = [System.IO.Path]::GetExtension($entry.Name).ToLowerInvariant()
                    if ($nestedExt -eq '.zip') {
                        Search-ZipArchiveStream `
                            -ArchiveStream $memStream `
                            -RootArchivePath $RootArchivePath `
                            -DisplayPrefix $entryDisplayPath `
                            -EntryPrefix $combinedEntry `
                            -CurrentDepth ($CurrentDepth + 1) `
                            -Config $Config `
                            -State $State
                    }
                    else {
                        $tempRoot = Initialize-ArchiveTempRoot
                        $safeNestedName = 'nested_{0}{1}' -f ([System.Guid]::NewGuid().ToString('N').Substring(0, 10)), $nestedExt
                        $tempNestedPath = Join-Path -Path $tempRoot -ChildPath $safeNestedName
                        [System.IO.File]::WriteAllBytes($tempNestedPath, $memStream.ToArray())
                        Search-SevenZipArchiveFile `
                            -ArchiveFilePath $tempNestedPath `
                            -RootArchivePath $RootArchivePath `
                            -DisplayPrefix $entryDisplayPath `
                            -EntryPrefix $combinedEntry `
                            -CurrentDepth ($CurrentDepth + 1) `
                            -Config $Config `
                            -State $State
                    }
                }
                catch {
                    $State.SkippedArchives++
                    Write-Log -Level 'WARNING' -Message ('Не удалось прочитать вложенный архив "{0}": {1}' -f $entryDisplayPath, $_.Exception.Message)
                }
                finally {
                    if ($null -ne $memStream) { $memStream.Dispose() }
                    if ($null -ne $entryStream) { $entryStream.Dispose() }
                    if (-not [string]::IsNullOrWhiteSpace($tempNestedPath) -and (Test-Path -LiteralPath $tempNestedPath -PathType Leaf)) {
                        Remove-Item -LiteralPath $tempNestedPath -Force -ErrorAction SilentlyContinue
                    }
                }
                continue
            }

            $entryStream = $null
            $memStream = $null
            try {
                $entryStream = $entry.Open()
                $effectiveLimit = $Config.MaxFileSizeBytes
                if ($Config.MaxArchiveExtractBytes -gt 0) {
                    $remainingArcBytes = $Config.MaxArchiveExtractBytes - $totalArchiveReadBytes
                    if ($remainingArcBytes -le 0) {
                        $State.SkippedArchives++
                        break
                    }
                    if ($effectiveLimit -eq 0 -or $remainingArcBytes -lt $effectiveLimit) {
                        $effectiveLimit = $remainingArcBytes
                    }
                }

                $memStream = Copy-StreamWithLimit -SourceStream $entryStream -MaxBytes $effectiveLimit
                if ($null -eq $memStream) {
                    $State.SkippedTooLarge++
                    Write-Log -Level 'DEBUG' -Message ('Пропущен файл внутри архива, превысивший лимит размера при распаковке: "{0}"' -f $entryDisplayPath)
                    continue
                }

                $totalArchiveReadBytes += $memStream.Length
                Write-ConsoleProgress -Stage 'Поиск в архиве' -Processed $State.ProcessedTopObjects -Total $State.TotalTopObjects -Detail $cleanEntryPath -ExtraCounter (Format-SearchProgressExtra -State $State)
                Search-ReadableStream `
                    -Stream $memStream `
                    -DisplayPath $entryDisplayPath `
                    -ArchivePath $RootArchivePath `
                    -ArchiveEntry $combinedEntry `
                    -Config $Config `
                    -State $State
            }
            catch {
                $State.ReadErrors++
                Write-Log -Level 'WARNING' -Message ('Не удалось прочитать файл внутри архива "{0}": {1}' -f $entryDisplayPath, $_.Exception.Message)
            }
            finally {
                if ($null -ne $memStream) { $memStream.Dispose() }
                if ($null -ne $entryStream) { $entryStream.Dispose() }
            }
        }
    }
    finally {
        if ($null -ne $zipArchive) {
            $zipArchive.Dispose()
        }
    }
}

function Search-SevenZipArchiveFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ArchiveFilePath,

        [Parameter(Mandatory = $true)]
        [string]$RootArchivePath,

        [Parameter(Mandatory = $true)]
        [string]$DisplayPrefix,

        [Parameter(Mandatory = $false)]
        [string]$EntryPrefix,

        [Parameter(Mandatory = $true)]
        [int]$CurrentDepth,

        [Parameter(Mandatory = $true)]
        [hashtable]$Config,

        [Parameter(Mandatory = $true)]
        [hashtable]$State
    )

    if ([string]::IsNullOrWhiteSpace($Config.SevenZipExe)) {
        $State.SkippedArchives++
        if (-not $State.WarnedMissingSevenZip) {
            $State.WarnedMissingSevenZip = $true
            Write-Log -Level 'WARNING' -Message ('Для поиска внутри архивов не-ZIP (обнаружен "{0}") не найден 7z.exe. Установите 7-Zip или укажите путь через -SevenZipPath (формат .zip работает без 7-Zip).' -f $DisplayPrefix)
        }
        return
    }

    # 1. Предварительный анализ оглавления архива (без зависания на пароле: -p"" -y)
    # В PowerShell 5.1 при $ErrorActionPreference='Stop' вывод native stderr через 2>&1 вызывает исключение,
    # поэтому временно переключаем на Continue на время вызова 7z.exe.
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $listOutput = & $Config.SevenZipExe 'l' '-slt' '-p""' '-y' '--' $ArchiveFilePath 2>&1
        $listExitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $prevEap
    }
    if ($listExitCode -ne 0) {
        $State.SkippedArchives++
        $listText = ($listOutput | Out-String)
        if ($listText -imatch 'Wrong password|Can not open encrypted|Encrypted') {
            Write-Log -Level 'WARNING' -Message ('Архив защищён паролем и пропущен: "{0}".' -f $DisplayPrefix)
        }
        else {
            Write-Log -Level 'WARNING' -Message ('Не удалось прочитать оглавление архива "{0}" (код 7z: {1}).' -f $DisplayPrefix, $listExitCode)
        }
        return
    }

    $totalUncompressedBytes = [int64]0
    $hasEncryptedEntries = $false
    foreach ($lineObj in $listOutput) {
        $l = [string]$lineObj
        if ($l -eq 'Encrypted = +') {
            $hasEncryptedEntries = $true
        }
        elseif ($l -match '^Size = (\d+)$') {
            $entryBytes = [int64]0
            if ([int64]::TryParse($Matches[1], [ref]$entryBytes)) {
                $totalUncompressedBytes += $entryBytes
            }
        }
    }

    if ($hasEncryptedEntries) {
        $State.SkippedArchives++
        Write-Log -Level 'WARNING' -Message ('Архив содержит зашифрованные файлы и пропущен (без ввода пароля): "{0}".' -f $DisplayPrefix)
        return
    }

    if ($Config.MaxArchiveExtractBytes -gt 0 -and $totalUncompressedBytes -gt $Config.MaxArchiveExtractBytes) {
        $State.SkippedArchives++
        $sizeMB = [Math]::Round($totalUncompressedBytes / 1MB, 1)
        Write-Log -Level 'WARNING' -Message ('Архив "{0}" пропущен: распакованный размер ({1} МБ) превышает лимит -MaxArchiveExtractMB ({2} МБ).' -f $DisplayPrefix, $sizeMB, $Config.MaxArchiveExtractMB)
        return
    }

    # 2. Безопасная временная распаковка в изолированный каталог
    $tempRoot = Initialize-ArchiveTempRoot
    $extractDir = Join-Path -Path $tempRoot -ChildPath ('ext_{0}' -f ([System.Guid]::NewGuid().ToString('N').Substring(0, 10)))
    $null = New-Item -Path $extractDir -ItemType Directory -Force -Confirm:$false

    try {
        $prevEapExt = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        try {
            $extractOutput = & $Config.SevenZipExe 'x' ('-o{0}' -f $extractDir) '-p""' '-y' '--' $ArchiveFilePath 2>&1
            $extractExitCode = $LASTEXITCODE
        }
        finally {
            $ErrorActionPreference = $prevEapExt
        }
        if ($extractExitCode -ne 0) {
            $State.SkippedArchives++
            $errSnippet = (($extractOutput | Select-Object -Last 5) -join ' ').Trim()
            Write-Log -Level 'WARNING' -Message ('Не удалось распаковать архив "{0}" (код 7z: {1}): {2}' -f $DisplayPrefix, $extractExitCode, $errSnippet)
            return
        }

        $State.ArchivesInspected++
        $normExtractRoot = [System.IO.Path]::GetFullPath($extractDir).TrimEnd('\') + '\'

        $extractedFiles = New-Object System.Collections.Generic.List[System.IO.FileInfo]
        $dirStack = New-Object System.Collections.Generic.Stack[System.IO.DirectoryInfo]
        $dirStack.Push((Get-Item -LiteralPath $extractDir -Force))

        while ($dirStack.Count -gt 0) {
            $curDir = $dirStack.Pop()
            foreach ($fi in @($curDir.GetFiles())) {
                if (($fi.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                    $State.SkippedReparse++
                    continue
                }
                $extractedFiles.Add($fi)
            }
            $subs = @($curDir.GetDirectories())
            for ($si = $subs.Count - 1; $si -ge 0; $si--) {
                $subDir = $subs[$si]
                if (($subDir.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                    $State.SkippedReparse++
                    continue
                }
                $dirStack.Push($subDir)
            }
        }

        foreach ($exFile in $extractedFiles) {
            if ($State.LimitReached) {
                break
            }

            $fullEx = [System.IO.Path]::GetFullPath($exFile.FullName)
            if (-not $fullEx.StartsWith($normExtractRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                # Защита от выхода за пределы временного каталога
                continue
            }

            $relPath = $fullEx.Substring($normExtractRoot.Length)
            $isNestedArchive = Test-IsArchiveFileName -FileName $exFile.Name

            if (-not (Test-ArchiveEntryAllowed -EntryRelativePath $relPath -IsNestedArchive $isNestedArchive -InnerIncludePatterns $Config.InnerIncludePatterns -ExcludePatterns $Config.ExcludePatterns)) {
                continue
            }

            $entryDisplayPath = '{0} -> {1}' -f $DisplayPrefix, $relPath
            $combinedEntry = if ([string]::IsNullOrWhiteSpace($EntryPrefix)) {
                $relPath
            }
            else {
                '{0} -> {1}' -f $EntryPrefix, $relPath
            }

            if ($isNestedArchive) {
                if ($CurrentDepth -ge $Config.MaxArchiveDepth) {
                    $State.SkippedArchives++
                    Write-Log -Level 'DEBUG' -Message ('Достигнута максимальная глубина вложенных архивов ({0}), пропущен: "{1}"' -f $Config.MaxArchiveDepth, $entryDisplayPath)
                    continue
                }

                Search-ArchiveFile `
                    -ArchiveFilePath $exFile.FullName `
                    -RootArchivePath $RootArchivePath `
                    -DisplayPrefix $entryDisplayPath `
                    -EntryPrefix $combinedEntry `
                    -CurrentDepth ($CurrentDepth + 1) `
                    -Config $Config `
                    -State $State
                continue
            }

            if ($Config.MaxFileSizeBytes -gt 0 -and $exFile.Length -gt $Config.MaxFileSizeBytes) {
                $State.SkippedTooLarge++
                Write-Log -Level 'DEBUG' -Message ('Пропущен слишком большой файл внутри архива ({0} байт): "{1}"' -f $exFile.Length, $entryDisplayPath)
                continue
            }

            $fs = $null
            try {
                Write-ConsoleProgress -Stage 'Поиск в архиве' -Processed $State.ProcessedTopObjects -Total $State.TotalTopObjects -Detail $relPath -ExtraCounter (Format-SearchProgressExtra -State $State)
                $fs = New-Object System.IO.FileStream(
                    $exFile.FullName,
                    [System.IO.FileMode]::Open,
                    [System.IO.FileAccess]::Read,
                    ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
                )
                Search-ReadableStream `
                    -Stream $fs `
                    -DisplayPath $entryDisplayPath `
                    -ArchivePath $RootArchivePath `
                    -ArchiveEntry $combinedEntry `
                    -Config $Config `
                    -State $State
            }
            catch {
                $State.ReadErrors++
                Write-Log -Level 'WARNING' -Message ('Не удалось прочитать извлечённый файл "{0}": {1}' -f $entryDisplayPath, $_.Exception.Message)
            }
            finally {
                if ($null -ne $fs) {
                    $fs.Dispose()
                }
            }
        }
    }
    finally {
        if (Test-Path -LiteralPath $extractDir -PathType Container) {
            Remove-Item -LiteralPath $extractDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Search-ArchiveFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ArchiveFilePath,

        [Parameter(Mandatory = $true)]
        [string]$RootArchivePath,

        [Parameter(Mandatory = $true)]
        [string]$DisplayPrefix,

        [Parameter(Mandatory = $false)]
        [string]$EntryPrefix,

        [Parameter(Mandatory = $true)]
        [int]$CurrentDepth,

        [Parameter(Mandatory = $true)]
        [hashtable]$Config,

        [Parameter(Mandatory = $true)]
        [hashtable]$State
    )

    if ($State.LimitReached) {
        return
    }

    $ext = [System.IO.Path]::GetExtension($ArchiveFilePath).ToLowerInvariant()
    if ($ext -eq '.zip') {
        $fs = $null
        $fallbackTo7z = $false
        try {
            $fs = New-Object System.IO.FileStream(
                $ArchiveFilePath,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
            )
            Search-ZipArchiveStream `
                -ArchiveStream $fs `
                -RootArchivePath $RootArchivePath `
                -DisplayPrefix $DisplayPrefix `
                -EntryPrefix $EntryPrefix `
                -CurrentDepth $CurrentDepth `
                -Config $Config `
                -State $State
        }
        catch [System.IO.InvalidDataException], [System.NotSupportedException] {
            if (-not [string]::IsNullOrWhiteSpace($Config.SevenZipExe)) {
                $fallbackTo7z = $true
                Write-Log -Level 'DEBUG' -Message ('Встроенный парсер ZIP не смог открыть "{0}" ({1}); пробуем через 7z.exe...' -f $DisplayPrefix, $_.Exception.Message)
            }
            else {
                $State.SkippedArchives++
                Write-Log -Level 'WARNING' -Message ('Не удалось открыть ZIP-архив "{0}": {1}' -f $DisplayPrefix, $_.Exception.Message)
            }
        }
        catch {
            $State.SkippedArchives++
            Write-Log -Level 'WARNING' -Message ('Ошибка при чтении ZIP-архива "{0}": {1}' -f $DisplayPrefix, $_.Exception.Message)
        }
        finally {
            if ($null -ne $fs) {
                $fs.Dispose()
            }
        }

        if ($fallbackTo7z) {
            Search-SevenZipArchiveFile `
                -ArchiveFilePath $ArchiveFilePath `
                -RootArchivePath $RootArchivePath `
                -DisplayPrefix $DisplayPrefix `
                -EntryPrefix $EntryPrefix `
                -CurrentDepth $CurrentDepth `
                -Config $Config `
                -State $State
        }
        return
    }

    Search-SevenZipArchiveFile `
        -ArchiveFilePath $ArchiveFilePath `
        -RootArchivePath $RootArchivePath `
        -DisplayPrefix $DisplayPrefix `
        -EntryPrefix $EntryPrefix `
        -CurrentDepth $CurrentDepth `
        -Config $Config `
        -State $State
}

function Get-FilesToSearch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$TargetPaths,

        [Parameter(Mandatory = $true)]
        [bool]$Recurse,

        [Parameter(Mandatory = $true)]
        [bool]$SearchArchives,

        [Parameter(Mandatory = $false)]
        [string[]]$IncludePatterns,

        [Parameter(Mandatory = $false)]
        [string[]]$ArchiveIncludePatterns,

        [Parameter(Mandatory = $false)]
        [string[]]$ExcludePatterns,

        [Parameter(Mandatory = $true)]
        [ref]$SkippedReparseRef,

        [Parameter(Mandatory = $true)]
        [ref]$AccessErrorsRef
    )

    $discoveredFiles = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    $seenPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    $hasInclude = ($null -ne $IncludePatterns -and $IncludePatterns.Count -gt 0)
    $hasArchiveSpecificInclude = ($null -ne $ArchiveIncludePatterns -and $ArchiveIncludePatterns.Count -gt 0)
    $hasExclude = ($null -ne $ExcludePatterns -and $ExcludePatterns.Count -gt 0)

    Write-ConsoleProgress -Stage 'Поиск файлов' -Processed 0 -Detail ($TargetPaths[0]) -ForceRender

    foreach ($rawTarget in $TargetPaths) {
        $fullTarget = [System.IO.Path]::GetFullPath($rawTarget)

        if (Test-Path -LiteralPath $fullTarget -PathType Leaf) {
            $fi = Get-Item -LiteralPath $fullTarget -Force
            if (($fi.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                $SkippedReparseRef.Value++
                Write-Log -Level 'DEBUG' -Message ('Пропущена символическая ссылка на файл: "{0}"' -f $fi.FullName)
                continue
            }
            if ($hasExclude -and (Test-MatchesAnyWildcard -CandidateName $fi.Name -Patterns $ExcludePatterns)) {
                continue
            }
            $isArc = $SearchArchives -and (Test-IsArchiveFileName -FileName $fi.Name)
            if ($isArc) {
                if ($hasArchiveSpecificInclude -and -not (Test-MatchesAnyWildcard -CandidateName $fi.Name -Patterns $ArchiveIncludePatterns)) {
                    continue
                }
            }
            elseif ($hasInclude -and -not (Test-MatchesAnyWildcard -CandidateName $fi.Name -Patterns $IncludePatterns)) {
                continue
            }
            if ($seenPaths.Add($fi.FullName)) {
                $discoveredFiles.Add($fi)
                Write-ConsoleProgress -Stage 'Поиск файлов' -Processed $discoveredFiles.Count -Detail $fi.Name
            }
            continue
        }

        $dirStack = New-Object System.Collections.Generic.Stack[System.IO.DirectoryInfo]
        $rootDir = Get-Item -LiteralPath $fullTarget -Force
        $dirStack.Push($rootDir)

        while ($dirStack.Count -gt 0) {
            $currentDir = $dirStack.Pop()
            Write-ConsoleProgress -Stage 'Поиск файлов' -Processed $discoveredFiles.Count -Detail $currentDir.FullName

            $filesInDir = @()
            try {
                $filesInDir = @($currentDir.GetFiles())
            }
            catch {
                $AccessErrorsRef.Value++
                Write-Log -Level 'WARNING' -Message ('Нет доступа к файлам каталога "{0}": {1}' -f $currentDir.FullName, $_.Exception.Message)
                continue
            }

            foreach ($fileInfo in $filesInDir) {
                if (($fileInfo.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                    $SkippedReparseRef.Value++
                    Write-Log -Level 'DEBUG' -Message ('Пропущена символическая ссылка на файл: "{0}"' -f $fileInfo.FullName)
                    continue
                }

                if ($hasExclude -and (Test-MatchesAnyWildcard -CandidateName $fileInfo.Name -Patterns $ExcludePatterns)) {
                    continue
                }

                $isArc = $SearchArchives -and (Test-IsArchiveFileName -FileName $fileInfo.Name)
                if ($isArc) {
                    if ($hasArchiveSpecificInclude -and -not (Test-MatchesAnyWildcard -CandidateName $fileInfo.Name -Patterns $ArchiveIncludePatterns)) {
                        continue
                    }
                }
                elseif ($hasInclude -and -not (Test-MatchesAnyWildcard -CandidateName $fileInfo.Name -Patterns $IncludePatterns)) {
                    continue
                }

                if ($seenPaths.Add($fileInfo.FullName)) {
                    $discoveredFiles.Add($fileInfo)
                    Write-ConsoleProgress -Stage 'Поиск файлов' -Processed $discoveredFiles.Count -Detail $fileInfo.Name
                }
            }

            if ($Recurse) {
                $subDirs = @()
                try {
                    $subDirs = @($currentDir.GetDirectories())
                }
                catch {
                    $AccessErrorsRef.Value++
                    Write-Log -Level 'WARNING' -Message ('Нет доступа к подкаталогам "{0}": {1}' -f $currentDir.FullName, $_.Exception.Message)
                    continue
                }

                for ($i = $subDirs.Count - 1; $i -ge 0; $i--) {
                    $sub = $subDirs[$i]
                    if (($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
                        $SkippedReparseRef.Value++
                        Write-Log -Level 'DEBUG' -Message ('Пропущена символическая ссылка/junction на папку: "{0}"' -f $sub.FullName)
                        continue
                    }

                    if ($hasExclude -and (Test-MatchesAnyWildcard -CandidateName $sub.Name -Patterns $ExcludePatterns)) {
                        continue
                    }

                    $dirStack.Push($sub)
                }
            }
        }
    }

    return ,$discoveredFiles
}

function Write-SearchReportFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TargetPath,

        [Parameter(Mandatory = $true)]
        [string]$FormatMode,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$Results,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$TextLines
    )

    $outDir = Split-Path -Path $TargetPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir -PathType Container)) {
        $null = New-Item -Path $outDir -ItemType Directory -Force -Confirm:$false
    }

    $utf8Bom = New-Object System.Text.UTF8Encoding($true)

    switch ($FormatMode) {
        'Text' {
            [System.IO.File]::WriteAllLines($TargetPath, $TextLines, $utf8Bom)
        }
        'CSV' {
            $csvRows = New-Object System.Collections.Generic.List[object]
            foreach ($r in $Results) {
                $csvRows.Add([pscustomobject]@{
                    FilePath     = $r.FilePath
                    ArchivePath  = $r.ArchivePath
                    ArchiveEntry = $r.ArchiveEntry
                    LineNumber   = $r.LineNumber
                    Columns      = ($r.Columns -join ', ')
                    MatchCount   = $r.MatchCount
                    Matches      = ($r.Matches -join '; ')
                    LineText     = $r.LineText
                })
            }

            if ($csvRows.Count -eq 0) {
                [System.IO.File]::WriteAllText($TargetPath, '"FilePath","ArchivePath","ArchiveEntry","LineNumber","Columns","MatchCount","Matches","LineText"' + [Environment]::NewLine, $utf8Bom)
            }
            else {
                $csvText = ($csvRows | ConvertTo-Csv -NoTypeInformation) -join [Environment]::NewLine
                [System.IO.File]::WriteAllText($TargetPath, $csvText + [Environment]::NewLine, $utf8Bom)
            }
        }
        'JSON' {
            $jsonArray = @($Results.ToArray())
            $jsonText = if ($jsonArray.Count -eq 0) {
                '[]'
            }
            else {
                ConvertTo-Json -InputObject $jsonArray -Depth 4
            }
            [System.IO.File]::WriteAllText($TargetPath, $jsonText + [Environment]::NewLine, $utf8Bom)
        }
    }
}

# ==============================================================================
# Точка входа
# ==============================================================================

if ($Help.IsPresent) {
    Show-ConsoleHelp
    exit 0
}

Initialize-ConsoleProgress -DisableProgress $NoProgress.IsPresent

$exitCode = 0
$mutex = $null
$hasMutexHandle = $false
$stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

try {
    # 1. Валидация параметров логирования
    $logOptionsExplicitlyUsed = $PSBoundParameters.ContainsKey('LogSplit') -or
                                $PSBoundParameters.ContainsKey('LogMode') -or
                                $PSBoundParameters.ContainsKey('LogRetentionDays')

    $resolvedSplit = Resolve-LogSplitMode -InputMode $LogSplit
    if ($null -eq $resolvedSplit) {
        [Console]::Error.WriteLine(('ОШИБКА: Недопустимое значение параметра -LogSplit: "{0}".' -f $LogSplit))
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -LogSplit: None (один файл, по умолчанию), Day (по дням), Hour (по часам).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -LogPath "C:\Logs\search.log" -LogSplit Day')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $script:ResolvedLogSplit = $resolvedSplit

    $resolvedMode = Resolve-LogWriteMode -InputMode $LogMode
    if ($null -eq $resolvedMode) {
        [Console]::Error.WriteLine(('ОШИБКА: Недопустимое значение параметра -LogMode: "{0}".' -f $LogMode))
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -LogMode: Append (дописывать, по умолчанию) или Overwrite (очистить при старте).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -LogPath "C:\Logs\search.log" -LogMode Overwrite')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $script:ResolvedLogMode = $resolvedMode

    $retentionParsed = ConvertTo-NonNegativeInt -RawValue $LogRetentionDays -DefaultValue 0 -MinValue 0 -MaxValue 36500
    if (-not $retentionParsed.IsValid) {
        [Console]::Error.WriteLine(('ОШИБКА: Недопустимое значение параметра -LogRetentionDays: "{0}".' -f $LogRetentionDays))
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целое неотрицательное число дней (например: 0 — отключено, 7, 14, 30).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -LogPath "C:\Logs\search.log" -LogSplit Day -LogRetentionDays 14')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $script:EffectiveLogRetentionDays = $retentionParsed.Value

    if (-not [string]::IsNullOrWhiteSpace($LogPath)) {
        $script:ResolvedLogPath = [System.IO.Path]::GetFullPath($LogPath)
    }

    Initialize-FileLogging -LogOptionsExplicitlyUsed $logOptionsExplicitlyUsed

    # 2. Валидация обязательных параметров -Path и -Query
    if ($null -eq $Path -or $Path.Count -eq 0 -or (@($Path | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -eq 0)) {
        Write-Log -Level 'ERROR' -Message 'Не указан обязательный параметр -Path (путь к папке для поиска).'
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите путь к существующей папке (или нескольким папкам) через параметр -Path.')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data\Docs" -Query "Андрей"')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 2
        exit $exitCode
    }

    if ([string]::IsNullOrEmpty($Query)) {
        Write-Log -Level 'ERROR' -Message 'Не указан обязательный параметр -Query (искомое текстовое значение).'
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите непустое значение для поиска через параметр -Query.')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data\Docs" -Query "Андрей"')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 2
        exit $exitCode
    }

    # 3. Валидация дополнительных параметров
    if ($WholeWord.IsPresent -and $Regex.IsPresent) {
        Write-Log -Level 'ERROR' -Message 'Параметры -WholeWord и -Regex не могут использоваться одновременно.'
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Для поиска целого слова по обычному тексту уберите -Regex. Для регулярного выражения используйте границы слов \b внутри -Query и уберите -WholeWord.')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -WholeWord')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }

    $resolvedEncoding = Resolve-EncodingMode -InputEncoding $Encoding
    if ($null -eq $resolvedEncoding) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -Encoding: "{0}".' -f $Encoding)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -Encoding: Auto (по умолчанию), UTF8, Windows1251 (1251), OEM866 (866), Unicode (UTF16), BigEndianUnicode (UTF16BE), ASCII.')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -Encoding Windows1251')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }

    $resolvedOutputFormat = Resolve-OutputFormatMode -InputFormat $OutputFormat
    if ($null -eq $resolvedOutputFormat) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -OutputFormat: "{0}".' -f $OutputFormat)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Допустимые значения -OutputFormat: Text (по умолчанию), CSV, JSON.')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -OutputPath "C:\Reports\res.csv" -OutputFormat CSV')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }

    $maxSizeParsed = ConvertTo-NonNegativeInt -RawValue $MaxFileSizeMB -DefaultValue 100 -MinValue 0 -MaxValue 102400
    if (-not $maxSizeParsed.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -MaxFileSizeMB: "{0}".' -f $MaxFileSizeMB)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целое число от 0 до 102400 МБ (0 — без ограничения, по умолчанию 100).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -MaxFileSizeMB 50')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $effectiveMaxFileSizeBytes = [int64]$maxSizeParsed.Value * 1024L * 1024L

    $maxArchiveDepthParsed = ConvertTo-NonNegativeInt -RawValue $MaxArchiveDepth -DefaultValue 3 -MinValue 1 -MaxValue 10
    if (-not $maxArchiveDepthParsed.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -MaxArchiveDepth: "{0}".' -f $MaxArchiveDepth)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целую глубину вложенности архивов от 1 до 10 (по умолчанию 3).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Backups" -Query "Андрей" -MaxArchiveDepth 2')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $effectiveMaxArchiveDepth = $maxArchiveDepthParsed.Value

    $maxArchiveExtractParsed = ConvertTo-NonNegativeInt -RawValue $MaxArchiveExtractMB -DefaultValue 512 -MinValue 0 -MaxValue 102400
    if (-not $maxArchiveExtractParsed.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -MaxArchiveExtractMB: "{0}".' -f $MaxArchiveExtractMB)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целое число от 0 до 102400 МБ (0 — без лимита, по умолчанию 512).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Backups" -Query "Андрей" -MaxArchiveExtractMB 1024')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $effectiveMaxArchiveExtractBytes = [int64]$maxArchiveExtractParsed.Value * 1024L * 1024L

    $contextParsed = ConvertTo-NonNegativeInt -RawValue $ContextLines -DefaultValue 0 -MinValue 0 -MaxValue 20
    if (-not $contextParsed.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -ContextLines: "{0}".' -f $ContextLines)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целое число строк контекста от 0 до 20 (по умолчанию 0).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -ContextLines 2')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $effectiveContextLines = $contextParsed.Value

    $maxMatchesParsed = ConvertTo-NonNegativeInt -RawValue $MaxMatches -DefaultValue 0 -MinValue 0 -MaxValue 10000000
    if (-not $maxMatchesParsed.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -MaxMatches: "{0}".' -f $MaxMatches)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целое неотрицательное число (0 — без ограничения).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -MaxMatches 100')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $effectiveMaxMatches = $maxMatchesParsed.Value

    $maxPreviewParsed = ConvertTo-NonNegativeInt -RawValue $MaxLinePreview -DefaultValue 300 -MinValue 0 -MaxValue 100000
    if (-not $maxPreviewParsed.IsValid) {
        Write-Log -Level 'ERROR' -Message ('Недопустимое значение параметра -MaxLinePreview: "{0}".' -f $MaxLinePreview)
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите целое неотрицательное число символов (0 — выводить строку целиком, по умолчанию 300).')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей" -MaxLinePreview 200')
        [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
        $exitCode = 6
        exit $exitCode
    }
    $effectiveMaxPreview = $maxPreviewParsed.Value

    # Проверка 7z.exe (если поиск в архивах активен)
    $searchArchivesEnabled = -not $SkipArchives.IsPresent
    $resolvedSevenZipExe = $null
    if ($searchArchivesEnabled) {
        $resolvedSevenZipExe = Resolve-SevenZipExecutable -ExplicitPath $SevenZipPath
        if (-not [string]::IsNullOrWhiteSpace($SevenZipPath) -and [string]::IsNullOrWhiteSpace($resolvedSevenZipExe)) {
            Write-Log -Level 'ERROR' -Message ('Указанный в -SevenZipPath исполняемый файл 7z.exe не найден: "{0}".' -f $SevenZipPath)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Проверьте путь к 7z.exe (обычно "C:\Program Files\7-Zip\7z.exe") или уберите -SevenZipPath для автопоиска.')
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Backups" -Query "Андрей" -SevenZipPath "C:\Program Files\7-Zip\7z.exe"')
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
            $exitCode = 3
            exit $exitCode
        }
    }

    # 4. Проверка существования указанных путей
    $resolvedTargets = New-Object System.Collections.Generic.List[string]
    foreach ($rawP in $Path) {
        if ([string]::IsNullOrWhiteSpace($rawP)) {
            continue
        }
        $cleanP = $rawP.Trim()
        if (-not (Test-Path -LiteralPath $cleanP)) {
            Write-Log -Level 'ERROR' -Message ('Указанный путь не найден: "{0}".' -f $cleanP)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Проверьте правильность пути и права доступа к каталогу/файлу. При наличии пробелов заключайте путь в кавычки.')
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "C:\Data\My Folder" -Query "Андрей"')
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
            $exitCode = 2
            exit $exitCode
        }
        $resolvedTargets.Add([System.IO.Path]::GetFullPath($cleanP))
    }

    # 5. Компиляция поискового шаблона (подстрока / целое слово / Regex)
    $compiledRegex = $null
    $stringComparison = if ($CaseSensitive.IsPresent) {
        [System.StringComparison]::Ordinal
    }
    else {
        [System.StringComparison]::OrdinalIgnoreCase
    }

    $regexOptions = [System.Text.RegularExpressions.RegexOptions]::Compiled
    if (-not $CaseSensitive.IsPresent) {
        $regexOptions = $regexOptions -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    }

    if ($Regex.IsPresent) {
        try {
            $compiledRegex = New-Object System.Text.RegularExpressions.Regex($Query, $regexOptions, [System.TimeSpan]::FromSeconds(5))
        }
        catch {
            Write-Log -Level 'ERROR' -Message ('Некорректное регулярное выражение в параметре -Query ("{0}"): {1}' -f $Query, $_.Exception.Message)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Исправьте синтаксис регулярного выражения или уберите ключ -Regex для обычного поиска подстроки.')
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Пример обычного поиска: .\Search-TextInFiles.ps1 -Path "C:\Data" -Query "Андрей"')
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Подробная справка: .\Search-TextInFiles.ps1 -Help')
            $exitCode = 6
            exit $exitCode
        }
    }
    elseif ($WholeWord.IsPresent) {
        $wordPattern = '(?<![\p{{L}}\p{{N}}_]){0}(?![\p{{L}}\p{{N}}_])' -f [regex]::Escape($Query)
        $compiledRegex = New-Object System.Text.RegularExpressions.Regex($wordPattern, $regexOptions, [System.TimeSpan]::FromSeconds(5))
    }

    # 6. Проверка файла отчёта -OutputPath и защита от параллельной записи (Mutex)
    $resolvedOutputPath = $null
    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $resolvedOutputPath = [System.IO.Path]::GetFullPath($OutputPath)

        if (Test-Path -LiteralPath $resolvedOutputPath -PathType Container) {
            Write-Log -Level 'ERROR' -Message ('Параметр -OutputPath указывает на существующий каталог, а требуется путь к файлу: "{0}".' -f $resolvedOutputPath)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Укажите полный путь с именем файла отчёта, например: -OutputPath "C:\Reports\search_result.txt".')
            $exitCode = 6
            exit $exitCode
        }

        if ((Test-Path -LiteralPath $resolvedOutputPath -PathType Leaf) -and -not $Force.IsPresent) {
            Write-Log -Level 'ERROR' -Message ('Файл отчёта "{0}" уже существует. Для перезаписи укажите ключ -Force.' -f $resolvedOutputPath)
            [Console]::Error.WriteLine('[ПОДСКАЗКА] Добавьте ключ -Force для перезаписи существующего файла или укажите другое имя в -OutputPath.')
            [Console]::Error.WriteLine((' [ПОДСКАЗКА] Пример: .\Search-TextInFiles.ps1 -Path "{0}" -Query "{1}" -OutputPath "{2}" -Force' -f $resolvedTargets[0], $Query, $resolvedOutputPath))
            $exitCode = 4
            exit $exitCode
        }

        if (-not $WhatIfPreference) {
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try {
                $hashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($resolvedOutputPath.ToLowerInvariant()))
                $hashHex = ([System.BitConverter]::ToString($hashBytes)).Replace('-', '').Substring(0, 16)
            }
            finally {
                $sha.Dispose()
            }

            $mutexName = 'Local\ShellKit_SearchTextInFiles_{0}' -f $hashHex
            $mutex = New-Object System.Threading.Mutex($false, $mutexName)
            try {
                $hasMutexHandle = $mutex.WaitOne(0, $false)
            }
            catch [System.Threading.AbandonedMutexException] {
                $hasMutexHandle = $true
            }

            if (-not $hasMutexHandle) {
                Write-Log -Level 'ERROR' -Message ('Другой экземпляр скрипта уже записывает отчёт в "{0}". Параллельный запуск заблокирован.' -f $resolvedOutputPath)
                $exitCode = 5
                exit $exitCode
            }
        }
    }

    # 7. Нормализация масок -Include и -Exclude (разделяем архивные и обычные маски для умной фильтрации внутри архивов)
    $includeList = ConvertTo-NormalizedPatterns -RawPatterns $Include -NormalizeBareExtensions
    $excludeList = ConvertTo-NormalizedPatterns -RawPatterns $Exclude

    $archiveIncludeList = New-Object System.Collections.Generic.List[string]
    $innerIncludeList = New-Object System.Collections.Generic.List[string]
    foreach ($incPat in $includeList) {
        if (Test-PatternTargetsArchive -Pattern $incPat) {
            $archiveIncludeList.Add($incPat)
        }
        else {
            $innerIncludeList.Add($incPat)
        }
    }

    $searchModeDesc = if ($Regex.IsPresent) {
        'регулярное выражение'
    }
    elseif ($WholeWord.IsPresent) {
        'целое слово'
    }
    else {
        'подстрока (включая слитный текст)'
    }
    $caseDesc = if ($CaseSensitive.IsPresent) { 'с учётом регистра' } else { 'без учёта регистра' }
    $archiveModeDesc = if ($searchArchivesEnabled) { 'вкл.' } else { 'выкл.' }
    $recurseEnabled = -not $NoRecurse.IsPresent

    Write-Log -Level 'INFO' -Message ('Запуск поиска: значение="{0}" ({1}, {2}), каталоги="{3}", рекурсия={4}, архивы={5}, кодировка={6}.' -f $Query, $searchModeDesc, $caseDesc, ($resolvedTargets -join '; '), $recurseEnabled, $archiveModeDesc, $resolvedEncoding)

    # 8. Сбор списка файлов и архивов для сканирования
    $skippedReparse = 0
    $accessErrors = 0
    $candidateFiles = Get-FilesToSearch `
        -TargetPaths $resolvedTargets.ToArray() `
        -Recurse $recurseEnabled `
        -SearchArchives $searchArchivesEnabled `
        -IncludePatterns $includeList.ToArray() `
        -ArchiveIncludePatterns $archiveIncludeList.ToArray() `
        -ExcludePatterns $excludeList.ToArray() `
        -SkippedReparseRef ([ref]$skippedReparse) `
        -AccessErrorsRef ([ref]$accessErrors)

    # Исключаем собственный файл отчёта и активный лог-файл
    $selfExcludedPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if (-not [string]::IsNullOrWhiteSpace($resolvedOutputPath)) {
        $null = $selfExcludedPaths.Add($resolvedOutputPath)
    }
    if (-not [string]::IsNullOrWhiteSpace($script:ResolvedLogPath)) {
        $null = $selfExcludedPaths.Add($script:ResolvedLogPath)
        $activeLogNow = Get-ActiveLogFilePath -BaseLogPath $script:ResolvedLogPath -SplitMode $script:ResolvedLogSplit -Timestamp (Get-Date)
        $null = $selfExcludedPaths.Add([System.IO.Path]::GetFullPath($activeLogNow))
    }

    $filesToScan = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    foreach ($cf in $candidateFiles) {
        if (-not $selfExcludedPaths.Contains($cf.FullName)) {
            $filesToScan.Add($cf)
        }
    }
    Complete-ConsoleProgress -Stage 'Поиск файлов' -Processed $filesToScan.Count -Total $filesToScan.Count -Detail ('объектов к проверке: {0}' -f $filesToScan.Count)

    # Режим предварительного просмотра (-WhatIf / Dry Run)
    if ($WhatIfPreference) {
        $arcPreviewCount = 0
        foreach ($f in $filesToScan) {
            if ($searchArchivesEnabled -and (Test-IsArchiveFileName -FileName $f.Name)) {
                $arcPreviewCount++
            }
        }
        Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): найдено объектов для проверки — {0} (из них архивов: {1}; пропущено ссылок: {2}, ошибок доступа: {3}).' -f $filesToScan.Count, $arcPreviewCount, $skippedReparse, $accessErrors)
        if (-not [string]::IsNullOrWhiteSpace($resolvedOutputPath)) {
            Write-Log -Level 'INFO' -Message ('Режим предварительного просмотра (-WhatIf): файл отчёта "{0}" (формат: {1}) НЕ создавался.' -f $resolvedOutputPath, $resolvedOutputFormat)
        }
        $previewCap = [Math]::Min($filesToScan.Count, 20)
        for ($idx = 0; $idx -lt $previewCap; $idx++) {
            $itemObj = $filesToScan[$idx]
            if ($searchArchivesEnabled -and (Test-IsArchiveFileName -FileName $itemObj.Name)) {
                [Console]::Out.WriteLine(('  [WHATIF] Будет проверен архив: {0}' -f $itemObj.FullName))
            }
            else {
                [Console]::Out.WriteLine(('  [WHATIF] Будет проверен файл:  {0}' -f $itemObj.FullName))
            }
        }
        if ($filesToScan.Count -gt $previewCap) {
            [Console]::Out.WriteLine(('  [WHATIF] ... и ещё {0} объект(ов).' -f ($filesToScan.Count - $previewCap)))
        }
        $exitCode = 0
        exit $exitCode
    }

    # 9. Потоковое сканирование файлов и архивов
    $searchConfig = @{
        Query                  = $Query
        CompiledRegex          = $compiledRegex
        StringComparison       = $stringComparison
        Encoding               = $resolvedEncoding
        IncludeBinary          = $IncludeBinary.IsPresent
        MaxFileSizeBytes       = $effectiveMaxFileSizeBytes
        MaxArchiveDepth        = $effectiveMaxArchiveDepth
        MaxArchiveExtractMB    = $maxArchiveExtractParsed.Value
        MaxArchiveExtractBytes = $effectiveMaxArchiveExtractBytes
        SevenZipExe            = $resolvedSevenZipExe
        ContextLines           = $effectiveContextLines
        MaxMatches             = $effectiveMaxMatches
        MaxPreview             = $effectiveMaxPreview
        FilesOnly              = $FilesOnly.IsPresent
        InnerIncludePatterns   = $innerIncludeList.ToArray()
        ExcludePatterns        = $excludeList.ToArray()
    }

    $searchState = @{
        AllResults            = (New-Object System.Collections.Generic.List[object])
        ReportLines           = (New-Object System.Collections.Generic.List[string])
        TotalTopObjects       = $filesToScan.Count
        ProcessedTopObjects   = 0
        ScannedFiles          = 0
        ScannedArchiveFiles   = 0
        ArchivesInspected     = 0
        SkippedArchives       = 0
        MatchedFiles          = 0
        TotalMatches          = 0
        SkippedBinary         = 0
        SkippedTooLarge       = 0
        SkippedReparse        = $skippedReparse
        ReadErrors            = 0
        LimitReached          = $false
        WarnedMissingSevenZip = $false
    }

    $headerLines = @(
        '================================================================================',
        ' РЕЗУЛЬТАТЫ ПОИСКА В ФАЙЛАХ',
        '================================================================================',
        (' Искомое значение: "{0}" ({1}, {2})' -f $Query, $searchModeDesc, $caseDesc),
        (' Путь поиска:      {0} (поиск в архивах: {1})' -f ($resolvedTargets -join '; '), $archiveModeDesc),
        '--------------------------------------------------------------------------------'
    )
    Clear-ConsoleProgress
    foreach ($hl in $headerLines) {
        $searchState.ReportLines.Add($hl)
        [Console]::Out.WriteLine($hl)
    }

    if ($filesToScan.Count -gt 0) {
        Write-ConsoleProgress -Stage 'Поиск' -Processed 0 -Total $filesToScan.Count -Detail $filesToScan[0].Name -ExtraCounter (Format-SearchProgressExtra -State $searchState) -ForceRender
    }

    foreach ($fileInfo in $filesToScan) {
        if ($searchState.LimitReached) {
            break
        }

        if ($searchArchivesEnabled -and (Test-IsArchiveFileName -FileName $fileInfo.Name)) {
            Write-ConsoleProgress -Stage 'Поиск в архиве' -Processed $searchState.ProcessedTopObjects -Total $searchState.TotalTopObjects -Detail $fileInfo.Name -ExtraCounter (Format-SearchProgressExtra -State $searchState)
            Search-ArchiveFile `
                -ArchiveFilePath $fileInfo.FullName `
                -RootArchivePath $fileInfo.FullName `
                -DisplayPrefix $fileInfo.FullName `
                -EntryPrefix '' `
                -CurrentDepth 1 `
                -Config $searchConfig `
                -State $searchState
            $searchState.ProcessedTopObjects++
            Write-ConsoleProgress -Stage 'Поиск' -Processed $searchState.ProcessedTopObjects -Total $searchState.TotalTopObjects -Detail $fileInfo.Name -ExtraCounter (Format-SearchProgressExtra -State $searchState)
            continue
        }

        if ($effectiveMaxFileSizeBytes -gt 0 -and $fileInfo.Length -gt $effectiveMaxFileSizeBytes) {
            $searchState.SkippedTooLarge++
            Write-Log -Level 'DEBUG' -Message ('Пропущен слишком большой файл ({0} байт > лимит {1} МБ): "{2}"' -f $fileInfo.Length, $maxSizeParsed.Value, $fileInfo.FullName)
            $searchState.ProcessedTopObjects++
            Write-ConsoleProgress -Stage 'Поиск' -Processed $searchState.ProcessedTopObjects -Total $searchState.TotalTopObjects -Detail $fileInfo.Name -ExtraCounter (Format-SearchProgressExtra -State $searchState)
            continue
        }

        $fileStream = $null
        try {
            $fileStream = New-Object System.IO.FileStream(
                $fileInfo.FullName,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::Read,
                ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
            )
            Search-ReadableStream `
                -Stream $fileStream `
                -DisplayPath $fileInfo.FullName `
                -ArchivePath '' `
                -ArchiveEntry '' `
                -Config $searchConfig `
                -State $searchState
        }
        catch {
            $searchState.ReadErrors++
            Write-Log -Level 'WARNING' -Message ('Не удалось прочитать файл "{0}": {1}' -f $fileInfo.FullName, $_.Exception.Message)
        }
        finally {
            if ($null -ne $fileStream) {
                $fileStream.Dispose()
            }
        }

        $searchState.ProcessedTopObjects++
        Write-ConsoleProgress -Stage 'Поиск' -Processed $searchState.ProcessedTopObjects -Total $searchState.TotalTopObjects -Detail $fileInfo.Name -ExtraCounter (Format-SearchProgressExtra -State $searchState)
    }

    Complete-ConsoleProgress -Stage 'Поиск' -Processed $searchState.ProcessedTopObjects -Total $searchState.TotalTopObjects -Detail 'завершено' -ExtraCounter (Format-SearchProgressExtra -State $searchState)

    $stopwatch.Stop()
    $elapsedSec = [Math]::Round($stopwatch.Elapsed.TotalSeconds, 2)

    if ($searchState.TotalMatches -eq 0) {
        $noMatchLine = ' Совпадений не найдено.'
        $searchState.ReportLines.Add('')
        $searchState.ReportLines.Add($noMatchLine)
        [Console]::Out.WriteLine('')
        [Console]::Out.WriteLine($noMatchLine)
    }

    $footerLines = New-Object System.Collections.Generic.List[string]
    $footerLines.Add('')
    $footerLines.Add('--------------------------------------------------------------------------------')
    $footerLines.Add((' ИТОГО: найдено совпадений — {0} (в файлах: {1}); просканировано файлов — {2} (внутри архивов: {3}; проверено архивов: {4}).' -f $searchState.TotalMatches, $searchState.MatchedFiles, $searchState.ScannedFiles, $searchState.ScannedArchiveFiles, $searchState.ArchivesInspected))
    $footerLines.Add((' Пропущено: бинарных — {0}, крупных — {1}, архивов — {2}, ссылок — {3}; ошибок чтения/доступа — {4}.' -f $searchState.SkippedBinary, $searchState.SkippedTooLarge, $searchState.SkippedArchives, $searchState.SkippedReparse, ($searchState.ReadErrors + $accessErrors)))
    if ($searchState.LimitReached) {
        $footerLines.Add((' ВНИМАНИЕ: достигнут лимит -MaxMatches ({0}), сканирование остановлено досрочно.' -f $effectiveMaxMatches))
    }
    $footerLines.Add((' Время выполнения: {0} сек.' -f $elapsedSec.ToString('0.00', $script:InvariantCulture)))
    $footerLines.Add('================================================================================')

    foreach ($fl in $footerLines) {
        $searchState.ReportLines.Add($fl)
        [Console]::Out.WriteLine($fl)
    }

    Write-Log -Level 'INFO' -Message ('Поиск завершён: совпадений={0}, файлов с совпадениями={1}, просканировано={2} (в архивах={3}, архивов={4}), пропущено(бин/крупн/арх)={5}/{6}/{7}, ошибок={8}, время={9} сек.' -f $searchState.TotalMatches, $searchState.MatchedFiles, $searchState.ScannedFiles, $searchState.ScannedArchiveFiles, $searchState.ArchivesInspected, $searchState.SkippedBinary, $searchState.SkippedTooLarge, $searchState.SkippedArchives, ($searchState.ReadErrors + $accessErrors), $elapsedSec.ToString('0.00', $script:InvariantCulture))

    # 10. Сохранение отчёта в файл (если задан -OutputPath)
    if (-not [string]::IsNullOrWhiteSpace($resolvedOutputPath)) {
        if ($PSCmdlet.ShouldProcess($resolvedOutputPath, ('Сохранение результатов поиска в формате {0}' -f $resolvedOutputFormat))) {
            Write-SearchReportFile -TargetPath $resolvedOutputPath -FormatMode $resolvedOutputFormat -Results $searchState.AllResults -TextLines $searchState.ReportLines.ToArray()
            Write-Log -Level 'INFO' -Message ('Отчёт успешно сохранён: "{0}" (формат: {1}).' -f $resolvedOutputPath, $resolvedOutputFormat)
        }
    }

    # 11. Передача объектов в конвейер (если указан -PassThru)
    if ($PassThru.IsPresent) {
        foreach ($resItem in $searchState.AllResults) {
            Write-Output $resItem
        }
    }

    if ($FailOnNoMatch.IsPresent -and $searchState.TotalMatches -eq 0) {
        Write-Log -Level 'WARNING' -Message 'Ключ -FailOnNoMatch активен и совпадений не найдено: завершение с кодом 1.'
        $exitCode = 1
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

    if (-not [string]::IsNullOrWhiteSpace($script:ArchiveTempRoot) -and (Test-Path -LiteralPath $script:ArchiveTempRoot -PathType Container)) {
        Remove-Item -LiteralPath $script:ArchiveTempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }

    if ($null -ne $mutex) {
        if ($hasMutexHandle) {
            try {
                $mutex.ReleaseMutex()
            }
            catch {
                Write-Verbose -Message ('Игнорирование ошибки освобождения мьютекса: {0}' -f $_.Exception.Message)
            }
        }
        $mutex.Dispose()
    }
}

exit $exitCode
