# Документация скрипта `Archive-FilesTo7z.ps1`

## 1. Назначение и возможности

Скрипт [Archive-FilesTo7z.ps1](file:///c:/dev/ShellKit/windows/powershell/Archive-FilesTo7z.ps1) предназначен для автоматической и ручной архивации файлов любого типа в архив выбранного формата (`7z`, `zip`, `gzip`, `bzip2`, `xz`, `tar`, `wim`). По умолчанию все найденные файлы архивируются «как есть» в один архив с именем текущей даты `dd-MM-yyyy.<ext>` (например, `26-11-2026.7z`).

### Ключевые особенности
- **Встроенная консольная справка (`-Help` / `--help` / `-h` / `/?`):** позволяет прямо из консоли PowerShell или `cmd.exe` прочитать руководство по параметрам, режимам сортировки, форматам архивов, допустимым степеням сжатия и примерам запуска.
- **Сортировка по отдельным архивам по дате изменения файла (`-SortBy`):** по умолчанию (`None`) архивирует как есть в один архив за сегодня. При указании `Day`, `Month` или `Year` группирует файлы по их `LastWriteTime` и создаёт отдельные архивы, имя которых совпадает с датой изменения файлов этой группы.
- **Сортировка по подпапкам внутри архива (`-FolderSortBy`):** раскладывает файлы внутри архива по каталогам на основе `LastWriteTime` (`Day`, `Month`, `Year`, `MonthDay`, `YearMonth`, `YearMonthDay`). Отлично комбинируется с `-SortBy` (например, архивы по месяцам с папками по дням внутри, или архивы по годам с папками `MM\dd` внутри).
- **Дополнительное имя архива (`-ArchiveName`):** добавляет пользовательский префикс в имя архива (например, `exports_2026-11.7z`).
- **Настройка формата даты (`-DateFormat`):** позволяет задать свой .NET-формат даты (например, `yyyy-MM-dd`, `yyyyMMdd`, `dd.MM.yyyy`, `yyyy-MM`) с проверкой на запрещённые символы, опечатки регистра (`DD-MM-YYYY`) и коллизии имён при `-SortBy`.
- **Выбор формата архива (`-ArchiveType`):** поддерживает `7z` (по умолчанию), `zip`, `gzip` (`gz`), `bzip2` (`bz2`), `xz`, `tar`, `wim`.
- **Умный контроль степени сжатия (`-CompressionLevel`):** по умолчанию использует **самое сильное сжатие (`9` — Ultra)** для всех сжимаемых форматов и **`0` (без сжатия)** для контейнеров `tar` и `wim`. При неверном уровне выводит `[ПОДСКАЗКА]` с ближайшим допустимым значением и готовой командой.
- **Универсальная фильтрация входных файлов (`-FileFilter`):** архивирует отдельный файл или все файлы выбранного типа из каталога (`xml`, `.log`, `*.json`, `report_*.csv`, `*`).
- **Работа с заблокированными файлами:** снимает копию файлов во временный staging-каталог через разделяемый поток (`FileShare.ReadWrite | FileShare.Delete`) с повторными попытками чтения и ключом 7-Zip `-ssw`.
- **Атомарность и проверка целостности:** каждый архив создаётся во временный файл, проверяется командой `7z.exe t` и только после успешного теста переименовывается в целевое имя.
- **Управление удалением исходных файлов (`-RemoveSource`):** по умолчанию исходные файлы **сохраняются**. При `-RemoveSource` (или `--delete` в BAT) файлы удаляются **строго погруппно** и только после успешного создания, проверки целостности `7z t` и перемещения архива этой группы.
- **Индикация прогресса и анимация в консоли:** при работе отображается универсальный ASCII-индикатор (спиннер `| / - \`, шкала `[############--------]`, процент `0%..100%`, счётчик файлов `Файлов: X/N` и реальный прогресс `7z.exe` через `-bsp1`). Анимация не попадает в лог-файлы и при необходимости отключается флагом `-NoProgress` (`--no-progress` в BAT).

---

## 2. Режимы сортировки, доп. имя и формат даты

### 2.1. Сортировка по отдельным архивам (`-SortBy`)

| Значение `-SortBy` | Алиасы | Поведение | Формат даты по умолчанию | Пример имён архивов |
|---|---|---|---|---|
| `None` *(по умолчанию)* | `none`, `off`, `flat` | Как есть: один архив с текущей датой запуска | `dd-MM-yyyy` | `26-11-2026.7z` |
| `Day` | `day`, `days`, `d` | Отдельный архив на каждый день по `LastWriteTime` | `dd-MM-yyyy` | `24-11-2026.7z`, `25-11-2026.7z` |
| `Month` | `month`, `months`, `m` | Отдельный архив на каждый месяц по `LastWriteTime` | `MM-yyyy` | `10-2026.7z`, `11-2026.7z` |
| `Year` | `year`, `years`, `y` | Отдельный архив на каждый год по `LastWriteTime` | `yyyy` | `2025.7z`, `2026.7z` |

### 2.2. Сортировка по подпапкам внутри архива (`-FolderSortBy`)

| Значение `-FolderSortBy` | Алиасы | Структура внутри архива | Рекомендуемый сценарий |
|---|---|---|---|
| `None` *(по умолчанию)* | `none`, `off`, `flat` | Корень архива (`file.xml`) | Обычная плоская упаковка |
| `Day` | `day`, `days`, `d` | `yyyy-MM-dd\file.xml` | `-SortBy Month -FolderSortBy Day` |
| `Month` | `month`, `months`, `m` | `yyyy-MM\file.xml` | `-SortBy Year -FolderSortBy Month` |
| `Year` | `year`, `years`, `y` | `yyyy\file.xml` | `-SortBy None -FolderSortBy Year` |
| `MonthDay` | `month-day`, `md` | `MM\dd\file.xml` | `-SortBy Year -FolderSortBy MonthDay` |
| `YearMonth` | `year-month`, `ym` | `yyyy\MM\file.xml` | Один архив с разбивкой `год\месяц` |
| `YearMonthDay` | `year-month-day`, `ymd`, `full` | `yyyy\MM\dd\file.xml` | Полная иерархия `год\месяц\день` |

> Для однопоточных форматов (`gzip`, `bzip2`, `xz`) при включённом `-FolderSortBy` (даже для одного файла) скрипт автоматически упаковывает данные через промежуточный TAR-контейнер, чтобы сохранить иерархию папок.

### 2.3. Дополнительное имя (`-ArchiveName`) и формат даты (`-DateFormat`)

- **`-ArchiveName`:** добавляется перед датой через `_` (если имя уже оканчивается на `_`, `-` или `.`, лишний `_` не добавляется). Например: `-ArchiveName "exports"` + `26-11-2026` -> `exports_26-11-2026.7z`. Запрещены символы `\ / : * ? " < > |`, `..`, ведущие/конечные точки и пробелы, зарезервированные имена Windows (`CON`, `NUL` и др.).
- **`-DateFormat`:** любой валидный .NET-формат даты (`InvariantCulture`), безопасный для файловой системы Windows (`dd-MM-yyyy`, `yyyy-MM-dd`, `yyyyMMdd`, `dd.MM.yyyy`, `yyyy-MM`, `yyyy`). При опечатке регистра (`DD-MM-YYYY`), запрещённых символах (`/`, `:`) или коллизии имён разных групп (например, `-SortBy Day -DateFormat "yyyy"`) скрипт остановится до создания архивов с кодом `6` и подсказкой `[ПОДСКАЗКА]`.

---

## 3. Поддерживаемые форматы архивов и степени сжатия

| Тип архива (`-ArchiveType`) | Расширение | Допустимые степени сжатия (`-CompressionLevel`) | По умолчанию | Описание и особенности |
|---|---|---|---|---|
| `7z` *(по умолчанию)* | `.7z` | `0, 1, 3, 5, 7, 9` | `9` (Ultra) | Архив 7-Zip (LZMA2), максимальная степень сжатия |
| `zip` | `.zip` | `0, 1, 3, 5, 7, 9` | `9` (Ultra) | Архив ZIP (Deflate), открывается стандартным Проводником Windows |
| `gzip` (или `gz`) | `.gz` | `1, 5, 7, 9` *(нет `0` и `3`)* | `9` (Ultra) | Сжатие GZip (Deflate). При >1 файла или `-FolderSortBy` собирает промежуточный TAR |
| `bzip2` (или `bz2`) | `.bz2` | `1, 3, 5, 7, 9` *(нет `0`)* | `9` (Ultra) | Сжатие BZip2. При >1 файла или `-FolderSortBy` собирает промежуточный TAR |
| `xz` | `.xz` | `0, 1, 3, 5, 7, 9` | `9` (Ultra) | Сжатие XZ (LZMA2). При >1 файла или `-FolderSortBy` собирает промежуточный TAR |
| `tar` | `.tar` | Только `0` | `0` (Copy) | Архивный контейнер TAR без сжатия |
| `wim` | `.wim` | Только `0` | `0` (Copy) | Образ Windows Imaging (WIM) без сжатия |

### Расшифровка уровней сжатия
- `0` — Без сжатия (Copy / только упаковка в контейнер)
- `1` — Скоростное сжатие (Fastest)
- `3` — Быстрое сжатие (Fast)
- `5` — Нормальное сжатие (Normal)
- `7` — Максимальное сжатие (Maximum)
- `9` — **Ультра (Ultra — самое сильное сжатие, по умолчанию для сжимаемых форматов)**

---

## 4. Параметры скрипта

| Параметр | Алиасы | Тип | Обязательный | По умолчанию | Описание |
|---|---|---|---|---|---|
| `-Help` | `-h`, `-?`, `-Usage` | `switch` | Нет | `False` | Вывести подробную консольную справку и завершиться с кодом `0`. |
| `-SourcePath` | — | `string` | **Да** (кроме `-Help`) | — | Путь к исходному файлу или каталогу с файлами. |
| `-FileFilter` | `-FileType`, `-Extension`, `-Filter` | `string` | Нет | `*` | Тип (расширение) или маска файлов (`xml`, `.xml`, `*.log`, `data_*.csv`, `*`). |
| `-ArchiveType` | `-ArchiveFormat`, `-Format`, `-Type` | `string` | Нет | `7z` | Формат создаваемого архива: `7z`, `zip`, `gzip` (`gz`), `bzip2` (`bz2`), `xz`, `tar`, `wim`. |
| `-CompressionLevel` | `-Mx`, `-Level` | `int` | Нет | `9` (или `0` для `tar`/`wim`) | Степень сжатия с проверкой допустимости для выбранного `-ArchiveType`. |
| `-DestinationDir` | — | `string` | Нет | Каталог источника | Каталог, в котором будут созданы архивы. |
| `-SortBy` | `-GroupBy`, `-SplitBy` | `string` | Нет | `None` | Разделение файлов на отдельные архивы по `LastWriteTime`: `None`, `Day`, `Month`, `Year`. |
| `-FolderSortBy` | `-SortInsideBy`, `-ArchiveFolders`, `-SubfolderBy` | `string` | Нет | `None` | Раскладка файлов по подпапкам внутри архива по `LastWriteTime`: `None`, `Day`, `Month`, `Year`, `MonthDay`, `YearMonth`, `YearMonthDay`. |
| `-ArchiveName` | `-NamePrefix`, `-Prefix`, `-CustomName` | `string` | Нет | — | Дополнительное имя (префикс), добавляемое в название архива. |
| `-DateFormat` | `-DatePattern` | `string` | Нет | Зависит от `-SortBy` | Пользовательский .NET-формат даты в имени архива (`yyyy-MM-dd`, `yyyyMMdd`, `yyyy-MM` и др.). |
| `-RemoveSource` | `-DeleteSource`, `-DeleteAfterArchive`, `-Move` | `switch` | Нет | `False` *(не удалять)* | Удалить исходные файлы после успешного создания и проверки целостности архива. |
| `-Force` | — | `switch` | Нет | `False` | Перезаписать существующий архив (с сохранением копии `_prev_`). |
| `-Update` | — | `switch` | Нет | `False` | Дополнить/обновить уже существующий архив новыми файлами. |
| `-LogPath` | — | `string` | Нет | — | Путь к лог-файлу (UTF-8, авторотация по размеру при 5 МБ). |
| `-LogSplit` | `-LogPeriod`, `-LogInterval`, `-LogRotation` | `string` | Нет | `None` | Деление лог-файлов по времени: `None` (один файл), `Day` (`name_yyyy-MM-dd.log`), `Hour` (`name_yyyy-MM-dd_HH.log`). |
| `-LogMode` | `-LogWriteMode` | `string` | Нет | `Append` | Режим записи при запуске: `Append` (дописывать) или `Overwrite` (очистить файл и записать заново). |
| `-LogRetentionDays` | `-LogMaxAgeDays`, `-LogKeepDays`, `-KeepLogDays` | `int` (`>= 0`) | Нет | `0` *(выкл.)* | Удалять старые лог-файлы этой задачи (дневные, часовые и `.old`) старше `N` дней. Чужие файлы в папке не затрагиваются. |
| `-SevenZipPath` | — | `string` | Нет | Автопоиск | Явный путь к исполняемому файлу `7z.exe`. |
| `-RetryCount` | — | `int` (`1..20`) | Нет | `3` | Число попыток чтения файла, если он занят другим процессом. |
| `-RetryDelayMs` | — | `int` (`100..10000`) | Нет | `500` | Пауза между попытками чтения занятого файла (в мс). |
| `-NoProgress` | — | `switch` | Нет | `False` | Отключить консольную анимацию, счётчик файлов и шкалу прогресса в процентах. |
| `-WhatIf` | — | `switch` | Нет | `False` | Режим предварительного просмотра (Dry Run) без записи на диск. |

---

## 5. Запуск напрямую через PowerShell

### 5.1. Вызов справки из консоли (`-Help`)
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" -Help
```

### 5.2. Обычная архивация «как есть» (по умолчанию `-SortBy None`)
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" `
    -SourcePath "C:\Data\Exports" `
    -FileFilter "xml" `
    -DestinationDir "C:\Backups\Xml" `
    -LogPath "C:\Logs\archive.log"
```

### 5.3. Архивы по месяцам с подпапками по дням внутри, доп. именем и форматом `yyyy-MM`
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" `
    -SourcePath "C:\Data\Exports" `
    -FileFilter "xml" `
    -DestinationDir "C:\Backups\Monthly" `
    -SortBy Month `
    -FolderSortBy Day `
    -ArchiveName "exports" `
    -DateFormat "yyyy-MM"
```
*Результат:* архивы `exports_2026-10.7z`, `exports_2026-11.7z`, а внутри каждого архива подпапки `2026-11-24\`, `2026-11-25\` и т. д.

### 5.4. Годовые архивы с вложенными папками `месяц\день` внутри
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" `
    -SourcePath "C:\App\Logs" `
    -FileFilter "*.log" `
    -DestinationDir "C:\Backups\Yearly" `
    -SortBy Year `
    -FolderSortBy MonthDay `
    -ArchiveName "app-logs"
```
*Результат:* архивы `app-logs_2025.7z`, `app-logs_2026.7z`, внутри структура `11\25\app.log`.

### 5.5. Посуточная архивация с удалением исходных файлов (`-RemoveSource`)
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" `
    -SourcePath "C:\Data\Exports" `
    -FileFilter "xml" `
    -DestinationDir "C:\Backups\Daily" `
    -SortBy Day `
    -DateFormat "yyyy-MM-dd" `
    -RemoveSource `
    -LogPath "C:\Logs\archive.log"
```

---

## 6. Запуск через BAT-обёртку и `cmd.exe`

Обёртка [windows/batch/Archive-FilesTo7z.bat](file:///c:/dev/ShellKit/windows/batch/Archive-FilesTo7z.bat) сохраняет полную совместимость с позиционными параметрами (`%1`..`%12`) и поддерживает удобные именованные ключи в любом месте командной строки.

### 6.1. Вызов справки через BAT
```cmd
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" --help
```

### 6.2. Именованные ключи BAT-обёртки
- `--sort <none|day|month|year>` *(алиасы: `--sort-by`, `-SortBy`)* — сортировка по отдельным архивам.
- `--folder-sort <none|day|month|year|month-day|year-month|year-month-day>` *(алиасы: `--inside-sort`, `-FolderSortBy`)* — подпапки внутри архива.
- `--name <префикс>` *(алиасы: `--archive-name`, `-ArchiveName`)* — дополнительное имя архива.
- `--date-format <формат>` *(алиас: `-DateFormat`)* — пользовательский формат даты.
- `--log <путь>` *(алиас: `-LogPath`)* — путь к лог-файлу.
- `--log-split <none|day|hour>` *(алиасы: `--log-period`, `-LogSplit`)* — деление логов по дням или часам.
- `--log-mode <append|overwrite>` *(алиас: `-LogMode`)* или короткий ключ `--log-overwrite` (`--log-clear`) — дописывать или перезаписывать лог при запуске.
- `--log-retention <N>` *(алиасы: `--log-retention-days`, `--log-keep-days`, `-LogRetentionDays`)* — удалять старые логи этой задачи старше `N` дней.
- Режимы: `--force`, `--update`, `--whatif`, `--delete` (`--remove-source`), `--update-delete`, `--force-delete`, `--no-progress`.

### 6.3. Позиционный синтаксис `Archive-FilesTo7z.bat`
```cmd
Archive-FilesTo7z.bat "SourcePath" ["DestinationDir"] ["FileFilter"] [CompressionLevel] [Mode] ["LogPath"] ["ArchiveType"] [--delete] [SortBy] [ArchiveName] [DateFormat] [FolderSortBy]
```

### 6.4. Примеры запуска из `cmd.exe`
```cmd
REM 1. Архивация XML-файлов как есть (9 — Ultra, файлы остаются на месте):
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" "C:\Data\Exports" "C:\Backups" "xml"

REM 2. Архивы по месяцам, внутри папки по дням, доп. имя и формат даты yyyy-MM:
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" "C:\Data\Exports" "C:\Backups" "xml" --sort month --folder-sort day --name "exports" --date-format "yyyy-MM"

REM 3. Годовые архивы в ZIP с подпапками MM\dd и обновлением существующих архивов:
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" "C:\Data\Exports" "C:\Backups" "xml" 7 --update "C:\Logs\archive.log" "zip" --sort year --folder-sort month-day --name "exports"

REM 4. Посуточная архивация с удалением исходных файлов после проверки:
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" "C:\Data\Exports" "C:\Backups" "xml" --sort day --date-format "yyyy-MM-dd" --delete
```

---

## 7. Запуск через Планировщик заданий Windows (Task Scheduler)

### 7.1. Через графический интерфейс (`taskschd.msc`)
- **Программа или сценарий (Program/script):**
  ```text
  C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe
  ```
- **Добавить аргументы (Add arguments):**
  ```text
  -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" -SourcePath "C:\Data\Exports" -FileFilter "xml" -ArchiveType "7z" -CompressionLevel 9 -DestinationDir "C:\Backups\Monthly" -SortBy Month -FolderSortBy Day -ArchiveName "exports" -DateFormat "yyyy-MM" -Update -LogPath "C:\Logs\archive.log"
  ```

### 7.2. Регистрация задачи через PowerShell
```powershell
$action = New-ScheduledTaskAction `
    -Execute "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe" `
    -Argument '-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" -SourcePath "C:\Data\Exports" -FileFilter "xml" -ArchiveType "7z" -CompressionLevel 9 -DestinationDir "C:\Backups\Monthly" -SortBy Month -FolderSortBy Day -ArchiveName "exports" -DateFormat "yyyy-MM" -Update -LogPath "C:\Logs\archive.log"'

$trigger = New-ScheduledTaskTrigger -Daily -At "23:30"
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 2)

Register-ScheduledTask -TaskName "Archive-FilesTo7z-MonthlySorted" -Action $action -Trigger $trigger -Settings $settings -User "SYSTEM" -RunLevel Limited
```

---

## 8. Коды возврата (Exit Codes)

| Код | Значение | Описание |
|---|---|---|
| `0` | Успех | Архив(ы) успешно созданы и проверены (`7z t`), либо выведена справка `-Help` / выполнен `-WhatIf`. |
| `1` | Ошибка выполнения | Ошибка чтения файла, упаковки или проверки целостности архива. |
| `2` | Ошибка источника | Не указан/не найден `-SourcePath` или в каталоге нет файлов под `-FileFilter`. |
| `3` | Нет 7-Zip | На сервере не найден `7z.exe`. |
| `4` | Архив уже существует | Целевой архив (или один из целевых архивов) уже создан, а ключи `-Update` или `-Force` не указаны. |
| `5` | Параллельный запуск | Другой экземпляр скрипта уже выполняется (блокировка мьютекса). |
| `6` | Недопустимый параметр | Неверное значение `-ArchiveType`, `-CompressionLevel`, `-SortBy`, `-FolderSortBy`, `-ArchiveName`, `-DateFormat` или коллизия имён архивов (сопровождается подсказкой `[ПОДСКАЗКА]`). |
