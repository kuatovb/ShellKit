# Документация скрипта `Archive-FoldersTo7z.ps1`

## 1. Назначение и возможности

Скрипт [Archive-FoldersTo7z.ps1](file:///c:/dev/ShellKit/windows/powershell/Archive-FoldersTo7z.ps1) (и его BAT-обёртка [Archive-FoldersTo7z.bat](file:///c:/dev/ShellKit/windows/batch/Archive-FoldersTo7z.bat)) предназначен для автоматической и ручной архивации папок в архив выбранного формата (`7z`, `zip`, `gzip`, `bzip2`, `xz`, `tar`, `wim`).

По умолчанию скрипт создаёт архив в целевом каталоге с **именем архивируемой папки** (`C:\Projects\SiteA` → `D:\Backups\SiteA.7z`), сохраняя полную структуру вложенных каталогов, включая пустые подпапки.

### Ключевые особенности
- **Имя папки по умолчанию:** без дополнительных флагов архив получает имя исходной папки (`SiteA.7z`).
- **Сортировка архивов по датам в подпапки (`-SortByDate` / `-SortLabel`):** при указании флага `-SortByDate` архивы раскладываются в подпапку с текущей датой (по умолчанию в формате `yyyy-MM-dd`, например `D:\Backups\2026-11-26\SiteA.7z`). Можно задать свою дату (`-CustomDate "2026-11-20"`), произвольное название папки (`-SortLabel "Before_Update"`), свой формат даты (`-DateFormat "dd-MM-yyyy"`), иерархию папок (`-DateHierarchy YearMonth`) или дату изменения исходной папки (`-UseFolderDate`).
- **Имя архива как дата (`-DateAsName`):** позволяет назвать сам файл архива датой — текущей (`2026-11-26.7z`) или пользовательской (`-CustomDate "2026-11-20"` → `2026-11-20.7z`), а также сочетать с префиксом `-ArchiveName` или подпапкой `-SortLabel` (например, `D:\Backups\SiteA\2026-11-26.7z`).
- **Дата в суффиксе имени (`-AppendDate`):** добавляет дату к имени папки или пользовательскому имени (`SiteA_2026-11-26.7z`).
- **Своё имя архива (`-ArchiveName`):** заменяет имя папки при архивации одного каталога или работает как префикс при архивации нескольких каталогов.
- **Одна папка, список папок или пакетная обработка подпапок (`-EachSubfolder`):** можно архивировать конкретные каталоги или все дочерние папки первого уровня с фильтрацией (`-FolderFilter`).
- **Исключения (`-Exclude`) и режим содержимого (`-ContentsOnly`):** исключение временных файлов и служебных папок (`node_modules`, `.git`, `*.tmp`) и возможность упаковать содержимое без корневой папки.
- **Безопасность и надёжность:**
  - блокировка операций с системными и корневыми каталогами (`C:\`, `C:\Windows`, `C:\Program Files`, `C:\Users` и др.);
  - защита от указания `-DestinationDir` внутри архивируемой папки;
  - безопасное копирование заблокированных файлов через `FileShare.ReadWrite | FileShare.Delete` с повторными попытками;
  - пропуск символических ссылок и junctions (`ReparsePoint`) с записью `WARNING` в лог;
  - атомарная запись во временный файл, обязательная проверка целостности `7z.exe t`, защита от перезаписи (`-Force` / `-Update`), удаление исходных папок только при явном `-RemoveSource` и блокировка параллельного запуска через `Mutex`.
- **Индикация прогресса и анимация в консоли:** отображает спиннер `| / - \`, ASCII-шкалу `[############--------]`, процент `0%..100%`, счётчик обработанных файлов `Файлов: X/N` на этапах сканирования, копирования во временную область, упаковки/проверки `7z.exe` (`-bsp1`) и удаления; не загрязняет лог-файлы и отключается флагом `-NoProgress` (`--no-progress` в BAT).

---

## 2. Сценарии именования и сортировки по датам

| Задача | Ключи | Итоговый путь архива |
|---|---|---|
| По умолчанию (имя папки) | *(без флагов)* | `D:\Backups\SiteA.7z` |
| Своё название архива | `-ArchiveName "SiteA_Prod"` | `D:\Backups\SiteA_Prod.7z` |
| Сортировка в подпапку по текущей дате | `-SortByDate` | `D:\Backups\2026-11-26\SiteA.7z` |
| Сортировка в подпапку по своей дате | `-SortByDate -CustomDate "2026-11-20"` | `D:\Backups\2026-11-20\SiteA.7z` |
| Сортировка в подпапку со своим названием | `-SortByDate -SortLabel "Before_Update"` | `D:\Backups\Before_Update\SiteA.7z` |
| Иерархия папок по дате | `-SortByDate -DateHierarchy YearMonth` | `D:\Backups\2026\11\SiteA.7z` |
| Имя архива = текущая дата | `-DateAsName` | `D:\Backups\2026-11-26.7z` |
| Имя архива = своя дата | `-DateAsName -CustomDate "2026-11-20"` | `D:\Backups\2026-11-20.7z` |
| Подпапка со своим названием + имя архива = дата | `-SortLabel "SiteA" -DateAsName` | `D:\Backups\SiteA\2026-11-26.7z` |
| Имя папки + текущая дата в имени архива | `-AppendDate` | `D:\Backups\SiteA_2026-11-26.7z` |
| Формат даты `dd-MM-yyyy` | `-SortByDate -DateFormat "dd-MM-yyyy"` | `D:\Backups\26-11-2026\SiteA.7z` |

### Режимы `-DateHierarchy` (для `-SortByDate`)

| Значение | Алиасы | Структура подпапки в `-DestinationDir` |
|---|---|---|
| `Flat` *(по умолчанию)* | `flat`, `none`, `single`, `day` | `2026-11-26\` *(или свой `-DateFormat` / `-SortLabel`)* |
| `Year` | `year`, `y` | `2026\` |
| `Month` | `month`, `m` | `2026-11\` |
| `YearMonth` | `year-month`, `ym` | `2026\11\` |
| `YearMonthDay` | `year-month-day`, `ymd`, `full` | `2026\11\26\` |

---

## 3. Поддерживаемые форматы архивов и степени сжатия

| Тип архива (`-ArchiveType`) | Расширение | Допустимые уровни (`-CompressionLevel`) | По умолчанию | Особенности |
|---|---|---|---|---|
| `7z` *(по умолчанию)* | `.7z` | `0, 1, 3, 5, 7, 9` | `9` (Ultra) | Архив 7-Zip (LZMA2), максимальное сжатие |
| `zip` | `.zip` | `0, 1, 3, 5, 7, 9` | `9` (Ultra) | Архив ZIP (Deflate), совместимость с Проводником Windows |
| `gzip` (`gz`, `tar.gz`) | `.tar.gz` | `1, 5, 7, 9` *(нет `0` и `3`)* | `9` (Ultra) | Промежуточная упаковка в TAR + сжатие GZip |
| `bzip2` (`bz2`, `tar.bz2`) | `.tar.bz2` | `1, 3, 5, 7, 9` *(нет `0`)* | `9` (Ultra) | Промежуточная упаковка в TAR + сжатие BZip2 |
| `xz` (`tar.xz`) | `.tar.xz` | `0, 1, 3, 5, 7, 9` | `9` (Ultra) | Промежуточная упаковка в TAR + сжатие XZ (LZMA2) |
| `tar` | `.tar` | Только `0` | `0` (Copy) | Архивный контейнер TAR без сжатия |
| `wim` | `.wim` | Только `0` | `0` (Copy) | Образ Windows Imaging (WIM) без сжатия |

---

## 4. Параметры скрипта

| Параметр | Алиасы | Тип | Обязательный | По умолчанию | Описание |
|---|---|---|---|---|---|
| `-Help` | `-h`, `-?`, `-Usage` | `switch` | Нет | `False` | Вывести консольную справку и завершиться с кодом `0`. |
| `-SourcePath` | `-Path`, `-FolderPath` | `string[]` | **Да** (кроме `-Help`) | — | Путь к одной папке или массив путей к папкам. |
| `-DestinationDir` | `-DestDir`, `-OutDir` | `string` | Нет | Родитель источника | Целевой каталог для сохранения архивов. |
| `-ArchiveName` | `-CustomName`, `-Name` | `string` | Нет | Имя папки | Своё имя архива (замена для 1 папки, префикс для нескольких). |
| `-SortByDate` | `-ByDate`, `-DateFolder` | `switch` | Нет | `False` | Раскладывать архивы в подпапку с датой/названием внутри `-DestinationDir`. |
| `-SortLabel` | `-SortFolder`, `-SortName` | `string` | Нет | Текущая дата | Своя дата или произвольное название подпапки сортировки (автоматически включает `-SortByDate`). |
| `-CustomDate` | `-Date`, `-TargetDate`, `-SortDate` | `string` | Нет | Текущая дата | Своя дата (например `2026-11-20` или `20-11-2026`) для `-DateAsName`, `-AppendDate` и `-SortByDate`. |
| `-DateFormat` | `-DatePattern` | `string` | Нет | `yyyy-MM-dd` | Пользовательский .NET-формат даты (`yyyy-MM-dd`, `dd-MM-yyyy`, `yyyyMMdd` и др.). |
| `-DateHierarchy` | `-SortLayout` | `string` | Нет | `Flat` | Структура подпапки сортировки при `-SortByDate`: `Flat`, `Year`, `Month`, `YearMonth`, `YearMonthDay`. |
| `-UseFolderDate` | — | `switch` | Нет | `False` | Использовать `LastWriteTime` исходной папки вместо текущей даты. |
| `-DateAsName` | `-UseDateAsName`, `-DateName`, `-NameByDate` | `switch` | Нет | `False` | Сделать дату именем самого архива (например `2026-11-26.7z`). |
| `-AppendDate` | `-DateInName` | `switch` | Нет | `False` | Дописать дату к имени архива через `_` (например `SiteA_2026-11-26.7z`). |
| `-EachSubfolder` | `-Subfolders` | `switch` | Нет | `False` | Архивировать каждую дочернюю папку первого уровня внутри `-SourcePath` в отдельный архив. |
| `-FolderFilter` | `-Filter` | `string` | Нет | `*` | Маска отбора подпапок при `-EachSubfolder` (например `site_*`). |
| `-Exclude` | `-ExcludePattern` | `string[]` | Нет | — | Маски исключаемых файлов/подпапок (`node_modules`, `.git`, `*.tmp`). |
| `-ContentsOnly` | — | `switch` | Нет | `False` | Упаковать только содержимое папки без её корневого каталога внутри архива. |
| `-ArchiveType` | `-ArchiveFormat`, `-Format`, `-Type` | `string` | Нет | `7z` | Формат создаваемого архива: `7z`, `zip`, `gzip`, `bzip2`, `xz`, `tar`, `wim`. |
| `-CompressionLevel` | `-Mx`, `-Level` | `int` | Нет | `9` (или `0` для `tar`/`wim`) | Степень сжатия с валидацией и подсказками `[ПОДСКАЗКА]`. |
| `-RemoveSource` | `-DeleteSource`, `-DeleteAfterArchive`, `-Move` | `switch` | Нет | `False` | Удалить исходную папку после создания и проверки `7z t`. |
| `-Force` | — | `switch` | Нет | `False` | Перезаписать существующий архив (с резервной копией `_prev_HHmmss`). |
| `-Update` | — | `switch` | Нет | `False` | Атомарно обновить существующий архив (`7z`, `zip`, `tar`, `wim`). |
| `-LogPath` | — | `string` | Нет | — | Путь к лог-файлу (UTF-8, авторотация по размеру при 5 МБ). |
| `-LogSplit` | `-LogPeriod`, `-LogInterval`, `-LogRotation` | `string` | Нет | `None` | Деление лог-файлов по времени: `None` (один файл), `Day` (`name_yyyy-MM-dd.log`), `Hour` (`name_yyyy-MM-dd_HH.log`). |
| `-LogMode` | `-LogWriteMode` | `string` | Нет | `Append` | Режим записи при запуске: `Append` (дописывать) или `Overwrite` (очистить файл и записать заново). |
| `-LogRetentionDays` | `-LogMaxAgeDays`, `-LogKeepDays`, `-KeepLogDays` | `int` (`>= 0`) | Нет | `0` *(выкл.)* | Удалять старые лог-файлы этой задачи (дневные, часовые и `.old`) старше `N` дней. Чужие файлы в папке не затрагиваются. |
| `-SevenZipPath` | — | `string` | Нет | Автопоиск | Явный путь к исполняемому файлу `7z.exe`. |
| `-RetryCount` | — | `int` (`1..20`) | Нет | `3` | Число попыток чтения занятого файла. |
| `-RetryDelayMs` | — | `int` (`100..10000`) | Нет | `500` | Пауза между попытками чтения (мс). |
| `-NoProgress` | — | `switch` | Нет | `False` | Отключить консольную анимацию, счётчик файлов и шкалу прогресса в процентах. |
| `-WhatIf` | — | `switch` | Нет | `False` | Режим предварительного просмотра (Dry Run) без изменений на диске. |

---

## 5. Примеры запуска

### 5.1. Через PowerShell

```powershell
# Справка
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" -Help

# По умолчанию: имя архива = имя папки (D:\Backups\SiteA.7z)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" `
    -DestinationDir "D:\Backups"

# Сортировка в подпапку с текущей датой (D:\Backups\2026-11-26\SiteA.7z)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" `
    -DestinationDir "D:\Backups" `
    -SortByDate

# Сортировка в подпапку со своим названием (D:\Backups\Before_Update\SiteA.7z)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" `
    -DestinationDir "D:\Backups" `
    -SortByDate -SortLabel "Before_Update"

# Имя архива = текущая дата (D:\Backups\2026-11-26.7z)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" `
    -DestinationDir "D:\Backups" `
    -DateAsName

# Имя архива = своя дата (D:\Backups\2026-11-20.7z)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" `
    -DestinationDir "D:\Backups" `
    -DateAsName -CustomDate "2026-11-20"

# Подпапка проекта + архив с именем даты (D:\Backups\SiteA\2026-11-26.7z)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" `
    -DestinationDir "D:\Backups" `
    -SortLabel "SiteA" -DateAsName

# Пакетная архивация всех подпапок в подпапку с текущей датой и исключениями + дневные логи с хранением 14 дней
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects" -EachSubfolder `
    -DestinationDir "D:\Backups" `
    -SortByDate -Exclude "node_modules",".git","*.tmp" `
    -LogPath "C:\Logs\archive-folders.log" -LogSplit Day -LogRetentionDays 14

# Запись лога по часам с перезаписью при каждом запуске
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" `
    -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -Force `
    -LogPath "C:\Logs\archive-folders.log" -LogSplit Hour -LogMode Overwrite -LogRetentionDays 7
```

### 5.2. Через BAT-обёртку (`cmd.exe`)

```cmd
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" --help
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups"
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --sort-by-date
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --sort-label "Before_Update"
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --date-as-name
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --date-as-name --date "2026-11-20"
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects" "D:\Backups" --subfolders --sort-by-date --exclude "node_modules,.git,*.tmp" --log "C:\Logs\folders.log" --log-split day --log-retention 14
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --force --log "C:\Logs\folders.log" --log-overwrite
```

---

## 6. Настройка в планировщике задач (Windows Task Scheduler)

1. Создайте задачу с запуском **«Выполнять вне зависимости от регистрации пользователя»** (под сервисной учётной записью или `SYSTEM`).
2. В поле **Программа или сценарий** укажите:
   ```text
   powershell.exe
   ```
3. В поле **Добавить аргументы** укажите:
   ```text
   -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects" -EachSubfolder -DestinationDir "\\BackupServer\Backups\Projects" -SortByDate -LogPath "C:\Logs\Archive-FoldersTo7z.log"
   ```
   > Для сетевых каталогов при запуске под `SYSTEM` или сервисной учётной записью используйте UNC-пути (`\\server\share`), а не буквы сетевых дисков (`Z:\`).

---

## 7. Коды возврата

| Код | Описание |
|---|---|
| `0` | Успешное выполнение (или `-Help` / `-WhatIf`). |
| `1` | Ошибка чтения, упаковки или проверки целостности архива (`7z t`). |
| `2` | Не указан / не найден `-SourcePath`, путь не является папкой или нет данных для упаковки. |
| `3` | Не найден исполняемый файл `7z.exe`. |
| `4` | Целевой архив уже существует (без `-Force` и `-Update`). |
| `5` | Параллельный запуск заблокирован именованным мьютексом. |
| `6` | Недопустимое значение параметра, запрещённый системный/вложенный путь или коллизия имён архивов. |
