# Документация скрипта `Search-TextInFiles.ps1`

## 1. Назначение и возможности

Скрипт [Search-TextInFiles.ps1](file:///c:/dev/ShellKit/windows/powershell/Search-TextInFiles.ps1) (и его BAT-обёртка [Search-TextInFiles.bat](file:///c:/dev/ShellKit/windows/batch/Search-TextInFiles.bat)) предназначен для поиска указанного пользователем текстового значения внутри обычных файлов **и внутри архивов** в выбранной папке (или списке папок/файлов/архивов).

После нахождения совпадений скрипт выводит:
- **полный путь к каждому файлу** (а для файла внутри архива — полный путь к архиву и точный путь внутри него в формате `<ПутьКАрхиву> -> <ПутьВнутриАрхива>`);
- **точные места совпадений**: номер строки (начиная с `1`), позиции (столбцы) всех вхождений в строке и фрагмент самой строки (при необходимости — с соседними строками контекста).

### Ключевые особенности
- **Поиск по подстроке по умолчанию (включая слитный текст):** скрипт не требует, чтобы искомое значение было отдельным словом. Например, запрос `Андрей` найдёт `Андрей`, `АндрейАндреич`, `КлиентАндрей123`, `андрей_иванов@corp.local` (регистр по умолчанию не учитывается).
- **Автоматический поиск внутри архивов (включён по умолчанию):** при обнаружении архива скрипт заглядывает внутрь него и проверяет находящиеся там файлы:
  - **`.zip`** — встроенно через `.NET` (`System.IO.Compression.ZipArchive`), **без внешних зависимостей** и без распаковки на диск;
  - **`.7z`, `.rar`, `.tar`, `.gz`, `.tgz`, `.bz2`, `.tbz2`, `.xz`, `.txz`, `.wim`, `.cab`** — через `7-Zip` (`7z.exe`, автопоиск или `-SevenZipPath`) с безопасной временной распаковкой и автоматической очисткой;
  - **вложенные архивы** (`.tar.gz`, `.tar.bz2`, `.tar.xz`, `.zip` внутри `.7z` и т.д.) — поддерживаются рекурсивно до глубины `-MaxArchiveDepth` (по умолчанию `3`);
  - **защита от zip-бомб и паролей:** проверяется распакованный размер перед извлечением (`-MaxArchiveExtractMB`, по умолчанию `512` МБ), а зашифрованные/запароленные архивы безопасно пропускаются с предупреждением `WARNING` без зависания;
  - при необходимости поиск внутри архивов отключается ключом `-SkipArchives`.
- **Все вхождения в строке:** если искомое значение встречается в одной строке несколько раз (например, `АндрейАндрей`), выводятся все позиции (`поз. 1, 7`) и общее количество совпадений.
- **Автоопределение кодировок (`-Encoding Auto`):** корректно читает файлы (в том числе внутри архивов) в `UTF-8` (с BOM и без BOM), `UTF-16 LE/BE`, `UTF-32`, а также автоматически определяет кириллические файлы в `Windows-1251` без BOM.
- **Потоковое чтение и работа с занятыми файлами:** файлы читаются построчно с доступом `FileShare.ReadWrite | FileShare.Delete`, что позволяет искать в активных логах запущенных служб Windows.
- **Защита от бинарных файлов, гигантских файлов и циклов ссылок:** бинарные файлы (`0x00` без текстового BOM), файлы больше `-MaxFileSizeMB` (по умолчанию `100` МБ) и символические ссылки/junctions (`ReparsePoint`) пропускаются автоматически.
- **Экспорт отчёта и Dry Run:** сохранение результатов в `Text`, `CSV` или `JSON` (`-OutputPath`, `-OutputFormat`) с полями `ArchivePath` и `ArchiveEntry`, защитой от перезаписи (`-Force`), блокировкой мьютексом и режимом предварительного просмотра (`-WhatIf`).
- **Стандартное логирование ShellKit:** `-LogPath`, `-LogSplit None|Day|Hour`, `-LogMode Append|Overwrite`, `-LogRetentionDays`.
- **Индикация прогресса и анимация в консоли:** отображает спиннер `| / - \`, ASCII-шкалу `[############--------]`, процент `0%..100%` и счётчик файлов `Файлов: X/N` (включая файлы внутри архивов и число совпадений). Прогресс автоматически очищается перед выводом найденных совпадений, не попадает в лог-файлы/отчёты и не мешает `-PassThru`; отключается флагом `-NoProgress` (`--no-progress` в BAT).

---

## 2. Пример вывода в консоль

```text
================================================================================
 РЕЗУЛЬТАТЫ ПОИСКА В ФАЙЛАХ
================================================================================
 Искомое значение: "Андрей" (подстрока (включая слитный текст), без учёта регистра)
 Путь поиска:      C:\Data\Docs (поиск в архивах: вкл.)
--------------------------------------------------------------------------------

[ФАЙЛ #1] C:\Data\Docs\users.txt (совпадений: 3, строк: 2)
  Строка 2, поз. 1, 13: АндрейАндреич и андрей_иванов
  Строка 8, поз. 15: Ответственный: КлиентАндрей01

[ФАЙЛ #2] C:\Data\Docs\backup.zip -> inner\clients.txt (совпадений: 1, строк: 1)
  Строка 4, поз. 10: Менеджер: АндрейПетров

[ФАЙЛ #3] C:\Data\Docs\release.tar.gz -> release.tar -> logs\app.log (совпадений: 1, строк: 1)
  Строка 12, поз. 20: Создано пользователемАндрей01

--------------------------------------------------------------------------------
 ИТОГО: найдено совпадений — 5 (в файлах: 3); просканировано файлов — 14 (внутри архивов: 6; проверено архивов: 3).
 Пропущено: бинарных — 1, крупных — 0, архивов — 0, ссылок — 0; ошибок чтения/доступа — 0.
 Время выполнения: 0.12 сек.
================================================================================
```

---

## 3. Параметры скрипта

| Параметр | Алиасы | Тип | Обязательный | По умолчанию | Описание |
|---|---|---|---|---|---|
| `-Help` | `-h`, `-?`, `-Usage` | `switch` | Нет | `False` | Вывести консольную справку и завершиться с кодом `0`. |
| `-Path` | `-SearchPath`, `-SourcePath`, `-FolderPath`, `-Dir` | `string[]` | **Да** (кроме `-Help`) | — | Путь к папке (или массив путей к папкам/файлам/архивам) для поиска. |
| `-Query` | `-Pattern`, `-SearchText`, `-Value`, `-Text`, `-Find` | `string` | **Да** (кроме `-Help`) | — | Искомое текстовое значение (по умолчанию — подстрока). |
| `-Include` | `-FileFilter`, `-Filter`, `-Mask` | `string[]` | Нет | `*` (все файлы) | Маски или расширения файлов (`"*.txt","*.log"` или `"txt,xml"`). Применяется и к файлам внутри архивов. |
| `-Exclude` | `-ExcludePattern` | `string[]` | Нет | — | Маски исключаемых файлов и подпапок (`".git","node_modules","*.bak"`). |
| `-NoRecurse` | `-TopDirectoryOnly` | `switch` | Нет | `False` | Искать только в корне указанной папки, без подпапок. |
| `-CaseSensitive` | `-MatchCase`, `-cs` | `switch` | Нет | `False` | Учитывать регистр букв при поиске. |
| `-WholeWord` | `-Word` | `switch` | Нет | `False` | Искать только целое слово (по границам слова; несовместимо с `-Regex`). |
| `-Regex` | `-UseRegex` | `switch` | Нет | `False` | Интерпретировать `-Query` как регулярное выражение .NET. |
| `-Encoding` | `-CodePage` | `string` | Нет | `Auto` | Кодировка чтения: `Auto`, `UTF8`, `Windows1251` (`1251`), `OEM866` (`866`), `Unicode` (`UTF16`), `BigEndianUnicode` (`UTF16BE`), `ASCII`. |
| `-IncludeBinary` | — | `switch` | Нет | `False` | Проверять также бинарные файлы (по умолчанию пропускаются). |
| `-SkipArchives` | `-NoArchives` | `switch` | Нет | `False` | Отключить поиск внутри архивов (по умолчанию поиск в архивах включён). |
| `-MaxArchiveDepth` | — | `int` (`1..10`) | Нет | `3` | Максимальная глубина вложенных архивов (`.tar.gz`, архив в архиве и т.д.). |
| `-MaxArchiveExtractMB` | `-MaxArchiveMB` | `int` (`0..102400`) | Нет | `512` | Максимальный распакованный размер одного архива в МБ для защиты от zip-бомб (`0` — без лимита). |
| `-SevenZipPath` | — | `string` | Нет | Автопоиск | Явный путь к `7z.exe` (нужен для `.7z`, `.rar`, `.tar`, `.gz`, `.bz2`, `.xz`, `.wim`, `.cab`; `.zip` работает без `7z.exe`). |
| `-MaxFileSizeMB` | — | `int` (`0..102400`) | Нет | `100` | Максимальный размер одного проверяемого файла в МБ (`0` — без лимита). |
| `-ContextLines` | `-Context` | `int` (`0..20`) | Нет | `0` | Число строк контекста до и после найденной строки. |
| `-MaxMatches` | `-Limit` | `int` (`>= 0`) | Нет | `0` | Остановить поиск после нахождения `N` совпадений (`0` — без лимита). |
| `-MaxLinePreview` | — | `int` (`>= 0`) | Нет | `300` | Максимальная длина фрагмента строки на экране (`0` — выводить целиком). |
| `-FilesOnly` | `-ListFiles` | `switch` | Нет | `False` | Выводить только полные пути найденных файлов/архивов и число совпадений. |
| `-OutputPath` | `-ReportPath`, `-OutFile` | `string` | Нет | — | Путь к файлу для сохранения результатов поиска. |
| `-OutputFormat` | `-ReportFormat`, `-Format` | `string` | Нет | `Text` | Формат отчёта при `-OutputPath`: `Text`, `CSV`, `JSON`. |
| `-Force` | — | `switch` | Нет | `False` | Разрешить перезапись существующего файла `-OutputPath`. |
| `-FailOnNoMatch` | — | `switch` | Нет | `False` | Вернуть код `1`, если совпадений не найдено (по умолчанию `0`). |
| `-PassThru` | — | `switch` | Нет | `False` | Возвращать объекты совпадений в конвейер PowerShell (`FilePath`, `ArchivePath`, `ArchiveEntry`, `LineNumber`, `Columns`, `MatchCount`, `Matches`, `LineText`). |
| `-LogPath` | — | `string` | Нет | — | Путь к лог-файлу (UTF-8, авторотация при 5 МБ в `.old`). |
| `-LogSplit` | `-LogPeriod`, `-LogInterval`, `-LogRotation` | `string` | Нет | `None` | Деление логов по времени: `None`, `Day` (`name_yyyy-MM-dd.log`), `Hour` (`name_yyyy-MM-dd_HH.log`). |
| `-LogMode` | `-LogWriteMode` | `string` | Нет | `Append` | Режим записи лога при старте: `Append` (дописывать) или `Overwrite` (очистить). |
| `-LogRetentionDays` | `-LogMaxAgeDays`, `-LogKeepDays`, `-KeepLogDays` | `int` (`>= 0`) | Нет | `0` *(выкл.)* | Удалять старые логи этой задачи старше `N` дней. |
| `-NoProgress` | — | `switch` | Нет | `False` | Отключить консольную анимацию, счётчик файлов и шкалу прогресса в процентах. |
| `-WhatIf` | — | `switch` | Нет | `False` | Режим Dry Run: показать список файлов и архивов без чтения, распаковки и записи. |

---

## 4. Примеры запуска

### 4.1. Через PowerShell

```powershell
# Справка
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" -Help

# Базовый поиск подстроки в обычных файлах и внутри архивов (.zip, .7z, .tar.gz и др.)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" `
    -Path "C:\Data\Docs" `
    -Query "Андрей"

# Поиск только в .txt и .log (включая файлы внутри архивов), исключая папку backup
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" `
    -Path "C:\Backups" `
    -Query "Андрей" `
    -Include "*.txt","*.log" `
    -Exclude "backup" `
    -ContextLines 1

# Поиск без захода внутрь архивов
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" `
    -Path "C:\Data" `
    -Query "Андрей" `
    -SkipArchives

# Поиск с экспортом результатов в CSV и дневным логированием (хранение логов 14 дней)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" `
    -Path "C:\Backups" `
    -Query "Андрей" `
    -OutputPath "C:\Reports\search_andrey.csv" `
    -OutputFormat CSV `
    -Force `
    -LogPath "C:\Logs\search-text.log" `
    -LogSplit Day `
    -LogRetentionDays 14

# Использование в PowerShell-конвейере с объектами (-PassThru)
$hits = & "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" -Path "C:\Backups" -Query "Андрей" -PassThru
$hits | Select-Object FilePath, LineNumber, Columns, LineText | Format-Table -AutoSize
```

### 4.2. Через BAT-обёртку (`cmd.exe`)

```cmd
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" --help
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" "C:\Data\Docs" "Андрей"
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" "C:\Backups" "Андрей" --include "*.txt,*.log" --max-archive-depth 3
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" "C:\Data\Docs" "Андрей" --skip-archives
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" "C:\Backups" "Андрей" --output "C:\Reports\found.json" --format JSON --force
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" "C:\Backups" "Андрей" --whatif
```

---

## 5. Настройка в планировщике задач (Windows Task Scheduler)

1. Создайте задачу с запуском **«Выполнять вне зависимости от регистрации пользователя»** (под сервисной учётной записью с правами на чтение нужных каталогов и запись в `%TEMP%`, папку отчётов и логов).
2. В поле **Программа или сценарий** укажите:
   ```text
   powershell.exe
   ```
3. В поле **Добавить аргументы** укажите:
   ```text
   -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" -Path "\\FileServer\Backups\Logs" -Query "CRITICAL_ERROR" -Include "*.log","*.txt" -OutputPath "C:\Reports\critical_hits.csv" -OutputFormat CSV -Force -LogPath "C:\Logs\Search-TextInFiles.log" -LogSplit Day -LogRetentionDays 14
   ```
   > Для сетевых ресурсов используйте UNC-пути (`\\server\share`), а не буквы сетевых дисков.

---

## 6. Коды возврата

| Код | Описание |
|---|---|
| `0` | Поиск завершён успешно (или `-Help` / `-WhatIf`). |
| `1` | Критическая ошибка чтения/записи отчёта, либо совпадений не найдено при активном флаге `-FailOnNoMatch`. |
| `2` | Не указан / не найден путь `-Path`, либо не указано искомое значение `-Query`. |
| `3` | Явно указанный в `-SevenZipPath` исполняемый файл `7z.exe` не найден. |
| `4` | Целевой файл отчёта `-OutputPath` уже существует без ключа `-Force`. |
| `5` | Параллельная запись в тот же файл `-OutputPath` заблокирована мьютексом. |
| `6` | Недопустимое значение параметра (кодировка, формат отчёта, регулярное выражение, глубина/размер архива, несовместимые ключи, параметры логирования и т.п.). |
