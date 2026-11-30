# ShellKit

Библиотека практических инструментов и скриптов для системного администрирования и автоматизации инфраструктуры **Windows** и **Linux**.

Приоритет разработки: **Надёжность → Безопасность → Простота → Понятность → Производительность**.

---

## 1. Поддерживаемые технологии

- **PowerShell** (Windows PowerShell 5.1 и PowerShell 7+) — основной инструмент администрирования Windows.
- **BAT / CMD** — обёртки запуска, тестирование, простые системные сценарии Windows.
- **Bash / POSIX SH** — администрирование Linux, работа с `systemd`, `cron`, файлами и мониторингом.
- **Go** — самостоятельные кроссплатформенные CLI-утилиты.

---

## 2. Структура проекта

```text
ShellKit/
├── AGENTS.md                       # Главные правила для AI-агента
├── README.md                       # Общее описание и инструкции проекта
├── docs/
│   ├── Archive-FilesTo7z.md        # Полное руководство по скрипту Archive-FilesTo7z.ps1
│   ├── Archive-FoldersTo7z.md      # Полное руководство по скрипту Archive-FoldersTo7z.ps1
│   ├── Search-TextInFiles.md       # Полное руководство по скрипту Search-TextInFiles.ps1
│   ├── architecture.md             # Архитектура и принципы организации
│   ├── development-standards.md    # Стандарты кодирования, логирования и безопасности
│   └── skills.md                   # Реестр установленных проектных AI Skills
├── windows/
│   ├── batch/                      # Скрипты BAT / CMD
│   └── powershell/                 # Скрипты PowerShell (.ps1)
├── linux/
│   └── bash/                       # Скрипты Bash / POSIX SH (.sh)
├── cross-platform/
│   └── go/                         # Утилиты на Go
├── common/
│   └── templates/                  # Шаблоны скриптов и конфигураций
├── tests/                          # Тестовые сценарии и проверка утилит
└── .agents/
    └── skills/                     # Проектные AI Skills (SKILL.md)
```

---

## 3. Как добавлять новые скрипты

1. Определите целевую ОС и выберите подходящий язык согласно [AGENTS.md](file:///c:/dev/ShellKit/AGENTS.md).
2. Разместите скрипт в соответствующем каталоге (`windows/powershell/`, `windows/batch/`, `linux/bash/` или `cross-platform/go/`).
3. Оформите заголовок скрипта согласно [docs/development-standards.md](file:///c:/dev/ShellKit/docs/development-standards.md) (назначение, требования, параметры, коды возврата, примеры).
4. Реализуйте валидацию входных параметров, логирование, консольный прогресс с анимацией (ASCII-шкала, счётчик файлов, проценты и флаг `-NoProgress` / `--no-progress`), режим Dry Run (`-WhatIf` / `--dry-run`) и обработку ошибок.
5. Добавьте или запустите проверочный тест в каталоге `tests/`.

---

## 4. Как запускать скрипты

### PowerShell (Windows)
```powershell
# Архивация файлов (один архив за текущую дату)
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" -SourcePath "C:\Data\Export" -FileFilter "xml" -DestinationDir "C:\Backups\Xml" -CompressionLevel 9

# Сортировка файлов по месяцам + подпапки по дням внутри архива + доп. имя и формат даты
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FilesTo7z.ps1" -SourcePath "C:\Data\Export" -FileFilter "xml" -DestinationDir "C:\Backups\Xml" -SortBy Month -FolderSortBy Day -ArchiveName "export" -DateFormat "yyyy-MM"

# Архивация папки (имя архива по умолчанию = имя папки)
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups"

# Архивация папки с сортировкой в подпапку по текущей дате (или -DateAsName для имени архива как дата)
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Archive-FoldersTo7z.ps1" -SourcePath "C:\Projects\SiteA" -DestinationDir "D:\Backups" -SortByDate

# Поиск значения (подстроки, включая слитные слова) в файлах и внутри архивов указанной папки
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "C:\dev\ShellKit\windows\powershell\Search-TextInFiles.ps1" -Path "C:\Data\Docs" -Query "Андрей"
```

### BAT / CMD (Windows)
```cmd
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" "C:\Data\Export" "C:\Backups\Xml" "xml" 9
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FilesTo7z.bat" "C:\Data\Export" "C:\Backups\Xml" "xml" --sort month --folder-sort day --name "export" --date-format "yyyy-MM"
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --sort-by-date
cmd.exe /c "C:\dev\ShellKit\windows\batch\Archive-FoldersTo7z.bat" "C:\Projects\SiteA" "D:\Backups" --date-as-name
cmd.exe /c "C:\dev\ShellKit\windows\batch\Search-TextInFiles.bat" "C:\Data\Docs" "Андрей"
```

### Bash (Linux)
```bash
chmod +x ./linux/bash/<script_name>.sh
./linux/bash/<script_name>.sh --help
```

---

## 5. Как проверять код

### PowerShell
1. **Проверка синтаксиса (встроенный AST-парсер PowerShell 5.1+):**
   ```powershell
   $tokens = $null; $errors = $null
   [void][System.Management.Automation.Language.Parser]::ParseFile("windows\powershell\Archive-FilesTo7z.ps1", [ref]$tokens, [ref]$errors)
   if ($errors.Count -gt 0) { $errors; exit 1 } else { "Syntax OK" }
   ```
2. **Статический анализ PSScriptAnalyzer (при наличии модуля):**
   ```powershell
   Invoke-ScriptAnalyzer -Path .\windows\powershell\ -Recurse -Severity Warning,Error
   ```
   *Установка при необходимости:* `Install-Module -Name PSScriptAnalyzer -Scope CurrentUser -Force`
3. **Модульное тестирование Pester:**
   ```powershell
   Invoke-Pester -Path .\tests\
   ```

### BAT / CMD
1. **Запуск тестовых наборов через CMD:**
   ```cmd
   cmd.exe /c "C:\dev\ShellKit\tests\Test-ArchiveFilesTo7z.bat"
   cmd.exe /c "C:\dev\ShellKit\tests\Test-ArchiveFoldersTo7z.bat"
   cmd.exe /c "C:\dev\ShellKit\tests\Test-SearchTextInFiles.bat"
   ```

### Linux / Bash
1. **Проверка синтаксиса:**
   ```bash
   bash -n linux/bash/<script>.sh
   ```
2. **Статический анализ ShellCheck и форматирование shfmt:**
   ```bash
   shellcheck linux/bash/*.sh
   shfmt -d linux/bash/
   ```
3. **Тестирование Bats:**
   ```bash
   bats tests/
   ```

### Go
```powershell
go fmt ./...
go vet ./...
go test -v ./...
```

---

## 6. Использование AI Skills

Проектные AI Skills расположены в `.agents/skills/<skill-name>/SKILL.md` и автоматически обнаруживаются AI-агентом при работе в репозитории. Подробный реестр и правила подключения приведены в [docs/skills.md](file:///c:/dev/ShellKit/docs/skills.md).
