# Реестр проектных AI Skills (`docs/skills.md`)

Все проектные навыки расположены в каталоге `.agents/skills/` и автоматически индексируются агентом Antigravity по стандарту `SKILL.md` (progressive disclosure).

## Установленные проектные Skills

| Skill | Назначение | Источник | Путь |
|---|---|---|---|
| `powershell-administration` | Разработка и проверка скриптов Windows PowerShell 5.1 и PowerShell 7+, работа со службами, файлами, Task Scheduler и обработка ошибок | Проектная адаптация стандартов Microsoft PowerShell и спецификации Agent Skills (`anthropics/skills`) | [.agents/skills/powershell-administration/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/powershell-administration/SKILL.md) |
| `windows-system-administration` | Администрирование Windows Server, написание надёжных BAT/CMD скриптов, управление Windows Services, Event Logs и правами доступа | Проектная адаптация практик Windows Server Administration и спецификации Agent Skills | [.agents/skills/windows-system-administration/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/windows-system-administration/SKILL.md) |
| `bash-shell-scripting` | Безопасное написание Bash и POSIX SH скриптов (`set -euo pipefail`, `trap`, работа с файлами, логирование, ShellCheck) | Проектная адаптация шаблонов `linux-sysadmin-shell-scripts` / `devops-skills` | [.agents/skills/bash-shell-scripting/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/bash-shell-scripting/SKILL.md) |
| `linux-system-administration` | Управление `systemd`, `cron`, процессами, правами доступа, диагностика ресурсов и анализ журналов `journalctl` в Linux | Проектная адаптация практик `linux-skills` / `devops-skills` | [.agents/skills/linux-system-administration/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/linux-system-administration/SKILL.md) |
| `go-development` | Разработка компактных кроссплатформенных CLI-утилит на Go для системного администрирования, `context.Context`, горутины, тесты | Проектная адаптация практик `samber/cc-skills-golang` и `go-agent-skills` | [.agents/skills/go-development/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/go-development/SKILL.md) |
| `script-security-review` | Аудит безопасности скриптов: защита от инъекций, безопасное удаление/перезапись, Dry Run, исключение утечек секретов, проверка прав | Проектная адаптация стандартов безопасности DevOps/SysAdmin Agent Skills | [.agents/skills/script-security-review/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/script-security-review/SKILL.md) |
| `backup-and-recovery` | Резервное копирование и архивация: атомарное создание архивов, работа с заблокированными файлами, проверка целостности, ротация | Проектная адаптация практик Backup & Recovery Agent Skills | [.agents/skills/backup-and-recovery/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/backup-and-recovery/SKILL.md) |
| `monitoring-and-alerting` | Мониторинг CPU, RAM, дисков, служб, TCP/HTTP портов и отправка уведомлений (SMTP / отчёты) | Проектная адаптация практик Observability & Monitoring (`devops-skills`) | [.agents/skills/monitoring-and-alerting/SKILL.md](file:///c:/dev/ShellKit/.agents/skills/monitoring-and-alerting/SKILL.md) |

## Правила использования

1. Агент читает только те `SKILL.md`, которые соответствуют текущей задаче (согласно разделу 4 в [AGENTS.md](file:///c:/dev/ShellKit/AGENTS.md)).
2. Общие приоритеты и ограничения проекта всегда определяются файлом [AGENTS.md](file:///c:/dev/ShellKit/AGENTS.md).
