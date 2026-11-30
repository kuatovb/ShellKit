---
name: windows-system-administration
description: >-
  Use this skill when writing or testing Windows Batch (BAT/CMD) scripts, managing Windows Services, Scheduled Tasks, Event Logs, processes, network settings, or permissions on Windows and Windows Server.
---

# Windows System Administration & BAT/CMD Skill

## 1. BAT / CMD Best Practices
- Always begin with:
  ```bat
  @echo off
  setlocal EnableExtensions EnableDelayedExpansion
  ```
- Anchor paths to the script directory (`%~dp0`) rather than relying on the current working directory (`%CD%`).
- Quote all file and directory variables (`"%SOURCE_DIR%"`, `"%~1"`).
- Avoid parsing `%DATE%` and `%TIME%` directly in BAT when locale-independent formatting is needed; delegate date formatting or complex operations to `powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass`.
- Check exit codes immediately after external commands:
  ```bat
  set "EXIT_CODE=%ERRORLEVEL%"
  if not "%EXIT_CODE%"=="0" (
      echo [ERROR] Command failed with exit code %EXIT_CODE% >&2
      exit /b %EXIT_CODE%
  )
  ```
- When running from Windows Task Scheduler or automated pipelines, never leave interactive `pause` commands unless behind an explicit flag.
- In BAT wrappers around file-processing scripts, forward `--no-progress` / `-NoProgress` to the underlying script so automated jobs can disable console progress animation when needed.

## 2. Windows Services & Task Scheduler
- Check service existence and current state before starting/stopping.
- Account for services running under `NT AUTHORITY\SYSTEM` or service accounts lacking mapped network drives (`Z:\`); always use UNC paths (`\\server\share`) for network resources.

## 3. Verification Steps
- Execute BAT scripts via `cmd.exe /c "<path_to_script.bat>"` and verify `%ERRORLEVEL%`.
- Test paths containing spaces and empty/locked files.
