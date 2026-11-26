---
name: script-security-review
description: >-
  Use this skill when auditing or writing scripts that delete, overwrite, move, or archive files, modify system services, handle credentials, or accept user-supplied paths and parameters.
---

# Script Security Review Skill

## 1. Destructive Operation Safeguards
- Block operations on root or system directories (`C:\`, `C:\Windows`, `C:\Program Files`, `/`, `/etc`, `/usr`, `/var`).
- Require explicit confirmation flags (`-Force`, `-Apply`, `--execute`) before overwriting backups or deleting files.
- Provide a Dry Run mode (`-WhatIf` / `--dry-run`) that logs every planned action without touching the disk.

## 2. Secrets & Input Hygiene
- Never hardcode passwords, API keys, or tokens in scripts; read from secure environment variables, Windows Credential Manager, or protected files.
- Never print secrets to stdout, stderr, or log files.
- Use `-LiteralPath` in PowerShell and `--` in CLI tools (`7z`, `rm`, `cp`) so filenames starting with `-` or containing `[` `]` cannot trigger flag or wildcard injection.

## 3. Concurrency Safety
- Protect state-changing scripts against concurrent execution using named mutexes (`System.Threading.Mutex` on Windows) or lock files (`flock` on Linux).
