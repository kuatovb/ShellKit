---
name: powershell-administration
description: >-
  Use this skill when creating, modifying, reviewing, or testing Windows PowerShell 5.1 and PowerShell 7+ administrative scripts, working with files, services, processes, registry, Event Logs, or Scheduled Tasks.
---

# PowerShell Administration Skill

## 1. Compatibility (Windows PowerShell 5.1 & PowerShell 7+)
- Start scripts with `#Requires -Version 5.1`.
- Avoid PowerShell 7-only operators (`??`, `?.`, ternary `?:`, pipeline chain `&&` / `||`) unless the script explicitly targets PS 7+.
- Use `[System.IO.FileShare]::ReadWrite` when reading files that may be locked by running Windows services.
- For UTF-8 log output compatible across PS 5.1 and PS 7+, use `Add-Content -Encoding UTF8` or `[System.IO.File]::AppendAllText`.
- In `Write-Log`, write console output with `[Console]::Out.WriteLine` / `[Console]::Error.WriteLine` (instead of `Write-Output`) so log lines never pollute function return pipelines, and support the project logging flags (`-LogPath`, `-LogSplit None|Day|Hour`, `-LogMode Append|Overwrite`, `-LogRetentionDays`).

## 2. Mandatory Structure
1. `[CmdletBinding(SupportsShouldProcess = $true)]` and `param()` block with `[ValidateNotNullOrEmpty()]`.
2. `Set-StrictMode -Version Latest` and `$ErrorActionPreference = 'Stop'`.
3. Use `Join-Path` and `-LiteralPath` for all filesystem checks and operations (prevents wildcard expansion on `[` and `]`).
4. Wrap main execution in `try / catch / finally` and clean up temporary files or mutex handles in `finally`.
5. Never use `Invoke-Expression`.

## 3. Verification Steps
1. Parse AST syntax:
   ```powershell
   $t = $null; $e = $null
   [void][System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$t, [ref]$e)
   ```
2. Test `-WhatIf` mode before running state-changing operations.
3. Verify `$LASTEXITCODE` after external binary calls (`7z.exe`, `sc.exe`, `robocopy.exe`).
