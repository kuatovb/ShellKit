---
name: bash-shell-scripting
description: >-
  Use this skill when writing, reviewing, or testing Linux Bash or POSIX SH scripts for file management, automation, logging, and system maintenance.
---

# Bash / Shell Scripting Skill

## 1. Interpreter & Strict Mode
- Explicitly declare `#!/usr/bin/env bash` for Bash or `#!/bin/sh` for POSIX SH. Never mix Bashisms (`[[ ]]`, arrays) into `/bin/sh` scripts.
- For Bash scripts, enable strict mode:
  ```bash
  set -euo pipefail
  IFS=$'\n\t'
  ```
- Register cleanup handlers with `trap`:
  ```bash
  cleanup() { rm -rf -- "${TMP_DIR:-}"; }
  trap cleanup EXIT INT TERM
  ```

## 2. Safe Argument & File Handling
- Quote all parameter expansions (`"$var"`).
- Pass `--` before positional file paths (`rm -f -- "$target"`, `cp -- "$src" "$dst"`) to prevent leading-dash injection.
- Never use `eval`.
- Support `--dry-run` for destructive or bulk file operations.

## 3. Verification Steps
- Syntax check: `bash -n script.sh` (or `sh -n script.sh`).
- Static analysis: `shellcheck script.sh` when installed.
