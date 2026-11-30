---
name: go-development
description: >-
  Use this skill when writing, testing, or compiling standalone cross-platform Go CLI utilities for system administration, concurrency, network diagnostics, or REST API integration.
---

# Go Development Skill (SysAdmin CLI Utilities)

## 1. Design Principles
- Prefer the Go standard library (`flag`, `os`, `io`, `net/http`, `context`, `os/signal`) over third-party packages.
- Keep utilities small and self-contained; only split packages when complexity genuinely warrants it.
- Handle every error explicitly (`if err != nil`); never discard errors from `Close()` on writable files or archives.
- Use `context.WithTimeout` and `signal.NotifyContext(ctx, os.Interrupt, syscall.SIGTERM)` for graceful termination.
- For file-processing CLIs, render an ASCII spinner, percentage bar (`[############--------]`), and processed file counter to `os.Stderr` only when attached to a TTY (throttled ~100ms), support `--no-progress`, keep `os.Stdout` and log files clean, and finalize/clear the progress line via `defer`.

## 2. Verification & Cross-Compilation
- Format and vet: `go fmt ./... && go vet ./...`
- Run unit tests: `go test -v ./...`
- Cross-compile when requested (`GOOS=windows GOARCH=amd64`, `GOOS=linux GOARCH=amd64`).
