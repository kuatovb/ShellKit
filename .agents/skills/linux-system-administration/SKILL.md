---
name: linux-system-administration
description: >-
  Use this skill when managing Linux systemd services, timers, cron jobs, system logs (journalctl), processes, resource utilization, or file permissions and ownership.
---

# Linux System Administration Skill

## 1. systemd & Cron Execution
- Do not assume an interactive login shell or user `PATH` inside `cron` or `systemd` units; explicitly set `PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin`.
- Use `flock -n /var/lock/<script>.lock` to prevent overlapping cron/timer executions.
- Check service states via `systemctl is-active --quiet <unit>` and `systemctl is-enabled --quiet <unit>`.

## 2. Permissions & Diagnostics
- Enforce least privilege (`chmod 0750` for scripts, `0640` for logs, `0600` for sensitive configs).
- Query logs defensively with bounded ranges: `journalctl -u <service> --since "1 hour ago" --no-pager`.
