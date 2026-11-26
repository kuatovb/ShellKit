---
name: monitoring-and-alerting
description: >-
  Use this skill when building server health checks, CPU/RAM/disk space monitors, service availability checks, TCP/HTTP endpoint probes, or SMTP notification scripts.
---

# Monitoring & Alerting Skill

## 1. Deterministic Probes & Timeouts
- Always enforce explicit connection and execution timeouts on TCP, HTTP, DNS, and WMI/CIM probes.
- Define configurable warning and critical thresholds (e.g., disk free space `< 15%` WARNING, `< 5%` ERROR).

## 2. Alerting & Reporting
- Prevent alert storms by logging state transitions or supporting cooldown intervals.
- Ensure monitoring scripts return distinct exit codes (`0` OK, `1` Warning, `2` Critical) for seamless integration with schedulers and monitoring agents.
