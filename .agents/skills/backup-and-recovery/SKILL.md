---
name: backup-and-recovery
description: >-
  Use this skill when implementing file or directory backup, archiving (7z, zip, tar), archive integrity verification, locked-file staging, backup rotation, or data restoration scripts.
---

# Backup & Recovery Skill

## 1. Atomic Archiving & Integrity Verification
- Never write a new archive directly over an existing production archive.
- Create the archive as a temporary file (`*.tmp_<id>.7z`), run an integrity test (`7z t` / `gzip -t` / `tar -tf`), and only after verification succeeds move or rename it to the final destination.
- Clean up incomplete temporary archives in the `finally` / `trap` block if archiving fails.

## 2. Mitigation of Common Backup Risks
- **Same-Day Overwrite Risk:** When archive names are date-based (e.g., `dd-MM-yyyy.7z`), protect existing archives from silent overwrite:
  - Default to safe failure or support `-BackupAction` / `-Force` / automatic versioning (e.g., rotating existing `dd-MM-yyyy.7z` or creating `dd-MM-yyyy_HHmmss.7z` / updating safely via staging).
- **Locked Source Files Risk:** If a source file (e.g., `.xml` or `.log`) is held open by another process, stage a snapshot copy into a temporary folder using shared read access (`[System.IO.FileShare]::ReadWrite`) with retry backoff before invoking `7z.exe`.
- **Empty Source Files:** Validate or explicitly log zero-byte (`0 B`) source files so administrators know whether empty files were archived intentionally.
