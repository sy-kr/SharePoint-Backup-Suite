#!/usr/bin/env bash
# ---------------------------------------------------------------------------
#  run-backups.sh - Thin wrapper for Run-Backups.ps1 on Linux / macOS.
#
#  Loads credentials from an env file, then calls the PowerShell
#  orchestrator.  Use this as the target for a cron job or systemd timer.
#
#  -Headless suppresses all console output (recommended for cron / systemd).
#  Remove it to see verbose output when running interactively.
#
#  Usage:
#    ./run-backups.sh                         # headless (cron / systemd)
#    ENV_FILE=/path/to/env ./run-backups.sh   # custom env file
#
#  For interactive use with console output:
#    pwsh -NoProfile -File Run-Backups.ps1
#
#  First-time setup:
#    1. Copy backup-config.example.psd1 to backup-config.psd1 and edit it
#    2. Create an env file (see docs/linux.md)
#    3. Add a cron entry (see docs/linux.md)
# ---------------------------------------------------------------------------
set -euo pipefail

# Directory where spbackup.ps1 and Run-Backups.ps1 live (this script's own)
SPBACKUP_DIR="$(cd "$(dirname "$0")" && pwd)"

# Credential / env file (override with ENV_FILE environment variable)
ENV_FILE="${ENV_FILE:-/etc/spbackup/env}"

if [[ -f "$ENV_FILE" ]]; then
    # shellcheck source=/dev/null
    source "$ENV_FILE"
    export TENANT_ID CLIENT_ID CLIENT_SECRET SMTP_PASSWORD 2>/dev/null || true
else
    echo "WARNING: env file not found at $ENV_FILE" >&2
    echo "Set TENANT_ID, CLIENT_ID, CLIENT_SECRET (and SMTP_PASSWORD) before running." >&2
fi

exec pwsh -NoProfile -NonInteractive -File "${SPBACKUP_DIR}/Run-Backups.ps1" -Headless
