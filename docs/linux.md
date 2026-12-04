# Linux: Setup and Scheduling

On Linux the backups are run by `run-backups.sh` from cron or a systemd timer.
The shell script loads credentials from an env file, then hands off to
`Run-Backups.ps1`, the same orchestrator Windows uses.

## Quick start

1. Install [PowerShell 7](https://learn.microsoft.com/powershell/scripting/install/linux-overview)
   and get the code:

   ```bash
   git clone https://github.com/sy-kr/unified_sharepoint_backup.git /opt/spbackup
   cd /opt/spbackup
   ```

2. Create the app registration and a certificate, and put the PFX at
   `certs/spbackup.pfx`: see [App registration](app-registration.md).
3. Copy `backup-config.example.psd1` to `backup-config.psd1` and add your jobs
   (see [Scheduled backups and the config file](scheduling.md)).
4. Create the [credential env file](#credential-env-file).
5. Test it. The dry run lists what each job would back up without downloading
   anything:

   ```bash
   set -a; . /etc/spbackup/env; set +a
   pwsh -NoProfile -File Run-Backups.ps1 -DryRun
   pwsh -NoProfile -File Run-Backups.ps1
   ```

6. Schedule `run-backups.sh` with [cron](#cron) or a
   [systemd timer](#systemd-timer-alternative-to-cron).

To run a single backup by hand instead, export `TENANT_ID` and `CLIENT_ID` and
call `spbackup.ps1` directly; see the [command reference](commands.md).

> **Interactive vs headless:** Running `Run-Backups.ps1` directly shows all
> job output (including `--verbose`) in the console.  The `run-backups.sh`
> wrapper passes `-Headless` which suppresses all console output — only log
> files and email are produced.  This is the recommended mode for cron /
> systemd.

---

## Credential env file

Store credentials in a file readable only by the backup user.
`run-backups.sh` sources this file automatically.

```bash
sudo mkdir -p /etc/spbackup
sudo tee /etc/spbackup/env << 'EOF'
TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
SMTP_PASSWORD=your-smtp-password
EOF
sudo chmod 600 /etc/spbackup/env
sudo chown root:root /etc/spbackup/env
```

> **Note:** Values should **not** be quoted or exported. The wrapper script
> sources the file and exports the variables itself. `SMTP_PASSWORD` is only
> needed when `Smtp.User` is set in the config.

Authentication is by certificate: place a PFX at `certs/spbackup.pfx`, readable
only by the backup user (see [Certificate](app-registration.md#certificate)).
If it lives elsewhere or has a password, add `CERT_PATH` /
`CERT_PASSWORD` to the env file.

If your env file is somewhere other than `/etc/spbackup/env`, override it:

```bash
ENV_FILE=/home/backups/.spbackup-env ./run-backups.sh
```

---

## Cron

### Using the orchestrator (recommended)

The orchestrator runs all jobs, collects results, and sends a single email
report:

```cron
# Daily at 02:00
0 2 * * * cd /opt/spbackup && /opt/spbackup/run-backups.sh >> /var/log/spbackup.log 2>&1
```

### Running individual jobs directly

If you don't need the orchestrator, call `spbackup.ps1` directly:

```cron
# Every 6 hours
0 */6 * * * . /etc/spbackup/env && cd /opt/spbackup && /usr/bin/pwsh ./spbackup.ps1 list backup --url "https://contoso.sharepoint.com/sites/team" --list "Tasks" --out /var/lib/spbackup/lists >> /var/log/spbackup-list.log 2>&1
0 */6 * * * . /etc/spbackup/env && cd /opt/spbackup && /usr/bin/pwsh ./spbackup.ps1 library backup --url "https://contoso.sharepoint.com/sites/team" --library "Documents" --out /var/lib/spbackup/docs >> /var/log/spbackup-library.log 2>&1
```

---

## systemd timer (alternative to cron)

If you prefer systemd timers, create two unit files:

**`/etc/systemd/system/spbackup.service`**

```ini
[Unit]
Description=SharePoint Backup Suite
After=network-online.target
Wants=network-online.target

[Service]
Type=oneshot
User=spbackup
WorkingDirectory=/opt/spbackup
ExecStart=/opt/spbackup/run-backups.sh
TimeoutStartSec=14400
EnvironmentFile=/etc/spbackup/env

# Hardening
ProtectSystem=full
PrivateTmp=true
NoNewPrivileges=true
```

**`/etc/systemd/system/spbackup.timer`**

```ini
[Unit]
Description=Run SharePoint backups daily

[Timer]
OnCalendar=*-*-* 02:00:00
Persistent=true
RandomizedDelaySec=300

[Install]
WantedBy=timers.target
```

Enable:

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now spbackup.timer
```

Check status:

```bash
systemctl list-timers spbackup*
journalctl -u spbackup.service --since today
```

---

## How it works

```
cron / systemd
  └── run-backups.sh
        ├── source /etc/spbackup/env   (TENANT_ID, CLIENT_ID, SMTP_PASSWORD)
        └── exec pwsh Run-Backups.ps1 -Headless
              ├── backup-config.psd1               (jobs, output, SMTP)
              ├── spbackup.ps1 library backup ...  (output to log files only)
              ├── spbackup.ps1 list backup ...
              ├── spbackup.ps1 loop backup ...
              └── Email report (SMTP)
```

---

## Log files

All logs are written to `<BackupBase>/orchestrator-logs/`:

| File | Contents |
|------|----------|
| `backup-report-<timestamp>.txt` | Overall summary (also emailed) |
| `job-<label>.log` | Full output for each individual job |
