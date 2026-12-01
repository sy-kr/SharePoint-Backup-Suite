# Configuration for Run-Backups.ps1.
#
# On Windows, Setup.cmd creates backup-config.psd1 for you.  Otherwise copy
# this file to backup-config.psd1 (next to Run-Backups.ps1) and edit it.
# It holds no secrets: the SMTP password and the certificate reference come
# from Windows Credential Manager (Setup.ps1) or environment variables.
@{
    # Root output directory.  Each job writes to its own 'Out' folder below it;
    # reports and per-job logs go to <BackupBase>/orchestrator-logs.
    # Windows example: 'D:\SharePointBackups'
    BackupBase = '/var/lib/spbackup'

    # Days a library backup keeps previous versions of changed files, and files
    # deleted on SharePoint, in its archive folder.  Default 180; 0 = forever.
    RetainDays = 180

    # Email report.  Remove this block (or set Server = '') to disable email.
    Smtp = @{
        Server = 'smtp.example.com'
        Port   = 587                    # default 587
        UseSsl = $true                  # STARTTLS, default $true
        From   = 'backups@example.com'
        User   = 'backups@example.com'  # leave out for an anonymous relay
        To     = @(
            'admin@example.com'
        )
    }

    # One block per backup.  Label and Out must be unique.
    #   Tool     library | list | loop
    #   Url      site, list or Loop workspace URL
    #   Out      output folder, relative to BackupBase
    #   Library  document library name            (library only)
    #   List     list name, if not in the URL     (list only, optional)
    #   Args     extra spbackup.ps1 flags, e.g. @('--raw-loop')   (optional)
    Jobs = @(
        @{
            Label   = 'Team Site - Documents'
            Tool    = 'library'
            Url     = 'https://contoso.sharepoint.com/sites/TeamSite'
            Library = 'Documents'
            Out     = 'TeamSite'
        }
        @{
            Label = 'Project Tasks (List)'
            Tool  = 'list'
            Url   = 'https://contoso.sharepoint.com/sites/Projects/Lists/Tasks/AllItems.aspx'
            Out   = 'Lists/ProjectTasks'
        }
        @{
            Label = 'Team Wiki (Loop)'
            Tool  = 'loop'
            Url   = 'https://loop.cloud.microsoft/p/<your-loop-workspace-id>'
            Out   = 'TeamWiki'
        }
    )
}
