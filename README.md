# Sync Microsoft Teams to the au2mator Help Database with PowerShell

A background PowerShell script for the **au2mator Self-Service Portal**: it reads your Microsoft 365 Teams through the Microsoft Graph API and writes them to the local au2mator help (staging) database, so the Teams services of the portal can offer current Teams in their forms.

## What it does

- Reads the Teams of your Microsoft 365 tenant through the Microsoft Graph API.
- Writes them into the table `Teams-TeamsList` of the au2mator help (staging) database and marks the entries with a status, so the portal forms show current data.
- Writes a log file of every run.

## How it works

1. Run the script regularly, for example as a scheduled task on the au2mator server.
2. It queries the Teams through the Microsoft Graph API.
3. It syncs the result into the staging database (`Read-SqlTableData` / `Write-SqlTableData`).
4. The Teams services of the portal read the Teams from this database.

## Requirements

- au2mator 5.0.8 or later for the au2mator Hook (default, `$a2m_useau2matorHook = $true`). With older versions set `$a2m_useau2matorHook = $false`; the script then reads the request data from the au2mator database.
- au2mator Self-Service Portal with the PowerShell runner configured (see *Getting Started*).
- PowerShell module: `SqlServer`.
- Access to the **Microsoft Graph API** with an app registration in Microsoft Entra ID.
- Stored credentials in the au2mator credential store (`Import-CliXml`), see the au2mator documentation on stored credentials.
- An account or app with only the permissions this task needs. Follow least privilege.

## Version history

- v 2.0 Migrated to Code Template V 2.0 (au2mator Hook, `a2m_` variables, KeyVault/Stored/Other authentication, multi-language mails), 07.12.2026
- v 2.1 Bugfixes, 07.12.2026

## FAQ

**Do I need au2mator for this?** Yes. The script fills the au2mator help database that the Teams services of the portal use.

**Where do I adapt it?** In the variables at the top of the script (log path, staging server, staging database). Do not commit real credentials.

**Where do I find more solutions like this?** In the [au2mator Showcase Gallery](https://www.au2mator.com/Microsoft-teams/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme) and in the [au2mator GitHub organization](https://github.com/au2mator).

## Getting Started

1. [Install and download au2mator Self-Service Portal](https://click.au2mator.com/au2matorInstall/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme)
2. [Configure au2mator to run PowerShell scripts](https://click.au2mator.com/StartWithPowerShell/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme)
3. Download this PowerShell script and save it to your au2mator PowerShell script path.

The au2mator Self-Service Portal starts processes in your Microsoft automation engines: [System Center Orchestrator](https://au2mator.com/scorch-automation/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme), [Azure Automation](https://au2mator.com/azure-automation-self-service/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme) and [PowerShell](https://au2mator.com/powershell-automation-self-service/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme).

## Premier Services

au2mator is happy to support you with automation. More information: [au2mator.com/premier-services](https://au2mator.com/premier-services/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme)

## Contribute

Feel free to add features and find or fix bugs. [www.au2mator.com](https://au2mator.com/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=Readme)
