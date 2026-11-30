# KVV scripts

This repository contains PowerShell and batch scripts for Windows administration, ConfigMgr/MECM reporting, application deployment, and several PowerShell Studio tools. This index describes maintained script sources throughout the repository; it is not a setup guide.

The PowerShell Studio files have different roles: `.pss` files are application startup/service code, `.ps1` files contain script logic and shared helpers, and `.psf` files define graphical forms. Form and startup files are usually components of an application, not standalone commands.

Temporary `*.TempPoint.*` snapshots, packaged/exported PowerShell Studio files (`*.Package.ps1` and `*.Export.ps1`), generated `KVV-OSDPostCheck.ps1`, compiled binaries, and build outputs are not listed.

## Active Directory and compliance

| Script | Purpose |
| --- | --- |
| [AD_OUPath_to_Registry/Aktiva_datorer_under_InaktivaOU.ps1](AD_OUPath_to_Registry/Aktiva_datorer_under_InaktivaOU.ps1) | Finds enabled computers in the inactive Windows 11 OU and moves computers with configured OU mappings back to their active OUs; logs and reports the results. |
| [AD_OUPath_to_Registry/Get-ComplianceRegPath.ps1](AD_OUPath_to_Registry/Get-ComplianceRegPath.ps1) | Checks whether the computer's OU path in Active Directory matches the OU path stored in the registry, for a ConfigMgr compliance item. |
| [AD_OUPath_to_Registry/Set-OUpathRegistry.ps1](AD_OUPath_to_Registry/Set-OUpathRegistry.ps1) | Reads the computer's OU path from Active Directory and writes it to the registry for compliance evaluation. |
| [Aktiva_Inaktiva_objekt/Inaktivera_flytta_datorer.ps1](Aktiva_Inaktiva_objekt/Inaktivera_flytta_datorer.ps1) | Disables and moves computer objects into configured inactive OUs, applying OU-specific mappings and exclusions, and produces a result report. |

## ConfigMgr and endpoint inventory

| Script | Purpose |
| --- | --- |
| [DEVELOPMENT/Get-ComputerINFOFast.ps1](DEVELOPMENT/Get-ComputerINFOFast.ps1) | Collects computer, ConfigMgr, DHCP, and Active Directory details, processes devices in parallel, and exports a location-oriented CSV. |
| [DEVELOPMENT/Get-ComputerInfoSCCM.ps1](DEVELOPMENT/Get-ComputerInfoSCCM.ps1) | Retrieves ConfigMgr computer, operating-system, and boundary-group details and exports them to CSV. |
| [DEVELOPMENT/Get_Store_Downloads.ps1](DEVELOPMENT/Get_Store_Downloads.ps1) | Finds Microsoft Store package download links and can optionally download the packages. |
| [DEVELOPMENT/Inventory_script_compliance_item.ps1](DEVELOPMENT/Inventory_script_compliance_item.ps1) | Collects computer OU and logged-on user attributes, stores inventory values in the registry, and evaluates whether required values are present. |
| [Get-InactiveComputersSCCM/Get-InactiveComputersSCCM.ps1](Get-InactiveComputersSCCM/Get-InactiveComputersSCCM.ps1) | Gets inactive computer accounts from Active Directory, enriches them with hardware and OS data from ClientHealth, and creates report output. |
| [Script-SCCMUnknownDeploymentStatus/Examples-Filter.ps1](Script-SCCMUnknownDeploymentStatus/Examples-Filter.ps1) | Shows example filters for separating devices by ConfigMgr client-check and client-activity status. |
| [Script-SCCMUnknownDeploymentStatus/Get-SCCMUnknownDeploymentStatus.ps1](Script-SCCMUnknownDeploymentStatus/Get-SCCMUnknownDeploymentStatus.ps1) | Retrieves device and client-health details for devices with an unknown status in a specified SCCM deployment; can export the results. |

## Reports and scheduled maintenance

| Script | Purpose |
| --- | --- |
| [DEVELOPMENT/Send-ClientHealthReport.ps1](DEVELOPMENT/Send-ClientHealthReport.ps1) | Queries the ClientHealth database and creates an HTML report about client/server health, disk space, boot times, and OS statistics. |
| [Script-ApplicationReport/Send-ApplicationReport.ps1](Script-ApplicationReport/Send-ApplicationReport.ps1) | Queries ConfigMgr application deployment data and sends configured per-application HTML summaries by email. |
| [Script-CleanIISlogs/Clean-IISLogs.ps1](Script-CleanIISlogs/Clean-IISLogs.ps1) | Deletes IIS log files older than the configured retention period and records the cleanup in a log. |
| [Script-DPstatus/Send-CheckDPStatus.ps1](Script-DPstatus/Send-CheckDPStatus.ps1) | Checks distribution-point availability, updates maintenance mode and DP-group membership when needed, and emails a status report. |
| [Script-DeviceInventory/Send-DeviceInventory.ps1](Script-DeviceInventory/Send-DeviceInventory.ps1) | Collects ConfigMgr device inventory, creates HTML/optional CSV output, and emails the report. |
| [Script-DeviceMaintenanceWindows/Send-MMCM_DeviceMaintenanceWindows.ps1](Script-DeviceMaintenanceWindows/Send-MMCM_DeviceMaintenanceWindows.ps1) | Reports ConfigMgr device maintenance windows in HTML and CSV, and emails the report according to its configuration. |
| [Script-ServerComplianceReport/ServerComplianceReport.ps1](Script-ServerComplianceReport/ServerComplianceReport.ps1) | Checks server software-update compliance by ConfigMgr collection and sends an HTML report for configured Patch Tuesday offsets. |
| [Script-UpdateBulletinReport/UpdateBulletinReport.ps1](Script-UpdateBulletinReport/UpdateBulletinReport.ps1) | Queries recent update bulletins, filters configured entries, and sends a summarized HTML email report. |
| [Script-WindowsUpdateDeployed/Send-WindowsUpdateDeployed.ps1](Script-WindowsUpdateDeployed/Send-WindowsUpdateDeployed.ps1) | Reports deployed Windows updates for configured software update groups and emails an HTML report. |
| [Script-WindowsUpdateStatus/Send-WindowsUpdateStatus.ps1](Script-WindowsUpdateStatus/Send-WindowsUpdateStatus.ps1) | Reports the status of configured Windows update deployments through MECM/SCCM and emails the results. |
| [Send-DeploymentSummary/Send-DeploymentSummary.ps1](Send-DeploymentSummary/Send-DeploymentSummary.ps1) | Sends configured per-application SCCM software-installation summaries as HTML email reports. |

## Outlook signature backup

| Script | Purpose |
| --- | --- |
| [DEVELOPMENT/OutlookSignBackup.bat](DEVELOPMENT/OutlookSignBackup.bat) | Batch-based Outlook signature backup/restore utility that compares local and backup files, copies the newer version, and logs actions. |
| [DEVELOPMENT/OutlookSignatureBackupRestore.ps1](DEVELOPMENT/OutlookSignatureBackupRestore.ps1) | Backs up or restores the current user's Outlook signatures, compares timestamps, rotates logs, and supports a dry run. |
| [DEVELOPMENT/Remove-ScheduleTask.ps1](DEVELOPMENT/Remove-ScheduleTask.ps1) | Removes the scheduled task used by the Outlook signature backup workflow, if it exists. |
| [DEVELOPMENT/WorkProjects/BackupRestore-OutlookSignatureFiles.ps1](DEVELOPMENT/WorkProjects/BackupRestore-OutlookSignatureFiles.ps1) | Work-project version of the Outlook signature backup/restore script, with configurable source and backup paths. |
| [DEVELOPMENT/WorkProjects/Create-ScriptFileAndScheduleTask.ps1](DEVELOPMENT/WorkProjects/Create-ScriptFileAndScheduleTask.ps1) | Creates the Outlook signature backup script and registers scheduled-task triggers for the user session. |

## PowerShell Studio applications

These are source components of graphical applications or a Windows service, rather than independent command-line utilities.

| Script/component | Purpose |
| --- | --- |
| [DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroup.ps1](DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroup.ps1) | Tracks membership changes for specified Active Directory groups, saves inventories/history, creates HTML reports, and supports test mode. |
| [DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroupBackup.ps1](DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroupBackup.ps1) | Captures a single Active Directory group's membership and creates inventory/change-history and HTML report files. |
| [DEVELOPMENT/KVV-DisableComputer/Globals.ps1](DEVELOPMENT/KVV-DisableComputer/Globals.ps1) | Shared functions and global helpers for the DisableComputer application, including Active Directory and form-control support. |
| [DEVELOPMENT/KVV-DisableComputer/MainForm.psf](DEVELOPMENT/KVV-DisableComputer/MainForm.psf) | PowerShell Studio graphical form definition for the DisableComputer application. |
| [DEVELOPMENT/KVV-DisableComputer/Startup.pss](DEVELOPMENT/KVV-DisableComputer/Startup.pss) | PowerShell Studio application startup entry point for DisableComputer. |
| [DEVELOPMENT/KVV-Driftstorning/Globals.ps1](DEVELOPMENT/KVV-Driftstorning/Globals.ps1) | Shared functions and registry helpers for the Driftstorning application. |
| [DEVELOPMENT/KVV-Driftstorning/MainForm.psf](DEVELOPMENT/KVV-Driftstorning/MainForm.psf) | PowerShell Studio graphical form definition for the Driftstorning application. |
| [DEVELOPMENT/KVV-Driftstorning/Startup.pss](DEVELOPMENT/KVV-Driftstorning/Startup.pss) | PowerShell Studio application startup entry point for Driftstorning. |
| [DEVELOPMENT/KVV-IncidentInfoService/IncidentInfoService/Startup.pss](DEVELOPMENT/KVV-IncidentInfoService/IncidentInfoService/Startup.pss) | Startup and service lifecycle code for IncidentInfoService, including start, stop, pause, and continue handlers. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/Create-LADMaccount.ps1](DEVELOPMENT/KVV-RunAsLocalAdmin/Create-LADMaccount.ps1) | Installs or uninstalls the local administrator account used by the RunAsLocalAdmin application and logs the operations. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/Globals.ps1](DEVELOPMENT/KVV-RunAsLocalAdmin/Globals.ps1) | Shared helper for locating the RunAsLocalAdmin application files. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/MainForm.psf](DEVELOPMENT/KVV-RunAsLocalAdmin/MainForm.psf) | PowerShell Studio graphical form definition for the RunAsLocalAdmin application. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/Startup.pss](DEVELOPMENT/KVV-RunAsLocalAdmin/Startup.pss) | PowerShell Studio application startup entry point for RunAsLocalAdmin. |
| [KVV-OSDPostCheck/KVV-OSDPostCheck.psf](KVV-OSDPostCheck/KVV-OSDPostCheck.psf) | PowerShell Studio form and logic for post-deployment checks, including TPM, certificate, Secure Boot, and application checks. |

## Network and application deployment

| Script | Purpose |
| --- | --- |
| [Script-CheckPointScript/CheckpointNetid.ps1](Script-CheckPointScript/CheckpointNetid.ps1) | Automates Check Point VPN/Net iD connection checks and actions, with logging, timing controls, and protection against concurrent runs. |
| [TPS/Depoly-tps.ps1](TPS/Depoly-tps.ps1) | Deploys TPS files to the local program folder, backing up existing files before copying the new files. |
| [TPS/Run-TPS.ps1](TPS/Run-TPS.ps1) | Deploys TPS files from a network share, with backup/rollback, cleanup, progress reporting, logging, and desktop shortcut creation. |
