# KVV-skript

Det här repositoriet innehåller PowerShell- och batchskript för Windows-administration, ConfigMgr/MECM-rapportering, programdistribution och flera PowerShell Studio-verktyg. Indexet beskriver underhållna skriptkällor i hela repot och är inte en installationsguide.

PowerShell Studio-filerna har olika roller: `.pss` innehåller programstart och tjänstekod, `.ps1` innehåller skriptlogik och delade hjälpfunktioner och `.psf` definierar grafiska formulär. Formulär- och startfiler är vanligtvis delar av ett program, inte fristående kommandon.

Tillfälliga `*.TempPoint.*`-ögonblicksbilder, paketerade/exporterade PowerShell Studio-filer (`*.Package.ps1` och `*.Export.ps1`), den genererade filen `KVV-OSDPostCheck.ps1`, kompilerade binärer och byggutdata listas inte.

## Active Directory och compliance

| Skript | Syfte |
| --- | --- |
| [AD_OUPath_to_Registry/Aktiva_datorer_under_InaktivaOU.ps1](AD_OUPath_to_Registry/Aktiva_datorer_under_InaktivaOU.ps1) | Hittar aktiverade datorer i den inaktiva Windows 11-OU:n och flyttar datorer med konfigurerade OU-mappningar tillbaka till sina aktiva OU:er; loggar och rapporterar resultatet. |
| [AD_OUPath_to_Registry/Get-ComplianceRegPath.ps1](AD_OUPath_to_Registry/Get-ComplianceRegPath.ps1) | Kontrollerar om datorns OU-sökväg i Active Directory stämmer med OU-sökvägen i registret, för ett ConfigMgr-complianceobjekt. |
| [AD_OUPath_to_Registry/Set-OUpathRegistry.ps1](AD_OUPath_to_Registry/Set-OUpathRegistry.ps1) | Läser datorns OU-sökväg från Active Directory och skriver den till registret för compliancekontroll. |
| [Aktiva_Inaktiva_objekt/Inaktivera_flytta_datorer.ps1](Aktiva_Inaktiva_objekt/Inaktivera_flytta_datorer.ps1) | Inaktiverar och flyttar datorobjekt till konfigurerade inaktiva OU:er, tillämpar OU-specifika mappningar och undantag samt skapar en resultatrapport. |

## ConfigMgr och klientinventering

| Skript | Syfte |
| --- | --- |
| [DEVELOPMENT/Get-ComputerINFOFast.ps1](DEVELOPMENT/Get-ComputerINFOFast.ps1) | Samlar in dator-, ConfigMgr-, DHCP- och Active Directory-information, bearbetar datorer parallellt och exporterar en platsorienterad CSV-fil. |
| [DEVELOPMENT/Get-ComputerInfoSCCM.ps1](DEVELOPMENT/Get-ComputerInfoSCCM.ps1) | Hämtar dator-, operativsystems- och boundary group-information från ConfigMgr och exporterar den till CSV. |
| [DEVELOPMENT/Get_Store_Downloads.ps1](DEVELOPMENT/Get_Store_Downloads.ps1) | Hämtar nedladdningslänkar till Microsoft Store-paket och kan även ladda ned paketen. |
| [DEVELOPMENT/Inventory_script_compliance_item.ps1](DEVELOPMENT/Inventory_script_compliance_item.ps1) | Samlar in datorns OU och den inloggade användarens attribut, lagrar inventeringsvärden i registret och kontrollerar att obligatoriska värden finns. |
| [Get-InactiveComputersSCCM/Get-InactiveComputersSCCM.ps1](Get-InactiveComputersSCCM/Get-InactiveComputersSCCM.ps1) | Hämtar inaktiva datorobjekt från Active Directory, kompletterar dem med maskinvaru- och OS-data från ClientHealth och skapar rapportutdata. |
| [Script-SCCMUnknownDeploymentStatus/Examples-Filter.ps1](Script-SCCMUnknownDeploymentStatus/Examples-Filter.ps1) | Visar exempel på filtrering av enheter efter ConfigMgr-klientkontroll och klientaktivitetsstatus. |
| [Script-SCCMUnknownDeploymentStatus/Get-SCCMUnknownDeploymentStatus.ps1](Script-SCCMUnknownDeploymentStatus/Get-SCCMUnknownDeploymentStatus.ps1) | Hämtar enhets- och klienthälsodata för enheter med okänd status i en angiven SCCM-distribution; resultatet kan exporteras. |

## Rapporter och schemalagt underhåll

| Skript | Syfte |
| --- | --- |
| [DEVELOPMENT/Send-ClientHealthReport.ps1](DEVELOPMENT/Send-ClientHealthReport.ps1) | Frågar ClientHealth-databasen och skapar en HTML-rapport om klient-/serverhälsa, diskutrymme, senaste start och OS-statistik. |
| [Script-ApplicationReport/Send-ApplicationReport.ps1](Script-ApplicationReport/Send-ApplicationReport.ps1) | Hämtar ConfigMgr-data om programdistributioner och skickar konfigurerade HTML-sammanfattningar per program via e-post. |
| [Script-CleanIISlogs/Clean-IISLogs.ps1](Script-CleanIISlogs/Clean-IISLogs.ps1) | Tar bort IIS-loggfiler som är äldre än den konfigurerade lagringstiden och loggar rensningen. |
| [Script-DPstatus/Send-CheckDPStatus.ps1](Script-DPstatus/Send-CheckDPStatus.ps1) | Kontrollerar distributionspunkters tillgänglighet, uppdaterar underhållsläge och DP-grupptillhörighet vid behov och skickar en statusrapport via e-post. |
| [Script-DeviceInventory/Send-DeviceInventory.ps1](Script-DeviceInventory/Send-DeviceInventory.ps1) | Samlar in enhetsinventering från ConfigMgr, skapar HTML-/valfri CSV-utdata och skickar rapporten via e-post. |
| [Script-DeviceMaintenanceWindows/Send-MMCM_DeviceMaintenanceWindows.ps1](Script-DeviceMaintenanceWindows/Send-MMCM_DeviceMaintenanceWindows.ps1) | Rapporterar ConfigMgr-enheters underhållsfönster i HTML och CSV och skickar rapporten enligt konfigurationen. |
| [Script-ServerComplianceReport/ServerComplianceReport.ps1](Script-ServerComplianceReport/ServerComplianceReport.ps1) | Kontrollerar servernas uppdateringsstatus per ConfigMgr-samling och skickar en HTML-rapport för konfigurerade förskjutningar från Patch Tuesday. |
| [Script-UpdateBulletinReport/UpdateBulletinReport.ps1](Script-UpdateBulletinReport/UpdateBulletinReport.ps1) | Hämtar aktuella uppdateringsbulletiner, filtrerar konfigurerade poster och skickar en sammanfattande HTML-rapport via e-post. |
| [Script-WindowsUpdateDeployed/Send-WindowsUpdateDeployed.ps1](Script-WindowsUpdateDeployed/Send-WindowsUpdateDeployed.ps1) | Rapporterar distribuerade Windows-uppdateringar för konfigurerade software update groups och skickar en HTML-rapport via e-post. |
| [Script-WindowsUpdateStatus/Send-WindowsUpdateStatus.ps1](Script-WindowsUpdateStatus/Send-WindowsUpdateStatus.ps1) | Rapporterar status för konfigurerade Windows-uppdateringsdistributioner via MECM/SCCM och skickar resultatet via e-post. |
| [Send-DeploymentSummary/Send-DeploymentSummary.ps1](Send-DeploymentSummary/Send-DeploymentSummary.ps1) | Skickar konfigurerade SCCM-sammanfattningar av programinstallationer som HTML-rapporter via e-post. |

## Säkerhetskopiering av Outlook-signaturer

| Skript | Syfte |
| --- | --- |
| [DEVELOPMENT/OutlookSignBackup.bat](DEVELOPMENT/OutlookSignBackup.bat) | Batchverktyg för säkerhetskopiering/återställning av Outlook-signaturer som jämför lokala filer med säkerhetskopian, kopierar den nyare versionen och loggar åtgärder. |
| [DEVELOPMENT/OutlookSignatureBackupRestore.ps1](DEVELOPMENT/OutlookSignatureBackupRestore.ps1) | Säkerhetskopierar eller återställer den aktuella användarens Outlook-signaturer, jämför tidsstämplar, roterar loggar och stöder en torrkörning. |
| [DEVELOPMENT/Remove-ScheduleTask.ps1](DEVELOPMENT/Remove-ScheduleTask.ps1) | Tar bort den schemalagda aktivitet som används av arbetsflödet för Outlook-signaturer, om den finns. |
| [DEVELOPMENT/WorkProjects/BackupRestore-OutlookSignatureFiles.ps1](DEVELOPMENT/WorkProjects/BackupRestore-OutlookSignatureFiles.ps1) | Arbetsprojektversion av skriptet för säkerhetskopiering/återställning av Outlook-signaturer, med konfigurerbara käll- och säkerhetskopieringssökvägar. |
| [DEVELOPMENT/WorkProjects/Create-ScriptFileAndScheduleTask.ps1](DEVELOPMENT/WorkProjects/Create-ScriptFileAndScheduleTask.ps1) | Skapar skriptet för säkerhetskopiering av Outlook-signaturer och registrerar schemalagda aktivitetstriggers för användarsessionen. |

## PowerShell Studio-program

Dessa filer är källkomponenter för grafiska program eller en Windows-tjänst, inte fristående kommandoradsverktyg.

| Skript/komponent | Syfte |
| --- | --- |
| [DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroup.ps1](DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroup.ps1) | Följer medlemskapsändringar i angivna Active Directory-grupper, sparar inventering/historik, skapar HTML-rapporter och stöder testläge. |
| [DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroupBackup.ps1](DEVELOPMENT/KVV-ADGroupMonitoring/Monitor-ADgroupBackup.ps1) | Sparar medlemskapet i en Active Directory-grupp och skapar filer med inventering, ändringshistorik och HTML-rapport. |
| [DEVELOPMENT/KVV-DisableComputer/Globals.ps1](DEVELOPMENT/KVV-DisableComputer/Globals.ps1) | Delade funktioner och globala hjälpfunktioner för DisableComputer-programmet, inklusive stöd för Active Directory och formulärkontroller. |
| [DEVELOPMENT/KVV-DisableComputer/MainForm.psf](DEVELOPMENT/KVV-DisableComputer/MainForm.psf) | Definition av det grafiska PowerShell Studio-formuläret för DisableComputer-programmet. |
| [DEVELOPMENT/KVV-DisableComputer/Startup.pss](DEVELOPMENT/KVV-DisableComputer/Startup.pss) | Startkod för PowerShell Studio-programmet DisableComputer. |
| [DEVELOPMENT/KVV-Driftstorning/Globals.ps1](DEVELOPMENT/KVV-Driftstorning/Globals.ps1) | Delade funktioner och registerhjälpfunktioner för programmet Driftstorning. |
| [DEVELOPMENT/KVV-Driftstorning/MainForm.psf](DEVELOPMENT/KVV-Driftstorning/MainForm.psf) | Definition av det grafiska PowerShell Studio-formuläret för programmet Driftstorning. |
| [DEVELOPMENT/KVV-Driftstorning/Startup.pss](DEVELOPMENT/KVV-Driftstorning/Startup.pss) | Startkod för PowerShell Studio-programmet Driftstorning. |
| [DEVELOPMENT/KVV-IncidentInfoService/IncidentInfoService/Startup.pss](DEVELOPMENT/KVV-IncidentInfoService/IncidentInfoService/Startup.pss) | Start- och tjänstelivscykelkod för IncidentInfoService, inklusive hantering av start, stopp, paus och fortsättning. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/Create-LADMaccount.ps1](DEVELOPMENT/KVV-RunAsLocalAdmin/Create-LADMaccount.ps1) | Installerar eller avinstallerar det lokala administratörskonto som används av RunAsLocalAdmin-programmet och loggar åtgärderna. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/Globals.ps1](DEVELOPMENT/KVV-RunAsLocalAdmin/Globals.ps1) | Delad hjälpfunktion för att hitta RunAsLocalAdmin-programmets filer. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/MainForm.psf](DEVELOPMENT/KVV-RunAsLocalAdmin/MainForm.psf) | Definition av det grafiska PowerShell Studio-formuläret för RunAsLocalAdmin-programmet. |
| [DEVELOPMENT/KVV-RunAsLocalAdmin/Startup.pss](DEVELOPMENT/KVV-RunAsLocalAdmin/Startup.pss) | Startkod för PowerShell Studio-programmet RunAsLocalAdmin. |
| [KVV-OSDPostCheck/KVV-OSDPostCheck.psf](KVV-OSDPostCheck/KVV-OSDPostCheck.psf) | PowerShell Studio-formulär och logik för kontroller efter distribution, bland annat TPM, certifikat, Secure Boot och program. |

## Nätverk och programdistribution

| Skript | Syfte |
| --- | --- |
| [Script-CheckPointScript/CheckpointNetid.ps1](Script-CheckPointScript/CheckpointNetid.ps1) | Automatiserar Check Point VPN-/Net iD-anslutningskontroller och åtgärder, med loggning, tidsgränser och skydd mot samtidiga körningar. |
| [TPS/Depoly-tps.ps1](TPS/Depoly-tps.ps1) | Distribuerar TPS-filer till den lokala programkatalogen och säkerhetskopierar befintliga filer innan de nya kopieras. |
| [TPS/Run-TPS.ps1](TPS/Run-TPS.ps1) | Distribuerar TPS-filer från en nätverksresurs med säkerhetskopiering/återställning, rensning, förloppsvisning, loggning och skapande av genväg på skrivbordet. |
