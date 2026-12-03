<#
.SYNOPSIS
    Queries recent update bulletins and sends a static HTML email report.

.REQUIREMENTS
    Install-Module dbatools -Scope CurrentUser
    Install-Module Send-MailKitMessage -Scope CurrentUser

    The scheduled-task account needs access to the modules, configuration file,
    log directory, SQL database and update view, SMTP server, and temp directory.
#>

[CmdletBinding()]
param(
    [string]$ConfigPath = "D:\Scripts\UpdateBulletinReport\UpdateBulletinReport.config.xml",
    [switch]$KeepHtmlFile
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# This path is used until the optional XML setting is loaded.
$LogPath = "D:\Scripts\UpdateBulletinReport\LogFiles\UpdateBulletinReport.log"

function Initialize-LogDirectory {
    $directory = Split-Path -Path $LogPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($directory)) {
        New-Item -Path $directory -ItemType Directory -Force -ErrorAction Stop | Out-Null
    }
}

function Write-Log {
    param(
        [Parameter(Mandatory)]
        [string]$Message,

        [ValidateSet("INFO", "WARNING", "ERROR", "DEBUG")]
        [string]$Level = "INFO"
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss.fff"
    $logLine = "$timestamp [$Level] $Message"

    try {
        Write-Host $logLine
    }
    catch {
        # Console output is optional for scheduled execution.
    }

    try {
        Initialize-LogDirectory
        Add-Content -LiteralPath $LogPath -Value $logLine -Encoding UTF8 -ErrorAction Stop
    }
    catch {
        throw "Cannot write log '$LogPath': $($_.Exception.Message)"
    }
}

function Get-ConfigValue {
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Xml,
        [Parameter(Mandatory)]
        [string]$XPath,
        [switch]$Required
    )

    $node = $Xml.SelectSingleNode($XPath)
    if ($null -eq $node) {
        if ($Required) {
            throw "Required configuration value is missing: $XPath"
        }
        return ""
    }

    $value = ([string]$node.InnerText).Trim()
    if ($Required -and [string]::IsNullOrWhiteSpace($value)) {
        throw "Required configuration value is empty: $XPath"
    }
    return $value
}

function ConvertTo-HtmlEncodedText {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        return ""
    }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function ConvertTo-EmailSafeLineBreaks {
    param([AllowNull()][object]$Value)

    $encodedText = ConvertTo-HtmlEncodedText -Value $Value
    return $encodedText -replace "(`r`n|`n|`r)", "<br />"
}

function Matches-Pattern {
    param(
        [AllowNull()][string]$Text,
        [Parameter(Mandatory)][string]$Pattern
    )

    if ([string]::IsNullOrWhiteSpace($Text) -or [string]::IsNullOrWhiteSpace($Pattern)) {
        return $false
    }
    return $Text.IndexOf($Pattern, [System.StringComparison]::OrdinalIgnoreCase) -ge 0
}

function Get-SeverityInfo {
    param([AllowNull()][object]$Severity)

    $severityText = if ($null -eq $Severity) { "" } else { ([string]$Severity).Trim().ToLowerInvariant() }

    switch ($severityText) {
        { $_ -in @("10", "critical") } {
            return @{
                Name = "Critical"
                Cvss = "9.0 - 10.0"
                Description = "Allows remote code execution or system takeover without user interaction. Fixes should be applied immediately."
                CellStyle = "background-color:#fa8072;color:#000000;font-weight:bold;"
            }
        }
        { $_ -in @("8", "important") } {
            return @{
                Name = "Important"
                Cvss = "7.0 - 8.9"
                Description = "Compromises data confidentiality, integrity, or user privileges. Fixes should be applied quickly."
                CellStyle = "background-color:#ffa500;color:#000000;font-weight:bold;"
            }
        }
        { $_ -in @("6", "moderate") } {
            return @{
                Name = "Moderate"
                Cvss = "4.0 - 6.9"
                Description = "Impacts non-default configurations or authentication requirements."
                CellStyle = "background-color:#fffacd;color:#000000;"
            }
        }
        { $_ -in @("2", "low") } {
            return @{
                Name = "Low"
                Cvss = "0.1 - 3.9"
                Description = "Minor component or characteristic adjustments with minimal security impact."
                CellStyle = "background-color:#90ee90;color:#000000;"
            }
        }
        "0" {
            return @{
                Name = "Unspecified"
                Cvss = ""
                Description = "No severity classification was provided."
                CellStyle = "background-color:#ffffff;color:#000000;"
            }
        }
        default {
            return @{
                Name = "Unspecified"
                Cvss = ""
                Description = "No severity classification was provided. Database value: $severityText"
                CellStyle = "background-color:#ffffff;color:#000000;"
            }
        }
    }
}

function ConvertTo-InfoUrlLink {
    param([AllowNull()][object]$Url)

    if ($null -eq $Url -or [string]::IsNullOrWhiteSpace([string]$Url)) {
        return "<span style='color:#666666;'>No link available</span>"
    }
    try {
        $uri = [System.Uri]([string]$Url)
        if ($uri.Scheme -notin @("http", "https")) {
            throw "Only HTTP and HTTPS links are permitted."
        }
        $encodedUrl = [System.Net.WebUtility]::HtmlEncode($uri.AbsoluteUri)
        return "<a href=""$encodedUrl"" style=""color:#0563C1;text-decoration:underline;"">Open article</a>"
    }
    catch {
        return "<span style='color:#b00020;'>Invalid URL</span>"
    }
}

function ConvertTo-LogoHtml {
    param(
        [AllowNull()][string]$LogoValue,
        [string]$DefaultMimeType = "image/png"
    )

    if ([string]::IsNullOrWhiteSpace($LogoValue)) {
        Write-Log "No logo configured." "WARNING"
        return ""
    }

    $LogoValue = $LogoValue.Trim()
    if ($LogoValue -match '^data:image/[^;]+;base64,') {
        $parts = $LogoValue -split ",", 2
        $mimeHeader = $parts[0].Trim()
        $base64Content = $parts[1] -replace "\s", ""
        if ([string]::IsNullOrWhiteSpace($base64Content)) {
            Write-Log "Logo Base64 content is empty." "WARNING"
            return ""
        }
        $dataUri = "$mimeHeader,$base64Content"
        return @"
<p style="margin:0 0 15px 0;">
    <img src="$dataUri" alt="Logo" width="200" style="display:block;width:200px;max-width:100%;height:auto;border:0;" />
</p>
"@
    }

    $base64Content = $LogoValue -replace "\s", ""
    if ($base64Content -match "^[A-Za-z0-9+/]*={0,2}$" -and ($base64Content.Length % 4 -eq 0)) {
        $dataUri = "data:$DefaultMimeType;base64,$base64Content"
        return @"
<p style="margin:0 0 15px 0;">
    <img src="$dataUri" alt="Logo" width="200" style="display:block;width:200px;max-width:100%;height:auto;border:0;" />
</p>
"@
    }

    try {
        $logoUri = [System.Uri]$LogoValue
        if ($logoUri.Scheme -in @("http", "https")) {
            $encodedLogoUrl = [System.Net.WebUtility]::HtmlEncode($logoUri.AbsoluteUri)
            return @"
<p style="margin:0 0 15px 0;">
    <img src="$encodedLogoUrl" alt="Logo" width="200" style="display:block;width:200px;max-width:100%;height:auto;border:0;" />
</p>
"@
        }
    }
    catch {
        # Handled below.
    }

    Write-Log "Configured logo is not valid Base64 or HTTP/HTTPS." "WARNING"
    return ""
}

try {
    Initialize-LogDirectory
    Write-Log "============================================================"
    Write-Log "Update Bulletin Report started."
    Write-Log "Computer: $env:COMPUTERNAME"
    Write-Log "User: $env:USERDOMAIN\$env:USERNAME"
    Write-Log "Windows identity: $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)"
    Write-Log "Script path: $PSCommandPath"
    Write-Log "Configuration path: $ConfigPath"
    Write-Log "PowerShell version: $($PSVersionTable.PSVersion)"

    if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
        throw "Configuration file not found: $ConfigPath"
    }

    [xml]$configXml = Get-Content -LiteralPath $ConfigPath -Raw -ErrorAction Stop
    Write-Log "XML configuration loaded successfully."

    $SqlInstance = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Database/SqlInstance" -Required
    $Database = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Database/DatabaseName" -Required
    $SmtpServer = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Email/SmtpServer" -Required
    $SmtpPortText = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Email/SmtpPort" -Required
    $From = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Email/From" -Required
    $SubjectBase = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Email/Subject" -Required
    $HtmlLogo = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Email/HtmlLogo"
    $LogoMimeType = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Email/HtmlLogoMimeType"
    if ([string]::IsNullOrWhiteSpace($LogoMimeType)) {
        $LogoMimeType = "image/png"
    }

    $configuredLogPath = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Logging/LogPath"
    if (-not [string]::IsNullOrWhiteSpace($configuredLogPath)) {
        $LogPath = $configuredLogPath
    }

    $DaysBackText = Get-ConfigValue -Xml $configXml -XPath "/Configuration/Query/DaysBack" -Required
    $To = @(
        foreach ($recipientNode in $configXml.SelectNodes("/Configuration/Email/To/Recipient")) {
            $recipient = ([string]$recipientNode.InnerText).Trim()
            if (-not [string]::IsNullOrWhiteSpace($recipient)) { $recipient }
        }
    )
    if ($To.Count -eq 0) {
        throw "No email recipients are configured."
    }

    try {
        $SmtpPort = [int]$SmtpPortText
        $DaysBack = [int]$DaysBackText
    }
    catch {
        throw "SMTP port or DaysBack is not numeric: $($_.Exception.Message)"
    }
    if ($SmtpPort -lt 1 -or $SmtpPort -gt 65535) {
        throw "SMTP port must be between 1 and 65535."
    }
    if ($DaysBack -lt 1) {
        throw "DaysBack must be greater than zero."
    }

    $ExcludeTitlePatterns = @(
        foreach ($node in $configXml.SelectNodes("/Configuration/Query/ExcludeTitleContains/Pattern")) {
            $value = ([string]$node.InnerText).Trim()
            if (-not [string]::IsNullOrWhiteSpace($value)) { $value }
        }
    )
    $ExcludeDescriptionPatterns = @(
        foreach ($node in $configXml.SelectNodes("/Configuration/Query/ExcludeDescriptionContains/Pattern")) {
            $value = ([string]$node.InnerText).Trim()
            if (-not [string]::IsNullOrWhiteSpace($value)) { $value }
        }
    )

    $ReportEndDate = Get-Date
    $ReportStartDate = $ReportEndDate.AddDays(-$DaysBack)
    $Subject = "{0} - {1} to {2}" -f $SubjectBase,
        $ReportStartDate.ToString("yyyy-MM-dd"), $ReportEndDate.ToString("yyyy-MM-dd")

    Write-Log "Log path: $LogPath"
    Write-Log "SQL instance: $SqlInstance"
    Write-Log "Database: $Database"
    Write-Log "SMTP server: $SmtpServer"
    Write-Log "SMTP port: $SmtpPort"
    Write-Log "Recipient count: $($To.Count)"
    Write-Log "DaysBack: $DaysBack"
    Write-Log "Title exclusion count: $($ExcludeTitlePatterns.Count)"
    Write-Log "Description exclusion count: $($ExcludeDescriptionPatterns.Count)"
    Write-Log "Email subject: $Subject"

    $requiredModules = @("dbatools", "Send-MailKitMessage")
    Write-Log "Checking required PowerShell modules."
    Write-Log "PowerShell home: $PSHome"
    Write-Log "PowerShell edition: $($PSVersionTable.PSEdition)"
    Write-Log "PSModulePath: $env:PSModulePath"

    foreach ($moduleName in $requiredModules) {
        Write-Log "Starting check for module '$moduleName'."
        try {
            $availableModules = @(Get-Module -ListAvailable -Name $moduleName -ErrorAction Stop)
            if ($availableModules.Count -eq 0) {
                throw "Required module '$moduleName' is not available to '$env:USERDOMAIN\$env:USERNAME'. Install it for the scheduled-task account or in a shared module path."
            }
            $selectedModule = $availableModules | Sort-Object Version -Descending | Select-Object -First 1
            Write-Log "Module '$moduleName' found. Version: $($selectedModule.Version); path: $($selectedModule.Path)"
            Import-Module -Name $selectedModule.Path -Global -Force -ErrorAction Stop
            Write-Log "Module '$moduleName' imported successfully."
        }
        catch {
            Write-Log "Module '$moduleName' failed: $($_.Exception.ToString())" "ERROR"
            throw
        }
    }
    Write-Log "All required PowerShell modules are available."

    $query = @"
SELECT
    ui.DatePosted,
    ui.ArticleID,
    ui.Severity,
    ui.Title,
    ui.Description,
    ui.InfoURL
FROM v_UpdateInfo AS ui
WHERE ui.IsExpired = 0
  AND ui.IsSuperseded = 0
  AND ui.DatePosted >= DATEADD(DAY, -$DaysBack, GETDATE())
ORDER BY ui.DatePosted DESC;
"@

    try {
        Set-DbatoolsInsecureConnection -SessionOnly

        try {
            Write-Log "Checking SQL connection and identity."
            $diagnosticQuery = @'
SELECT
    @@SERVERNAME AS ServerName,
    DB_NAME() AS DatabaseName,
    ORIGINAL_LOGIN() AS OriginalLogin,
    SUSER_SNAME() AS CurrentLogin,
    USER_NAME() AS DatabaseUser,
    CONNECTIONPROPERTY('auth_scheme') AS AuthScheme,
    HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'CONNECT') AS CanConnect;
'@
            $diagnostics = Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database `
                -Query $diagnosticQuery -EnableException
            Write-Log "SQL server: $($diagnostics.ServerName); database: $($diagnostics.DatabaseName)"
            Write-Log "Original login: $($diagnostics.OriginalLogin); current login: $($diagnostics.CurrentLogin); database user: $($diagnostics.DatabaseUser)"
            Write-Log "Authentication: $($diagnostics.AuthScheme); CONNECT permission: $($diagnostics.CanConnect)"
        }
        catch {
            Write-Log "SQL connection or identity check failed: $($_.Exception.ToString())" "ERROR"
            throw
        }

        try {
            Write-Log "Checking access to the SCCM database update view."
            $viewCheckQuery = @'
SELECT TOP (0) DatePosted, ArticleID, Severity, Title, Description, InfoURL
FROM v_UpdateInfo
WHERE IsExpired = 0 AND IsSuperseded = 0;
'@
            Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database `
                -Query $viewCheckQuery -EnableException | Out-Null
            Write-Log "SCCM database update view access succeeded."
        }
        catch {
            Write-Log "SCCM database update view access failed: $($_.Exception.ToString())" "ERROR"
            throw
        }

        Write-Log "Starting database query."
        $queryStart = Get-Date
        $results = @(Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database -Query $query -EnableException)
        $queryDuration = (Get-Date) - $queryStart
        Write-Log "Database query completed."
        Write-Log "Raw result count: $($results.Count)"
        Write-Log "Query duration: $($queryDuration.TotalSeconds.ToString('0.00')) seconds"
    }
    catch {
        Write-Log "Database query or access check failed: $($_.Exception.ToString())" "ERROR"
        throw
    }

    Write-Log "Starting title and description exclusion evaluation."
    $filteredResults = @()
    $excludedCount = 0
    $includedCount = 0
    foreach ($result in $results) {
        $matchedPatterns = @()
        $articleId = if ($null -eq $result.ArticleID) { "" } else { [string]$result.ArticleID }
        $title = if ($null -eq $result.Title) { "" } else { [string]$result.Title }
        $description = if ($null -eq $result.Description) { "" } else { [string]$result.Description }

        foreach ($pattern in $ExcludeTitlePatterns) {
            if (Matches-Pattern -Text $title -Pattern $pattern) {
                $matchedPatterns += "TITLE:'$pattern'"
            }
        }
        foreach ($pattern in $ExcludeDescriptionPatterns) {
            if (Matches-Pattern -Text $description -Pattern $pattern) {
                $matchedPatterns += "DESCRIPTION:'$pattern'"
            }
        }
        if ($matchedPatterns.Count -gt 0) {
            $excludedCount++
            Write-Log "EXCLUDED ArticleID=$articleId`nMatched=$($matchedPatterns -join '; ')`nTitle=$title"
        }
        else {
            $filteredResults += $result
            $includedCount++
            Write-Log "KEPT ArticleID=$articleId"
        }
    }
    Write-Log "Exclusion evaluation completed."
    Write-Log "Included count: $includedCount"
    Write-Log "Excluded count: $excludedCount"

    Write-Log "Starting HTML generation."
    $reportDate = Get-Date -Format "yyyy-MM-dd HH:mm"
    $htmlFilePath = Join-Path -Path $env:TEMP -ChildPath "RecentUpdates_$(Get-Date -Format 'yyyyMMdd_HHmmss').html"
    $logoHtml = ConvertTo-LogoHtml -LogoValue $HtmlLogo -DefaultMimeType $LogoMimeType
    $tableRows = [System.Text.StringBuilder]::new()

    if ($filteredResults.Count -gt 0) {
        foreach ($result in $filteredResults) {
            $datePosted = if ($null -ne $result.DatePosted) {
                ([datetime]$result.DatePosted).ToString("yyyy-MM-dd HH:mm")
            }
            else { "" }

            $severityInfo = Get-SeverityInfo -Severity $result.Severity
            $cellStyle = $severityInfo.CellStyle
            $datePostedHtml = ConvertTo-HtmlEncodedText -Value $datePosted
            $articleIdHtml = ConvertTo-HtmlEncodedText -Value $result.ArticleID
            $severityNameHtml = ConvertTo-HtmlEncodedText -Value $severityInfo.Name
            $severityCvssHtml = ConvertTo-HtmlEncodedText -Value $severityInfo.Cvss
            $severityDescriptionHtml = ConvertTo-HtmlEncodedText -Value $severityInfo.Description
            $titleHtml = ConvertTo-HtmlEncodedText -Value $result.Title
            $descriptionHtml = ConvertTo-EmailSafeLineBreaks -Value $result.Description
            $infoUrlHtml = ConvertTo-InfoUrlLink -Url $result.InfoURL

            [void]$tableRows.AppendLine(@"
<tr>
    <td style="border:1px solid #d9d9d9;padding:8px;vertical-align:top;white-space:nowrap;$cellStyle">$datePostedHtml</td>
    <td style="border:1px solid #d9d9d9;padding:8px;vertical-align:top;$cellStyle">$articleIdHtml</td>
    <td style="border:1px solid #d9d9d9;padding:8px;vertical-align:top;$cellStyle">
        <strong>$severityNameHtml</strong><br />
        <span style="font-size:11px;">CVSS: $severityCvssHtml</span><br />
        <span style="font-size:11px;font-weight:normal;">$severityDescriptionHtml</span>
    </td>
    <td style="border:1px solid #d9d9d9;padding:8px;vertical-align:top;$cellStyle">$titleHtml</td>
    <td style="border:1px solid #d9d9d9;padding:8px;vertical-align:top;$cellStyle">$descriptionHtml</td>
    <td style="border:1px solid #d9d9d9;padding:8px;vertical-align:top;white-space:nowrap;$cellStyle">$infoUrlHtml</td>
</tr>
"@)
        }
        $tableHtml = @"
<table role="presentation" cellspacing="0" cellpadding="0" border="0" style="border-collapse:collapse;width:100%;font-family:Arial,Helvetica,sans-serif;font-size:12px;color:#222222;">
    <thead>
        <tr style="background-color:#1f4e78;color:#ffffff;">
            <th style="border:1px solid #d9d9d9;padding:8px;text-align:left;">Date posted</th>
            <th style="border:1px solid #d9d9d9;padding:8px;text-align:left;">Article ID</th>
            <th style="border:1px solid #d9d9d9;padding:8px;text-align:left;">Severity</th>
            <th style="border:1px solid #d9d9d9;padding:8px;text-align:left;">Title</th>
            <th style="border:1px solid #d9d9d9;padding:8px;text-align:left;">Description</th>
            <th style="border:1px solid #d9d9d9;padding:8px;text-align:left;">Info URL</th>
        </tr>
    </thead>
    <tbody>$($tableRows.ToString())</tbody>
</table>
"@
    }
    else {
        $tableHtml = @"
<p style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#222222;">
    No new bulletins were found in the last $DaysBack day(s).
</p>
"@
    }

    $subjectHtml = ConvertTo-HtmlEncodedText -Value $Subject
    $htmlBody = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8" />
    <title>$subjectHtml</title>
</head>
<body style="margin:0;padding:20px;background-color:#FFFFFF;">
    <div style="max-width:1400px;margin:0 auto;background-color:#ffffff;padding:20px;border:1px solid #dddddd;">
        $logoHtml
        <h2 style="margin:0 0 10px 0;font-family:Arial,Helvetica,sans-serif;color:#1f4e78;">$subjectHtml</h2>
        <p style="font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#444444;">
            Reporting period:
            <strong>$($ReportStartDate.ToString("yyyy-MM-dd"))</strong>
            to
            <strong>$($ReportEndDate.ToString("yyyy-MM-dd"))</strong>
            <br />Generated: <strong>$reportDate</strong>
            <br />Updates found: <strong>$($filteredResults.Count)</strong>
        </p>
        $tableHtml
    </div>
</body>
</html>
"@

    Set-Content -LiteralPath $htmlFilePath -Value $htmlBody -Encoding UTF8
    Write-Log "HTML report created: $htmlFilePath"
    Write-Log "HTML body length: $($htmlBody.Length) characters."

    $mailParams = @{
        SMTPServer = $SmtpServer
        Port = $SmtpPort
        From = $From
        RecipientList = $To
        Subject = $Subject
        HTMLBody = $htmlBody
        UseSecureConnectionIfAvailable = $false
    }
    Write-Log "Starting email transmission."
    Write-Log "Recipient count: $($To.Count)"
    Write-Log "Subject: $Subject"
    try {
        Send-MailKitMessage @mailParams
        Write-Log "Email sent successfully."
    }
    catch {
        Write-Log "Email transmission failed: $($_.Exception.ToString())" "ERROR"
        throw
    }

    if ($KeepHtmlFile) {
        Write-Log "KeepHtmlFile specified. HTML file retained: $htmlFilePath"
    }
    else {
        Remove-Item -LiteralPath $htmlFilePath -Force -ErrorAction Stop
        Write-Log "Temporary HTML file removed."
    }

    Write-Log "Update Bulletin Report completed successfully."
    Write-Log "============================================================"
    Write-Output "Report sent successfully. Query returned $($filteredResults.Count) included row(s)."
}
catch {
    $originalError = $_
    try {
        Write-Log "Update Bulletin Report failed: $($originalError.Exception.ToString())" "ERROR"
    }
    catch {
        [Console]::Error.WriteLine("Unable to write failure to log: $($_.Exception.Message)")
        [Console]::Error.WriteLine("Original failure: $($originalError.Exception.ToString())")
    }
    throw $originalError
}
