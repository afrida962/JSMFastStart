<#
Jira Automation Tool - GUI wrapper for Jira Cloud screen/field extraction
Author: Afrida / Kaniz
Purpose: Run the full Jira extraction process using a simple GUI with organized outputs.

Important security note:
Do not hard-code Client Secret in production. Use environment variables, Windows Credential Manager,
or a protected configuration file. This GUI supports saving a local config JSON, but credentials
should still be handled carefully.
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# -----------------------------
# Global helpers
# -----------------------------
$Script:CancelRequested = $false

function Write-Log {
    param(
        [Parameter(Mandatory=$true)][string]$Message,
        [ValidateSet('INFO','SUCCESS','WARN','ERROR')][string]$Level = 'INFO'
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$timestamp] [$Level] $Message"

    if ($Script:LogBox) {
        $Script:LogBox.AppendText($line + [Environment]::NewLine)
        $Script:LogBox.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    }

    if ($Script:RunLogFile) {
        Add-Content -Path $Script:RunLogFile -Value $line -Encoding UTF8
    }
}

function Invoke-JiraApi {
    param(
        [Parameter(Mandatory=$true)][string]$Uri,
        [Parameter(Mandatory=$true)][hashtable]$Headers,
        [ValidateSet('Get','Post','Put','Delete')][string]$Method = 'Get',
        $Body = $null,
        [string]$ContentType = 'application/json'
    )

    if ($Script:CancelRequested) { throw 'Run cancelled by user.' }

    try {
        if ($null -ne $Body) {
            return Invoke-RestMethod -Uri $Uri -Method $Method -Headers $Headers -Body $Body -ContentType $ContentType
        }
        return Invoke-RestMethod -Uri $Uri -Method $Method -Headers $Headers
    }
    catch {
        $msg = $_.Exception.Message
        throw "Jira API request failed: $Uri`n$msg"
    }
}

function Get-PagedJiraValues {
    param(
        [Parameter(Mandatory=$true)][string]$BaseUri,
        [Parameter(Mandatory=$true)][hashtable]$Headers,
        [int]$MaxResults = 100
    )

    $items = @()
    $startAt = 0

    do {
        $separator = if ($BaseUri.Contains('?')) { '&' } else { '?' }
        $uri = "$BaseUri${separator}startAt=$startAt&maxResults=$MaxResults"
        $response = Invoke-JiraApi -Uri $uri -Headers $Headers

        if ($response.values) { $items += $response.values }
        $total = if ($response.total) { [int]$response.total } else { $items.Count }
        $startAt += $MaxResults
    } while ($startAt -lt $total)

    return $items
}

function Export-XmlMapping {
    param(
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)][string]$Path,
        [Parameter(Mandatory=$true)][string]$RootName,
        [Parameter(Mandatory=$true)][string]$ItemName
    )

    $xmlDoc = New-Object System.Xml.XmlDocument
    $xmlDeclaration = $xmlDoc.CreateXmlDeclaration('1.0', 'UTF-8', $null)
    $xmlDoc.AppendChild($xmlDeclaration) | Out-Null
    $root = $xmlDoc.CreateElement($RootName)
    $xmlDoc.AppendChild($root) | Out-Null

    foreach ($item in $Data) {
        $itemNode = $xmlDoc.CreateElement($ItemName)
        foreach ($prop in $item.PSObject.Properties) {
            $child = $xmlDoc.CreateElement($prop.Name)
            $child.InnerText = [string]$prop.Value
            $itemNode.AppendChild($child) | Out-Null
        }
        $root.AppendChild($itemNode) | Out-Null
    }

    $xmlDoc.Save($Path)
}

function New-HtmlReport {
    param(
        [Parameter(Mandatory=$true)][string]$Path,
        [Parameter(Mandatory=$true)][string]$ProjectKey,
        [Parameter(Mandatory=$true)][string]$ProjectName,
        [Parameter(Mandatory=$true)]$ScreenFieldResults,
        [Parameter(Mandatory=$true)]$FieldTypeResults,
        [Parameter(Mandatory=$true)][string]$OutputFolder
    )

    $screenCount = ($ScreenFieldResults | Select-Object ScreenId -Unique).Count
    $tabCount = ($ScreenFieldResults | Select-Object ScreenId,TabId -Unique).Count
    $fieldCount = ($ScreenFieldResults | Select-Object FieldId -Unique).Count
    $customFieldCount = ($FieldTypeResults | Where-Object { $_.IsCustom -eq $true }).Count

    $screenRows = ($ScreenFieldResults | Select-Object -First 250 | ConvertTo-Html -Fragment)
    $fieldRows = ($FieldTypeResults | Select-Object -First 250 | ConvertTo-Html -Fragment)

    $html = @"
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>Jira Automation Extraction Report</title>
<style>
body { font-family: Segoe UI, Arial, sans-serif; margin: 28px; color: #1f2937; }
h1 { color: #0f172a; }
.card { display:inline-block; padding:18px 24px; margin:8px; border-radius:12px; background:#f1f5f9; min-width:160px; }
.card strong { display:block; font-size:28px; color:#2563eb; }
table { border-collapse: collapse; width:100%; margin-top:16px; font-size:13px; }
th { background:#2563eb; color:white; padding:8px; text-align:left; }
td { border:1px solid #e5e7eb; padding:6px; }
tr:nth-child(even) { background:#f8fafc; }
.small { color:#64748b; font-size:13px; }
</style>
</head>
<body>
<h1>Jira Automation Extraction Report</h1>
<p><strong>Project:</strong> $ProjectName ($ProjectKey)</p>
<p><strong>Generated:</strong> $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')</p>
<p><strong>Output Folder:</strong> $OutputFolder</p>

<div class="card"><span>Screens</span><strong>$screenCount</strong></div>
<div class="card"><span>Tabs</span><strong>$tabCount</strong></div>
<div class="card"><span>Fields</span><strong>$fieldCount</strong></div>
<div class="card"><span>Custom Fields</span><strong>$customFieldCount</strong></div>

<h2>Screen / Tab / Field Mapping Preview</h2>
<p class="small">Showing first 250 rows. Full data is available in CSV, JSON and XML files.</p>
$screenRows

<h2>Field Type and Option Preview</h2>
<p class="small">Showing first 250 rows. Full data is available in CSV, JSON and XML files.</p>
$fieldRows
</body>
</html>
"@

    Set-Content -Path $Path -Value $html -Encoding UTF8
}

function Save-ToolConfig {
    param([string]$Path)

    $config = [PSCustomObject]@{
        SiteUrl = $txtSiteUrl.Text.Trim()
        ClientId = $txtClientId.Text.Trim()
        ProjectKey = $txtProjectKey.Text.Trim()
        OutputRoot = $txtOutputRoot.Text.Trim()
        ExportJson = $chkJson.Checked
        ExportCsv = $chkCsv.Checked
        ExportXml = $chkXml.Checked
        ExportHtml = $chkHtml.Checked
    }

    $config | ConvertTo-Json -Depth 5 | Set-Content -Path $Path -Encoding UTF8
}

function Load-ToolConfig {
    param([string]$Path)

    if (-not (Test-Path $Path)) { return }
    $config = Get-Content $Path -Raw | ConvertFrom-Json

    $txtSiteUrl.Text = $config.SiteUrl
    $txtClientId.Text = $config.ClientId
    $txtProjectKey.Text = $config.ProjectKey
    $txtOutputRoot.Text = $config.OutputRoot
    $chkJson.Checked = [bool]$config.ExportJson
    $chkCsv.Checked = [bool]$config.ExportCsv
    $chkXml.Checked = [bool]$config.ExportXml
    $chkHtml.Checked = [bool]$config.ExportHtml
}

function Start-JiraAutomation {
    $Script:CancelRequested = $false
    $btnRun.Enabled = $false
    $btnCancel.Enabled = $true
    $progress.Value = 0
    $Script:LogBox.Clear()

    try {
        $siteUrl = $txtSiteUrl.Text.Trim().TrimEnd('/')
        $clientId = $txtClientId.Text.Trim()
        $clientSecret = $txtClientSecret.Text.Trim()
        $projectKey = $txtProjectKey.Text.Trim().ToUpper()
        $outputRoot = $txtOutputRoot.Text.Trim()

        if (-not $siteUrl -or -not $clientId -or -not $clientSecret -or -not $projectKey -or -not $outputRoot) {
            throw 'Please complete Site URL, Client ID, Client Secret, Project Key and Output Folder.'
        }

        if (-not (Test-Path $outputRoot)) {
            New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null
        }

        $runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $safeProject = $projectKey -replace '[^A-Z0-9_-]', '_'
        $outputFolder = Join-Path $outputRoot "JiraExtract-$safeProject-$runStamp"
        New-Item -ItemType Directory -Path $outputFolder -Force | Out-Null

        $Script:RunLogFile = Join-Path $outputFolder 'run-log.txt'
        Write-Log "Output folder created: $outputFolder" 'SUCCESS'

        Save-ToolConfig -Path (Join-Path $PSScriptRoot 'jira-automation-config.json')

        $progress.Value = 5
        Write-Log 'Requesting OAuth access token...'
        $tokenBody = Invoke-RestMethod `
            -Uri 'https://api.atlassian.com/oauth/token' `
            -Method Post `
            -Body "grant_type=client_credentials&client_id=$clientId&client_secret=$clientSecret" `
            -ContentType 'application/x-www-form-urlencoded'

        $token = $tokenBody.access_token
        if (-not $token) { throw 'Access token was not received.' }
        Write-Log 'Access token retrieved.' 'SUCCESS'

        $authHeaders = @{
            Authorization = "Bearer $token"
            Accept = 'application/json'
        }

        $progress.Value = 12
        Write-Log 'Getting accessible Atlassian resources...'
        $resources = Invoke-JiraApi -Uri 'https://api.atlassian.com/oauth/token/accessible-resources' -Headers $authHeaders
        $cloudId = ($resources | Where-Object { $_.url.TrimEnd('/') -eq $siteUrl }).id
        if (-not $cloudId) { $cloudId = $resources[0].id }
        if (-not $cloudId) { throw 'Cloud ID not found.' }
        Write-Log "Cloud ID found: $cloudId" 'SUCCESS'

        $baseUrl = "https://api.atlassian.com/ex/jira/$cloudId"
        $headers = @{
            Authorization = "Bearer $token"
            Accept = 'application/json'
        }

        $progress.Value = 18
        Write-Log 'Testing Jira connection...'
        $me = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/myself" -Headers $headers
        Write-Log "Connected as: $($me.displayName)" 'SUCCESS'

        $progress.Value = 24
        Write-Log "Getting project details for $projectKey..."
        $project = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/project/$projectKey" -Headers $headers
        $projectId = $project.id
        Write-Log "Selected project: $($project.name) ($projectKey), ID: $projectId" 'SUCCESS'

        $progress.Value = 32
        Write-Log 'Getting Issue Type Screen Scheme...'
        $itssMapping = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/issuetypescreenscheme/project?projectId=$projectId" -Headers $headers
        if ($itssMapping.values.Count -eq 0) { throw 'No Issue Type Screen Scheme found for this project.' }
        $itssId = $itssMapping.values[0].issueTypeScreenScheme.id
        $itssName = $itssMapping.values[0].issueTypeScreenScheme.name
        Write-Log "Issue Type Screen Scheme: $itssName ($itssId)" 'SUCCESS'

        $progress.Value = 40
        Write-Log 'Getting Issue Type Screen Scheme item mappings...'
        $itssItems = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/issuetypescreenscheme/mapping?issueTypeScreenSchemeId=$itssId" -Headers $headers
        $screenSchemeIds = $itssItems.values | Select-Object -ExpandProperty screenSchemeId -Unique
        Write-Log "Screen Scheme IDs found: $($screenSchemeIds -join ', ')" 'SUCCESS'

        $progress.Value = 48
        Write-Log 'Getting Screen IDs from Screen Schemes...'
        $allScreenIds = @()
        foreach ($screenSchemeId in $screenSchemeIds) {
            $screenScheme = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/screenscheme?id=$screenSchemeId" -Headers $headers
            foreach ($scheme in $screenScheme.values) {
                $scheme.screens.PSObject.Properties | ForEach-Object {
                    $allScreenIds += $_.Value
                }
            }
        }
        $allScreenIds = $allScreenIds | Select-Object -Unique
        Write-Log "Unique Screen IDs found: $($allScreenIds -join ', ')" 'SUCCESS'

        $progress.Value = 55
        Write-Log 'Getting Screen details...'
        $screenIdQuery = ($allScreenIds | ForEach-Object { "id=$_" }) -join '&'
        $screens = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/screens?$screenIdQuery" -Headers $headers
        Write-Log "Screens retrieved: $($screens.values.Count)" 'SUCCESS'

        $progress.Value = 65
        Write-Log 'Getting tabs and fields for each screen...'
        $screenFieldResults = @()
        foreach ($screen in $screens.values) {
            $screenId = $screen.id
            $screenName = $screen.name
            Write-Log "Reading screen [$screenId] $screenName"
            $tabs = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/screens/$screenId/tabs" -Headers $headers

            foreach ($tab in $tabs) {
                $fields = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/screens/$screenId/tabs/$($tab.id)/fields" -Headers $headers
                foreach ($field in $fields) {
                    $screenFieldResults += [PSCustomObject]@{
                        ProjectKey = $projectKey
                        ProjectId = $projectId
                        ProjectName = $project.name
                        IssueTypeScreenSchemeId = $itssId
                        IssueTypeScreenSchemeName = $itssName
                        ScreenId = $screenId
                        ScreenName = $screenName
                        TabId = $tab.id
                        TabName = $tab.name
                        FieldId = $field.id
                        FieldName = $field.name
                    }
                }
            }
        }
        Write-Log "Screen-field mapping rows created: $($screenFieldResults.Count)" 'SUCCESS'

        $progress.Value = 78
        Write-Log 'Getting field metadata, types and option values...'
        $uniqueFieldIds = $screenFieldResults | Select-Object -ExpandProperty FieldId -Unique
        $allFields = Get-PagedJiraValues -BaseUri "$baseUrl/rest/api/3/field/search" -Headers $headers
        $fieldLookup = @{}
        foreach ($field in $allFields) { $fieldLookup[$field.id] = $field }

        $fieldTypeResults = @()
        foreach ($fieldId in $uniqueFieldIds) {
            $fieldInfo = $fieldLookup[$fieldId]
            $optionValues = @()
            $fieldName = ''
            $isCustom = ''
            $fieldType = ''
            $customFieldType = ''
            $searcherKey = ''

            if ($fieldInfo) {
                $fieldName = $fieldInfo.name
                $isCustom = $fieldInfo.custom
                if ($fieldInfo.schema) {
                    $fieldType = $fieldInfo.schema.type
                    $customFieldType = $fieldInfo.schema.custom
                }
                if ($fieldInfo.searcherKey) { $searcherKey = $fieldInfo.searcherKey }

                if ($fieldId -like 'customfield_*') {
                    try {
                        $contexts = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/field/$fieldId/context" -Headers $headers
                        foreach ($context in $contexts.values) {
                            try {
                                $options = Invoke-JiraApi -Uri "$baseUrl/rest/api/3/field/$fieldId/context/$($context.id)/option" -Headers $headers
                                foreach ($option in $options.values) { $optionValues += $option.value }
                            }
                            catch { }
                        }
                    }
                    catch { }
                }
            }

            $fieldTypeResults += [PSCustomObject]@{
                ProjectKey = $projectKey
                FieldId = $fieldId
                FieldName = $fieldName
                IsCustom = $isCustom
                FieldType = $fieldType
                CustomFieldType = $customFieldType
                SearcherKey = $searcherKey
                OptionValues = (($optionValues | Select-Object -Unique) -join '; ')
            }
        }
        Write-Log "Field metadata rows created: $($fieldTypeResults.Count)" 'SUCCESS'

        $progress.Value = 88
        Write-Log 'Exporting output files...'
        $mappingBase = Join-Path $outputFolder "jira-screen-field-mapping-$projectKey"
        $fieldBase = Join-Path $outputFolder "jira-field-types-options-$projectKey"

        if ($chkJson.Checked) {
            $screenFieldResults | ConvertTo-Json -Depth 20 | Set-Content -Path "$mappingBase.json" -Encoding UTF8
            $fieldTypeResults | ConvertTo-Json -Depth 20 | Set-Content -Path "$fieldBase.json" -Encoding UTF8
            Write-Log 'JSON exports completed.' 'SUCCESS'
        }
        if ($chkCsv.Checked) {
            $screenFieldResults | Export-Csv -Path "$mappingBase.csv" -NoTypeInformation -Encoding UTF8
            $fieldTypeResults | Export-Csv -Path "$fieldBase.csv" -NoTypeInformation -Encoding UTF8
            Write-Log 'CSV exports completed.' 'SUCCESS'
        }
        if ($chkXml.Checked) {
            Export-XmlMapping -Data $screenFieldResults -Path "$mappingBase.xml" -RootName 'JiraScreenFieldMapping' -ItemName 'Mapping'
            Export-XmlMapping -Data $fieldTypeResults -Path "$fieldBase.xml" -RootName 'JiraFieldTypesOptions' -ItemName 'Field'
            Write-Log 'XML exports completed.' 'SUCCESS'
        }
        if ($chkHtml.Checked) {
            New-HtmlReport -Path (Join-Path $outputFolder "jira-extraction-report-$projectKey.html") `
                -ProjectKey $projectKey `
                -ProjectName $project.name `
                -ScreenFieldResults $screenFieldResults `
                -FieldTypeResults $fieldTypeResults `
                -OutputFolder $outputFolder
            Write-Log 'HTML report completed.' 'SUCCESS'
        }

        $progress.Value = 100
        Write-Log 'Automation completed successfully.' 'SUCCESS'
        [System.Windows.Forms.MessageBox]::Show("Automation completed successfully.`n`nOutput folder:`n$outputFolder", 'Jira Automation Tool') | Out-Null
    }
    catch {
        Write-Log $_.Exception.Message 'ERROR'
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Jira Automation Tool Error', 'OK', 'Error') | Out-Null
    }
    finally {
        $btnRun.Enabled = $true
        $btnCancel.Enabled = $false
    }
}

function Register-JiraAutomationScheduledTask {
    $scriptPath = $PSCommandPath
    $projectKey = $txtProjectKey.Text.Trim().ToUpper()
    if (-not $projectKey) {
        [System.Windows.Forms.MessageBox]::Show('Enter a project key first.', 'Scheduler') | Out-Null
        return
    }

    $taskName = "JiraAutomation-$projectKey"
    $action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$scriptPath`""
    $trigger = New-ScheduledTaskTrigger -Daily -At 9am

    try {
        Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Description 'Runs Jira Automation Tool daily. User may still need to click Run if GUI mode is used.' -Force | Out-Null
        [System.Windows.Forms.MessageBox]::Show("Scheduled task created: $taskName`nDefault time: Daily at 9:00 AM", 'Scheduler') | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Scheduler Error', 'OK', 'Error') | Out-Null
    }
}

# -----------------------------
# GUI
# -----------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Jira Automation Tool'
$form.Size = New-Object System.Drawing.Size(940, 720)
$form.StartPosition = 'CenterScreen'
$form.MinimumSize = New-Object System.Drawing.Size(900, 650)

$font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.Font = $font

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = 'Jira API Extraction Automation Tool'
$lblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 15, [System.Drawing.FontStyle]::Bold)
$lblTitle.Location = New-Object System.Drawing.Point(18, 15)
$lblTitle.Size = New-Object System.Drawing.Size(620, 32)
$form.Controls.Add($lblTitle)

$lblSubtitle = New-Object System.Windows.Forms.Label
$lblSubtitle.Text = 'Run project screen, tab, field, field-type and option extraction using a few GUI clicks.'
$lblSubtitle.Location = New-Object System.Drawing.Point(20, 50)
$lblSubtitle.Size = New-Object System.Drawing.Size(760, 22)
$form.Controls.Add($lblSubtitle)

function Add-Label($text, $x, $y) {
    $label = New-Object System.Windows.Forms.Label
    $label.Text = $text
    $label.Location = New-Object System.Drawing.Point($x, $y)
    $label.Size = New-Object System.Drawing.Size(140, 24)
    $form.Controls.Add($label)
    return $label
}

function Add-TextBox($x, $y, $w, $text = '') {
    $box = New-Object System.Windows.Forms.TextBox
    $box.Location = New-Object System.Drawing.Point($x, $y)
    $box.Size = New-Object System.Drawing.Size($w, 24)
    $box.Text = $text
    $form.Controls.Add($box)
    return $box
}

Add-Label 'Jira Site URL:' 20 95 | Out-Null
$txtSiteUrl = Add-TextBox 170 92 560 'https://systemology-cdu.atlassian.net'

Add-Label 'Client ID:' 20 130 | Out-Null
$txtClientId = Add-TextBox 170 127 560 ''

Add-Label 'Client Secret:' 20 165 | Out-Null
$txtClientSecret = Add-TextBox 170 162 560 ''
$txtClientSecret.UseSystemPasswordChar = $true

Add-Label 'Project Key:' 20 200 | Out-Null
$txtProjectKey = Add-TextBox 170 197 160 'IFS'

Add-Label 'Output Folder:' 20 235 | Out-Null
$txtOutputRoot = Add-TextBox 170 232 560 (Join-Path $env:USERPROFILE 'Documents\JiraAutomationOutputs')
$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = 'Browse'
$btnBrowse.Location = New-Object System.Drawing.Point(745, 230)
$btnBrowse.Size = New-Object System.Drawing.Size(90, 28)
$btnBrowse.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($dialog.ShowDialog() -eq 'OK') { $txtOutputRoot.Text = $dialog.SelectedPath }
})
$form.Controls.Add($btnBrowse)

$groupExport = New-Object System.Windows.Forms.GroupBox
$groupExport.Text = 'Export Options'
$groupExport.Location = New-Object System.Drawing.Point(20, 275)
$groupExport.Size = New-Object System.Drawing.Size(815, 65)
$form.Controls.Add($groupExport)

$chkJson = New-Object System.Windows.Forms.CheckBox
$chkJson.Text = 'JSON'
$chkJson.Location = New-Object System.Drawing.Point(20, 28)
$chkJson.Checked = $true
$groupExport.Controls.Add($chkJson)

$chkCsv = New-Object System.Windows.Forms.CheckBox
$chkCsv.Text = 'CSV'
$chkCsv.Location = New-Object System.Drawing.Point(110, 28)
$chkCsv.Checked = $true
$groupExport.Controls.Add($chkCsv)

$chkXml = New-Object System.Windows.Forms.CheckBox
$chkXml.Text = 'XML'
$chkXml.Location = New-Object System.Drawing.Point(200, 28)
$chkXml.Checked = $true
$groupExport.Controls.Add($chkXml)

$chkHtml = New-Object System.Windows.Forms.CheckBox
$chkHtml.Text = 'HTML Report'
$chkHtml.Location = New-Object System.Drawing.Point(290, 28)
$chkHtml.Checked = $true
$groupExport.Controls.Add($chkHtml)

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = 'Run Full Automation'
$btnRun.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnRun.Location = New-Object System.Drawing.Point(20, 360)
$btnRun.Size = New-Object System.Drawing.Size(180, 38)
$btnRun.Add_Click({ Start-JiraAutomation })
$form.Controls.Add($btnRun)

$btnCancel = New-Object System.Windows.Forms.Button
$btnCancel.Text = 'Cancel'
$btnCancel.Location = New-Object System.Drawing.Point(215, 360)
$btnCancel.Size = New-Object System.Drawing.Size(100, 38)
$btnCancel.Enabled = $false
$btnCancel.Add_Click({
    $Script:CancelRequested = $true
    Write-Log 'Cancellation requested. The current API call will finish before stopping.' 'WARN'
})
$form.Controls.Add($btnCancel)

$btnSaveConfig = New-Object System.Windows.Forms.Button
$btnSaveConfig.Text = 'Save Config'
$btnSaveConfig.Location = New-Object System.Drawing.Point(330, 360)
$btnSaveConfig.Size = New-Object System.Drawing.Size(110, 38)
$btnSaveConfig.Add_Click({
    Save-ToolConfig -Path (Join-Path $PSScriptRoot 'jira-automation-config.json')
    [System.Windows.Forms.MessageBox]::Show('Configuration saved beside the script.', 'Config') | Out-Null
})
$form.Controls.Add($btnSaveConfig)

$btnSchedule = New-Object System.Windows.Forms.Button
$btnSchedule.Text = 'Create Daily Schedule'
$btnSchedule.Location = New-Object System.Drawing.Point(455, 360)
$btnSchedule.Size = New-Object System.Drawing.Size(150, 38)
$btnSchedule.Add_Click({ Register-JiraAutomationScheduledTask })
$form.Controls.Add($btnSchedule)

$progress = New-Object System.Windows.Forms.ProgressBar
$progress.Location = New-Object System.Drawing.Point(20, 415)
$progress.Size = New-Object System.Drawing.Size(815, 22)
$progress.Minimum = 0
$progress.Maximum = 100
$form.Controls.Add($progress)

$Script:LogBox = New-Object System.Windows.Forms.TextBox
$Script:LogBox.Location = New-Object System.Drawing.Point(20, 455)
$Script:LogBox.Size = New-Object System.Drawing.Size(870, 200)
$Script:LogBox.Multiline = $true
$Script:LogBox.ScrollBars = 'Vertical'
$Script:LogBox.ReadOnly = $true
$Script:LogBox.Font = New-Object System.Drawing.Font('Consolas', 9)
$form.Controls.Add($Script:LogBox)

$configPath = Join-Path $PSScriptRoot 'jira-automation-config.json'
if (Test-Path $configPath) { Load-ToolConfig -Path $configPath }

[void]$form.ShowDialog()
