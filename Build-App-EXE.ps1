<#
Builds JiraAutomationTool.ps1 into a Windows .exe using PS2EXE.
Run this in Windows PowerShell as Administrator if module installation is blocked.
#>

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$InputScript = Join-Path $ScriptDir "JiraAutomationTool.ps1"
$OutputExe = Join-Path $ScriptDir "JiraAutomationApp.exe"

Write-Host "Checking PS2EXE module..."
if (-not (Get-Module -ListAvailable -Name ps2exe)) {
    Write-Host "Installing PS2EXE from PowerShell Gallery..."
    Install-Module ps2exe -Scope CurrentUser -Force
}

Import-Module ps2exe

Write-Host "Building JiraAutomationApp.exe..."
Invoke-ps2exe `
    -inputFile $InputScript `
    -outputFile $OutputExe `
    -title "Jira Automation App" `
    -description "GUI-based Jira API extraction automation app" `
    -company "Academic Project" `
    -product "Jira Automation App" `
    -version "1.0.0" `
    -noConsole

Write-Host "Build complete: $OutputExe"
