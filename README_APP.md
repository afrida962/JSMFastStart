# Jira Automation App

This package turns the Jira automation GUI script into an app-like Windows tool.

## Option 1: Run as an app launcher
Double-click:

`Run-JiraAutomationApp.bat`

This opens the GUI without manually typing PowerShell commands.

## Option 2: Build a real `.exe`
On Windows PowerShell, run:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
cd "path\to\JiraAutomationApp"
.\Build-App-EXE.ps1
```

This creates:

`JiraAutomationApp.exe`

Then you can double-click the `.exe` like a normal desktop application.

## App features

- GUI-based execution
- Jira Cloud URL, OAuth credentials, and project key input
- One-click full extraction
- Timestamped output folders
- JSON, CSV, XML exports
- HTML report generation
- Run logs
- Optional scheduled run support

## Security note

For a real company deployment, avoid hard-coding secrets. Use Windows Credential Manager, environment variables, or a protected configuration method.
