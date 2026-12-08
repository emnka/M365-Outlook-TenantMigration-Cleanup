<# =====================================================================
OutlookTenantCleanup_v3.ps1
Enterprise Microsoft 365 Tenant-to-Tenant Migration Cleanup Tool

Author  : Internal IT / M365 Administration
Version : 3.0
Purpose : Resolve Outlook / Office / Teams / WAM / Tenant Cache issues
          after Microsoft 365 tenant-to-tenant migrations.

IMPORTANT:
- Run as Administrator
- User must close Outlook before execution
- Device will reboot automatically at the end

Tested Against:
- Windows 10 / 11
- Outlook Classic
- New Outlook
- Microsoft 365 Apps for Enterprise
===================================================================== #>

$ErrorActionPreference = "SilentlyContinue"

Write-Host ""
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host " Outlook Tenant Cleanup v3" -ForegroundColor Yellow
Write-Host " Enterprise Migration Recovery Tool" -ForegroundColor Yellow
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host ""

# =========================
# FUNCTIONS
# =========================
function Remove-RegistryKey {
    param([string]$Path)
    if (Test-Path $Path) {
        Write-Host "Removing Registry Key: $Path" -ForegroundColor Green
        Remove-Item $Path -Recurse -Force
    }
}

function Remove-Folder {
    param([string]$Path)
    if (Test-Path $Path) {
        Write-Host "Removing Folder: $Path" -ForegroundColor Green
        Remove-Item $Path -Recurse -Force
    }
}

# =========================
# STOP APPLICATIONS
# =========================
Write-Host "Stopping Office Applications..." -ForegroundColor Cyan
$apps = @("OUTLOOK","Teams","OneDrive","OfficeClickToRun","winword","excel","powerpnt")
foreach ($app in $apps) { Get-Process $app -ErrorAction SilentlyContinue | Stop-Process -Force }
Start-Sleep -Seconds 3

# =========================
# OUTLOOK PROFILES
# =========================
Write-Host "Cleaning Outlook Profiles..." -ForegroundColor Cyan
Remove-RegistryKey "HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles"

# =========================
# AUTODISCOVER CACHE
# =========================
Write-Host "Cleaning Autodiscover Cache..." -ForegroundColor Cyan
Remove-RegistryKey "HKCU:\Software\Microsoft\Office\16.0\Outlook\AutoDiscover\RedirectServers"
Remove-RegistryKey "HKCU:\Software\Microsoft\Office\16.0\Outlook\AutoDiscover"

# =========================
# IDENTITY CACHE
# =========================
Write-Host "Cleaning Office Identity Cache..." -ForegroundColor Cyan
Remove-RegistryKey "HKCU:\Software\Microsoft\Office\16.0\Common\Identity"
Remove-RegistryKey "HKCU:\Software\Microsoft\Office\16.0\Common\Roaming\Identities"

# =========================
# TOKEN BROKER / WAM
# =========================
Write-Host "Cleaning Token Broker & WAM..." -ForegroundColor Cyan
Remove-Folder "$env:LOCALAPPDATA\Microsoft\TokenBroker"
Remove-Folder "$env:LOCALAPPDATA\Microsoft\IdentityCache"

# =========================
# AAD BROKER PLUGIN
# =========================
Write-Host "Cleaning AAD Broker Plugin Cache..." -ForegroundColor Cyan
Remove-Folder "$env:LOCALAPPDATA\Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy"

# =========================
# OST CACHE
# =========================
Write-Host "Cleaning OST Files..." -ForegroundColor Cyan
$OutlookPath = "$env:LOCALAPPDATA\Microsoft\Outlook"
if (Test-Path $OutlookPath) { Get-ChildItem $OutlookPath -Include *.ost -Recurse | Remove-Item -Force }

# =========================
# TEAMS CACHE
# =========================
Write-Host "Cleaning Teams Cache..." -ForegroundColor Cyan
Remove-Folder "$env:APPDATA\Microsoft\Teams"
Remove-Folder "$env:LOCALAPPDATA\Microsoft\Teams"

# =========================
# OFFICE LICENSING TOKENS
# =========================
Write-Host "Cleaning Office Licensing Tokens..." -ForegroundColor Cyan
Remove-Folder "$env:LOCALAPPDATA\Microsoft\Office\Licensing"

# =========================
# NEW OUTLOOK RESET
# =========================
Write-Host "Resetting New Outlook App..." -ForegroundColor Cyan
Get-AppxPackage Microsoft.OutlookForWindows | Reset-AppxPackage

# =========================
# ONEDRIVE RESET
# =========================
Write-Host "Resetting OneDrive App..." -ForegroundColor Cyan
Get-AppxPackage *Microsoft.OneDrive* | Reset-AppxPackage

# =========================
# CREDENTIAL MANAGER
# =========================
Write-Host "Cleaning Windows Credentials..." -ForegroundColor Cyan
cmdkey /list | ForEach-Object {
    if ($_ -match "Target:") {
        $target = ($_ -replace "Target: ","").Trim()
        if ($target -match "MicrosoftOffice|Outlook|Exchange|ADAL|msteams|MicrosoftIdentity") {
            Write-Host "Removing Credential: $target" -ForegroundColor Green
            cmdkey /delete:$target
        }
    }
}

# =========================
# MANUAL ACTION REMINDER
# =========================
Write-Host ""
Write-Host "IMPORTANT ACTION REQUIRED" -ForegroundColor Yellow
Write-Host "==============================================" -ForegroundColor Yellow
Write-Host "After reboot, manually perform:" -ForegroundColor White
Write-Host "1. Settings > Accounts > Access work or school"
Write-Host "2. Disconnect OLD tenant account"
Write-Host "3. Reboot"
Write-Host "4. Reconnect using NEW tenant credentials"
Write-Host "5. Open Outlook Classic FIRST"
Write-Host "6. Validate mailbox sync"
Write-Host "7. Only then switch to New Outlook"
Write-Host ""

# =========================
# COMPLETE
# =========================
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host " Cleanup Completed Successfully" -ForegroundColor Green
Write-Host " Device reboot required" -ForegroundColor Yellow
Write-Host "==============================================" -ForegroundColor Cyan

Pause
Restart-Computer -Force