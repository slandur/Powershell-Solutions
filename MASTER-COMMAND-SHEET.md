# Master ScreenConnect Command Sheet

*Consolidated from: ConnectWise-CommandSheet.md, cw-command-sheet.md, master-scripts.md, script-inventory.md, scriptnotes.md*
*All values are parameterized (`$Variable` / `<PLACEHOLDER>`) — fill in before running. No real credentials, IPs, hostnames, or names remain in this document.*
*Superseded/duplicate versions live in [COMMAND-GRAVEYARD.md](COMMAND-GRAVEYARD.md).*

---

## How to read "Runs as"

ScreenConnect's **Commands** tab executes as **SYSTEM** by default. Some actions only make sense — or only work at all — in the **logged-in user's** interactive session (audio device selection, visible app windows, per-user language/profile settings). Running a user-scoped command as SYSTEM will often complete "successfully" and do nothing, because SYSTEM has no desktop, no default audio device, and its own separate user profile.

| Tag | Meaning |
|---|---|
| **SYSTEM** | Run normally via the Commands tab (default, elevated). Needed for HKLM writes, services, other users' files, machine identity. |
| **User** | Must run in the logged-in user's session — use ScreenConnect's "Run as Logged-in User" option (or an interactive session), not the default SYSTEM context. |
| **Either** | Works in both contexts; behavior may differ slightly (e.g., which user's PS history gets searched). |

---

## Table of Contents

1. [Quick System Info & Diagnostics](#1-quick-system-info--diagnostics)
2. [Windows Update](#2-windows-update)
3. [Software Deployment](#3-software-deployment)
4. [Intune / MDM & SMART Notebook](#4-intune--mdm--smart-notebook)
5. [Network](#5-network)
6. [Services & Logon Pipeline](#6-services--logon-pipeline)
7. [Boot / LSM Hang Investigation](#7-boot--lsm-hang-investigation)
8. [System Repair](#8-system-repair)
9. [Devices & Drivers](#9-devices--drivers)
10. [Audio](#10-audio)
11. [Printers](#11-printers)
12. [User & Profile Management](#12-user--profile-management)
13. [Security, AppLocker & WDAC](#13-security-applocker--wdac)
14. [Kiosk / Assigned Access](#14-kiosk--assigned-access)
15. [HP & Dell Fleet](#15-hp--dell-fleet)
16. [Utilities & Field Tricks](#16-utilities--field-tricks)
17. [Novelty / Use With Judgment](#17-novelty--use-with-judgment)

---

## 1. Quick System Info & Diagnostics

### Get-InstalledApps
**Runs as:** Either
> Lists all installed applications from both registry Uninstall hives, sorted by name.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Get-ItemProperty HKLM:\Software\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*,
                 HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\* |
Select-Object DisplayName, DisplayVersion, Publisher, InstallDate |
Where-Object { $_.DisplayName -ne $null } |
Sort-Object DisplayName
```

### Get-PhysicalMemory
**Runs as:** Either
> RAM stick info — manufacturer, part number, capacity, speed.
```powershell
#!ps
Get-WmiObject Win32_PhysicalMemory | Select-Object Manufacturer, PartNumber, Capacity, Speed
```

### Get-BIOSVersion
**Runs as:** Either
> BIOS version and release date.
```powershell
#!ps
Get-CimInstance Win32_BIOS | Select-Object SMBIOSBIOSVersion, ReleaseDate | Format-List
```

### Get-SerialNumber
**Runs as:** Either
> Outputs the device serial number instantly.
```cmd
#!cmd
wmic bios get serialnumber
```

### Get-PSVersionAndLanguageMode
**Runs as:** SYSTEM
> Checks PowerShell version and language mode. Useful when scripts are silently failing under the SC/SYSTEM context (e.g. ConstrainedLanguage mode from WDAC).
```powershell
#!ps
$PSVersionTable; $ExecutionContext.SessionState.LanguageMode
```

### Get-UserProfiles
**Runs as:** Either
> Lists local user profiles by path.
```powershell
#!ps
Get-CimInstance -ClassName Win32_UserProfile | Select-Object LocalPath
```

### Get-LocalUsers
**Runs as:** Either
> Local user accounts — name, enabled status, last logon.
```powershell
#!ps
Get-LocalUser | Select-Object Name, Enabled, LastLogon
```

### Get-DirectoryListing
**Runs as:** Either
> Quick directory listings — swap the path as needed.
```powershell
#!ps
Get-ChildItem -Path "C:\Users"
# or:
Get-ChildItem -Path "C:\"
```

### Get-LargestFiles
**Runs as:** Either
> Top 50 largest files on C: — good for disk triage before reimaging.
```powershell
#!ps
Get-ChildItem -Path "C:\" -Recurse -File -Force -ErrorAction SilentlyContinue |
 Sort-Object Length -Descending |
 Select-Object -First 50 FullName, @{N='SizeGB';E={[math]::Round($_.Length/1GB,2)}}
```

### Get-ActiveNetworkConnections
**Runs as:** Either
> Active TCP and UDP connections.
```powershell
#!ps
Write-Host "Active TCP Connections:" -ForegroundColor Cyan
Get-NetTCPConnection | Select-Object LocalAddress, LocalPort, RemoteAddress, RemotePort, State | Format-Table
Write-Host "`nActive UDP Connections:" -ForegroundColor Cyan
Get-NetUDPEndpoint | Select-Object LocalAddress, LocalPort | Format-Table
```

### Get-BootPerformanceSummary
**Runs as:** SYSTEM
> Last boot time plus what slowed it down (services/drivers/apps) in the last 4 hours.
```powershell
#!ps
Get-WinEvent -FilterHashtable @{LogName='Microsoft-Windows-Diagnostics-Performance/Operational'; Id=100} -MaxEvents 1 |
  Select-Object -ExpandProperty Message
Get-WinEvent -FilterHashtable @{LogName='Microsoft-Windows-Diagnostics-Performance/Operational'; Id=101,102,103; StartTime=(Get-Date).AddHours(-4)} |
  Select-Object TimeCreated, Id, ProviderName, Message |
  Sort-Object TimeCreated |
  Select-Object -First 50
```

### Get-AutoStartServices
**Runs as:** Either
> All services set to Automatic start, sorted by state — useful for boot triage.
```powershell
#!ps
Get-CimInstance Win32_Service | Where-Object { $_.StartMode -eq 'Auto' } | Sort-Object State, Name | Select-Object Name, DisplayName, State, StartMode
```

### Get-WindowsUpdateHistory
**Runs as:** Either
> Full Windows Update install history, sorted by date.
```powershell
#!ps
$Session = New-Object -ComObject Microsoft.Update.Session
$Searcher = $Session.CreateUpdateSearcher()
$HistoryCount = $Searcher.GetTotalHistoryCount()
$Searcher.QueryHistory(0, $HistoryCount) |
    Select-Object Title,
                  @{N='Date';E={$_.Date}},
                  @{N='Status';E={if($_.ResultCode -eq 2){'Succeeded'}else{'Failed'}}} |
    Sort-Object Date -Descending
```

### Get-DisplayInfo
**Runs as:** User
⚠️ Enumerates via `System.Windows.Forms.Screen`, which needs an interactive desktop — returns nothing meaningful under SYSTEM.
> All connected displays — resolution, primary flag, working area, bits per pixel.
```powershell
#!ps
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Screen]::AllScreens |
    Select-Object @{n='Display';e={$_.DeviceName}},
                  @{n='Primary';e={$_.Primary}},
                  @{n='Resolution';e={"$($_.Bounds.Width)x$($_.Bounds.Height)"}},
                  @{n='WorkingArea';e={"$($_.WorkingArea.Width)x$($_.WorkingArea.Height)"}},
                  @{n='BitsPerPixel';e={$_.BitsPerPixel}} |
    Format-Table -AutoSize
```

### Show-IP
**Runs as:** Either
> Full IP configuration including subnet mask and default gateway.
```cmd
#!cmd
ipconfig /all
```

---

## 2. Windows Update

### Install-WindowsUpdate
**Runs as:** SYSTEM
> Bootstraps NuGet + PSWindowsUpdate (only if missing), then installs all updates with auto-reboot. Guarded version — safe to re-run.
> ⚠️ Remove `-AutoReboot` to suppress the automatic restart.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process

if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue)) {
    Install-PackageProvider -Name NuGet -Force | Out-Null
}

if (-not (Get-Module -Name PSWindowsUpdate -ListAvailable)) {
    Write-Host "Installing module: PSWindowsUpdate"
    Install-Module PSWindowsUpdate -Force
}

Import-Module PSWindowsUpdate
Get-WindowsUpdate -Install -AcceptAll -AutoReboot
```

### Get-WURebootStatus
**Runs as:** SYSTEM
> Checks whether Windows Update is pending a reboot.
```powershell
#!ps
Install-Module PSWindowsUpdate -Force -ErrorAction SilentlyContinue
Import-Module PSWindowsUpdate
Get-WURebootStatus
```

### Reset-WindowsUpdateCache
**Runs as:** SYSTEM
> Clears the Windows Update cache to fix stuck updates. Stops services, deletes `SoftwareDistribution`, restarts services.
```cmd
#!cmd
net stop wuauserv
net stop bits
rd /s /q %windir%\SoftwareDistribution
net start wuauserv
net start bits
```

### Get-WindowsUpdateLog
**Runs as:** SYSTEM
> Generates and opens the readable Windows Update log.
```powershell
#!ps
Get-WindowsUpdateLog
```

---

## 3. Software Deployment

### Install-VCRedist
**Runs as:** SYSTEM
> Downloads the latest abbodi1406/vcredist AIO release from GitHub, extracts the SFX, and runs `Installer.cmd` directly. This extract-then-run approach is more reliable than invoking the downloaded EXE directly, which can fail to spawn child processes under the ScreenConnect/SYSTEM context.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process

$downloadRoot  = 'C:\SWSetup\VCRedist'
$extractPath   = 'C:\SWSetup\VCRedist\extracted'
$installerName = 'VisualCppRedist_AIO_x86_x64.exe'
$installerPath = Join-Path $downloadRoot $installerName
$apiUrl        = 'https://api.github.com/repos/abbodi1406/vcredist/releases/latest'

Write-Output 'Resolving latest VCRedist AIO release from GitHub...'
try {
    $release = Invoke-RestMethod -Uri $apiUrl -UseBasicParsing -ErrorAction Stop
    $asset   = $release.assets | Where-Object { $_.name -eq $installerName } | Select-Object -First 1
    $version = $release.tag_name
    if (-not $asset) { Write-Output "Could not find $installerName in latest release assets."; exit 1 }
    $downloadUrl = $asset.browser_download_url
    Write-Output "Latest version : $version"
}
catch { Write-Output "Failed to query GitHub API: $_"; exit 1 }

if (-not (Test-Path $downloadRoot)) { New-Item -Path $downloadRoot -ItemType Directory -Force | Out-Null }

Write-Output "Downloading $installerName..."
try {
    Invoke-WebRequest -Uri $downloadUrl -OutFile $installerPath -UseBasicParsing -ErrorAction Stop
    Unblock-File -Path $installerPath
}
catch { Write-Output "Download failed: $_"; exit 1 }

Write-Output 'Extracting SFX...'
if (-not (Test-Path $extractPath)) { New-Item -Path $extractPath -ItemType Directory -Force | Out-Null }
try {
    $extract = Start-Process -FilePath $installerPath -ArgumentList "-o`"$extractPath`" -y" -WindowStyle Hidden -Wait -PassThru -ErrorAction Stop
    Write-Output "Extraction exit code: $($extract.ExitCode)"
}
catch { Write-Output "Extraction failed: $_"; exit 1 }

$installerCmd = Join-Path $extractPath 'Installer.cmd'
if (-not (Test-Path $installerCmd)) {
    Write-Output "Installer.cmd not found at $installerCmd."
    exit 1
}

Write-Output 'Running Installer.cmd silently...'
try {
    $proc = Start-Process -FilePath 'cmd.exe' -ArgumentList "/c `"$installerCmd`" /ai /gm2" -WindowStyle Hidden -Wait -PassThru -ErrorAction Stop
    Write-Output "Installer exit code: $($proc.ExitCode)"
}
catch { Write-Output "Installer failed: $_"; exit 1 }

Remove-Item -Path $downloadRoot -Recurse -Force -ErrorAction SilentlyContinue
Write-Output "VCRedist AIO $version install complete."
```

### Get-PythonVersionCheck
**Runs as:** SYSTEM
> Downloads the Python embedded package, prints the version, then deletes it. A diagnostic check — not an installer.
> ⚠️ URL is version-pinned (`3.13.4`) — update before running if a newer check is needed.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
$pythonUrl = "https://www.python.org/ftp/python/3.13.4/python-3.13.4-embed-amd64.zip"
$zipPath = "$env:TEMP\python-embed.zip"
$installDir = "C:\PythonEmbed"
if (!(Test-Path $installDir)) { New-Item -ItemType Directory -Path $installDir | Out-Null }
Invoke-WebRequest -Uri $pythonUrl -OutFile $zipPath -UseBasicParsing
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $installDir)
Remove-Item $zipPath
$pythonExe = Join-Path $installDir "python.exe"
if (Test-Path $pythonExe) {
    & $pythonExe --version
    Start-Sleep -Seconds 2
    Remove-Item -Path $installDir -Recurse -Force
    Write-Output "Python folder deleted after version check."
} else {
    Write-Error "Python executable not found in $installDir"
}
```

### Install-HP-BIOS-Update
**Runs as:** SYSTEM
⚠️ **Model-specific** — written for HP EliteBook x360 830 G8. Verify the SoftPaq URL matches the target model before running. Forces a reboot on success.
> Downloads and silently flashes an HP BIOS update via `HpFirmwareUpdRec64.exe`.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$DownloadURL   = "<SOFTPAQ_DOWNLOAD_URL>"
$InstallerPath = "C:\Temp\<SOFTPAQ_FILENAME>.exe"
$BIOSPassword  = "<BIOS_PASSWORD>"
$LogPath       = "C:\Logs\BIOS_Update.log"
$ExtractPath   = "C:\Temp\HPBIOS"

foreach ($Path in @((Split-Path $InstallerPath), (Split-Path $LogPath))) {
    if (-not (Test-Path $Path)) { New-Item -ItemType Directory -Path $Path -Force | Out-Null }
}

Write-Host "Downloading BIOS installer..." -ForegroundColor Cyan
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -Uri $DownloadURL -OutFile $InstallerPath -UseBasicParsing
} catch { Write-Error "Download failed: $_"; exit 98 }

if (-not (Test-Path $InstallerPath)) { Write-Error "Installer not found after download."; exit 99 }

Write-Host "Extracting HP BIOS package..." -ForegroundColor Cyan
Start-Process -FilePath $InstallerPath -ArgumentList "/s /e /f $ExtractPath" -Wait

$BiosExe = Join-Path $ExtractPath "HpFirmwareUpdRec64.exe"
if (-not (Test-Path $BiosExe)) { Write-Error "Unable to locate BIOS update utility."; exit 100 }

$PasswordFile  = Join-Path $ExtractPath "password.bin"
$InstallerArgs = "-s -b -p `"$PasswordFile`""

Write-Host "Starting HP BIOS update..." -ForegroundColor Cyan
$Process = Start-Process -FilePath $BiosExe -ArgumentList $InstallerArgs -Wait -PassThru
$ExitCode = $Process.ExitCode

Remove-Item -Path $InstallerPath -Force -ErrorAction SilentlyContinue

switch ($ExitCode) {
    0 { Write-Host "SUCCESS: BIOS update completed. System will reboot shortly." -ForegroundColor Green }
    1 { Write-Host "INFO: BIOS is already up to date." -ForegroundColor Yellow }
    2 { Write-Host "INFO: Update staged. Reboot required to complete flashing." -ForegroundColor Yellow }
    5 { Write-Error "ERROR: BIOS update failed (General Error). Check log: $LogPath"; exit $ExitCode }
    default { Write-Warning "UNKNOWN exit code: $ExitCode. Check log: $LogPath"; exit $ExitCode }
}
exit $ExitCode
```

### Fix-IntelOpenSSL-DLL
**Runs as:** SYSTEM
⚠️ Path is hardcoded to a specific DriverStore INF folder for the Intel iCLS client — verify it matches the target system before running.
> Replaces a vulnerable `libcrypto-3-x64.dll` in the Intel iCLS DriverStore folder with a newer FireDaemon OpenSSL build. Backs up the original first.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
$zipUrl = "https://cdn.firedaemon.com/downloads/OpenSSL/3.5.0/FireDaemon-OpenSSL-3.5.0-x64.zip"
$tempDir = "$env:TEMP\OpenSSLUpdate"
$zipPath = "$tempDir\openssl.zip"
$extractPath = "$tempDir\unzipped"
$targetDll = "<PATH_TO_ICLS_DRIVERSTORE_FOLDER>\lib\libcrypto-3-x64.dll"
$backupDll = "$targetDll.bak"
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null
Invoke-WebRequest -Uri $zipUrl -OutFile $zipPath
Expand-Archive -Path $zipPath -DestinationPath $extractPath -Force
$updatedDll = Get-ChildItem -Path $extractPath -Recurse -Filter "libcrypto-3-x64.dll" | Select-Object -First 1
if ($updatedDll) {
    takeown /f $targetDll /a
    icacls $targetDll /grant Administrators:F
    Copy-Item -Path $targetDll -Destination $backupDll -Force
    Copy-Item -Path $updatedDll.FullName -Destination $targetDll -Force
    Write-Host "DLL replaced successfully. Backup saved at: $backupDll"
} else {
    Write-Warning "Updated DLL not found in extracted files."
}
Remove-Item -Path $tempDir -Recurse -Force
```

---

## 4. Intune / MDM & SMART Notebook

### Trigger-IntuneSync
**Runs as:** SYSTEM
> Three-pronged Intune sync trigger: MDM re-enrollment, IME SyncApp, and the PushLaunch scheduled task. Good catch-all when a device isn't checking in.
```powershell
#!ps
Start-Process "C:\Windows\System32\deviceenroller.exe" -ArgumentList "/c /AutoEnrollMDM"
Start-Sleep -Seconds 10
Start-Process "C:\Program Files\Microsoft Intune Management Extension\Microsoft.Management.Services.IntuneWindowsAgent.exe" -ArgumentList "SyncApp"
if (Get-ScheduledTask -TaskName "PushLaunch" -ErrorAction SilentlyContinue) {
    Start-ScheduledTask -TaskName "PushLaunch"
}
```

### Start-PushLaunch
**Runs as:** SYSTEM
> Quick one-liner to trigger just the Company Portal check-in task. Frequently used standalone.
```powershell
#!ps
Get-ScheduledTask | Where-Object {$_.TaskName -eq 'PushLaunch'} | Start-ScheduledTask
```

### Restart-IntuneManagementExtension
**Runs as:** SYSTEM
> Restarts the IME service and kicks the EnterpriseMgmt scheduled task to force re-evaluation.
```powershell
#!ps
Stop-Service IntuneManagementExtension -Force
Start-Service IntuneManagementExtension
schtasks /Run /TN "Microsoft\Windows\EnterpriseMgmt\Schedule #3 created by enrollment" 2>$null
```

### Test-MSIProductCodePresent
**Runs as:** SYSTEM
> Generic template — checks whether a given MSI ProductCode is registered via the Windows Installer COM API. Swap in any GUID.
```powershell
#!ps
$Code = "<PRODUCT-CODE-GUID>"
try {
  $Installer = New-Object -ComObject WindowsInstaller.Installer
  $products = $Installer.ProductsEx("", "", 7)
  $found = $false
  foreach ($p in $products) { if ($p.ProductCode() -eq $Code) { $found = $true; break } }
  Write-Output ("MSI ProductCode present: " + $found + " - " + $Code)
} catch {
  Write-Output ("MSI check failed: " + $_.Exception.Message)
}
```

### Fix-SmartNotebook-Intune-Detection
**Runs as:** SYSTEM
> Clears Intune Win32App and GRS registry keys to force re-detection of SMART Notebook, then restarts IME and triggers AutoEnroll. Has a proper `Count -gt 5` guard on the GRS key check.
> Set `$AppID` to the target Win32App's Intune AppID.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$Path = "HKLM:\SOFTWARE\Microsoft\IntuneManagementExtension\Win32Apps"
$AppID = "<INTUNE_WIN32APP_APPID>"

$Users = (Get-ChildItem -Path "$Path").name | Where-Object {
   ($_ -like "*-*-*-*-*") -and ($_ -notlike "*00000000-0000-0000-0000-*")
}

foreach ($user in $Users) {
   $Name = $User -replace "HKEY_LOCAL_MACHINE","HKLM:"
   $UserID = $user.split("\")[-1]

   $Applications = Get-ChildItem -Path $Name | Where-Object {$_.name -like "*$($AppID)*"}
   foreach ($App in $Applications) {
       $AppName = $App -replace "HKEY_LOCAL_MACHINE","HKLM:"
       Write-Host "Removing App Key: $AppName"
       Remove-Item -Path $AppName -Recurse -Force -Verbose
   }

   $GRSPath = "HKLM:\SOFTWARE\Microsoft\IntuneManagementExtension\Win32Apps\$UserID\GRS"
   if (Test-Path $GRSPath) {
       $GRSes = Get-ChildItem -Path $GRSPath
       foreach ($GRS in $GRSes) {
           $GRSProps = $GRS | Get-ItemProperty
           $Count = $GRSProps.psobject.Properties.count
           if ($Count -gt 5) {
               $TotalKey = $GRSProps.psobject.Properties.name | Where-Object {$_ -like "*-*-*-*-*"}
               if ($TotalKey -like "*$($AppID)*") {
                   $PathToRemove = $GRS.name -replace "HKEY_LOCAL_MACHINE","HKLM:"
                   Write-Host "Removing GRS Key: $PathToRemove"
                   Remove-Item -Path $PathToRemove -Recurse -Force -Verbose
               }
           }
       }
   }
}

Write-Host "Restarting Intune Management Extension service..."
Get-Service -DisplayName "Microsoft Intune Management Extension" | Restart-Service -Verbose
Write-Host "Triggering Intune MDM AutoEnroll Sync..."
Start-Process "C:\Windows\System32\deviceenroller.exe" -ArgumentList "/c /AutoEnrollMDM"
```

### Uninstall-SmartNotebook-Full
**Runs as:** SYSTEM
> Full MSI-based uninstall with fallback: tries `msiexec /x`, falls back to repair-then-uninstall, last resort removes the WOW6432Node uninstall key. Output logged to `C:\Temp\SmartNotebook_FixDetect.txt`.
> Set `$GUID` to the target ProductCode.
```powershell
#!ps
$ErrorActionPreference = "SilentlyContinue"
$GUID   = "<SMART_NOTEBOOK_PRODUCTCODE_GUID>"
$OutDir = "C:\Temp"
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$Out    = Join-Path $OutDir "SmartNotebook_FixDetect.txt"
"SMART Notebook detection fix" | Set-Content $Out
("Timestamp: " + (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")) | Add-Content $Out
("ProductCode: " + $GUID) | Add-Content $Out

function Get-MSIStatus {
  $status = [PSCustomObject]@{ Present=$false; Name=$null; Version=$null; LocalPackage=$null; AssignType=$null }
  try {
    $ins = New-Object -ComObject WindowsInstaller.Installer
    foreach ($p in $ins.ProductsEx("", "", 7)) {
      if ($p.ProductCode() -eq $GUID) {
        $status.Present      = $true
        $status.Name         = $p.InstallProperty("ProductName")
        $status.Version      = $p.InstallProperty("VersionString")
        $status.LocalPackage = $p.InstallProperty("LocalPackage")
        $status.AssignType   = $p.InstallProperty("AssignmentType")
        break
      }
    }
  } catch { }
  return $status
}

$before = Get-MSIStatus
("Present before: " + $before.Present + "; Name=" + $before.Name + "; Version=" + $before.Version) | Add-Content $Out

if ($before.Present) {
  "Uninstalling via msiexec..." | Add-Content $Out
  $p = Start-Process -FilePath "msiexec.exe" -ArgumentList ("/x " + $GUID + " /qn /norestart") -Wait -PassThru
  ("msiexec exit code: " + $p.ExitCode) | Add-Content $Out
}

$mid = Get-MSIStatus
("Present after uninstall attempt: " + $mid.Present) | Add-Content $Out

if ($mid.Present -and $mid.LocalPackage -and (Test-Path -LiteralPath $mid.LocalPackage)) {
  "Uninstall still present; attempting repair from LocalPackage then uninstall..." | Add-Content $Out
  $repair = Start-Process -FilePath "msiexec.exe" -ArgumentList ('/i "' + $mid.LocalPackage + '" /qn REINSTALL=ALL REINSTALLMODE=vomus /norestart') -Wait -PassThru
  ("repair exit code: " + $repair.ExitCode) | Add-Content $Out
  $p2 = Start-Process -FilePath "msiexec.exe" -ArgumentList ("/x " + $GUID + " /qn /norestart") -Wait -PassThru
  ("second uninstall exit code: " + $p2.ExitCode) | Add-Content $Out
}

$after = Get-MSIStatus
("Present final: " + $after.Present) | Add-Content $Out

if ($after.Present) {
  "WARNING: product still registered; applying last-resort cleanup..." | Add-Content $Out
  $wowKey = "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\$GUID"
  if (Test-Path $wowKey) {
    Remove-Item -Path $wowKey -Recurse -Force -ErrorAction SilentlyContinue
  }
  if ($before.LocalPackage -and (Test-Path -LiteralPath $before.LocalPackage)) {
    Remove-Item -LiteralPath $before.LocalPackage -Force -ErrorAction SilentlyContinue
  }
}

Stop-Service IntuneManagementExtension -Force 2>$null
Start-Service IntuneManagementExtension 2>$null
schtasks /Run /TN "Microsoft\Windows\EnterpriseMgmt\Schedule #3 created by enrollment" 2>$null
Write-Output ("Report: " + $Out)
```

### Trace-SmartNotebook-GUID
**Runs as:** SYSTEM
> Diagnostic-only. Deep MSI audit for a ProductCode — Windows Installer COM, HKLM + HKU registry, cached MSI presence/size/date. Output to `C:\Temp\SmartNotebook_GUIDTrace.txt`.
```powershell
#!ps
$ErrorActionPreference = "SilentlyContinue"
$Code = "<SMART_NOTEBOOK_PRODUCTCODE_GUID>"
$OutDir = "C:\Temp"
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$Out = Join-Path $OutDir "SmartNotebook_GUIDTrace.txt"
"SMART Notebook MSI GUID trace" | Set-Content $Out
("ProductCode: " + $Code) | Add-Content $Out

try {
  $Installer = New-Object -ComObject WindowsInstaller.Installer
  $products  = $Installer.ProductsEx("", "", 7)
  $match     = $null
  foreach ($p in $products) { if ($p.ProductCode() -eq $Code) { $match = $p; break } }
  if ($null -ne $match) {
    ("Name: " + $match.InstallProperty("ProductName")) | Add-Content $Out
    ("Version: " + $match.InstallProperty("VersionString")) | Add-Content $Out
    ("LocalPackage: " + $match.InstallProperty("LocalPackage")) | Add-Content $Out
  } else {
    "Windows Installer registration not found via COM." | Add-Content $Out
  }
} catch { ("COM query failed: " + $_.Exception.Message) | Add-Content $Out }

foreach ($p in @(
  "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$Code",
  "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\$Code"
)) {
  if (Test-Path $p) {
    $props = Get-ItemProperty -Path $p
    ("Found: " + $p + " | " + $props.DisplayName + " v" + $props.DisplayVersion) | Add-Content $Out
  }
}

$hkuSids = Get-ChildItem Registry::HKEY_USERS -ErrorAction SilentlyContinue | Select-Object -ExpandProperty PSChildName
foreach ($sid in $hkuSids) {
  foreach ($sub in @(
    "Registry::HKEY_USERS\$sid\Software\Microsoft\Windows\CurrentVersion\Uninstall\$Code",
    "Registry::HKEY_USERS\$sid\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\$Code"
  )) {
    if (Test-Path $sub) {
      $props = Get-ItemProperty -Path $sub
      ("Found (HKU): " + $sub + " | " + $props.DisplayName) | Add-Content $Out
    }
  }
}
Write-Output ("GUID trace written to: " + $Out)
```

### Audit-SmartNotebook
**Runs as:** SYSTEM
> Minimal, comprehensive "before" snapshot before running a fix — registry, AppX, folders, shortcuts, services, processes, IME log — scoped to stay within SC output limits. Output to `C:\Temp\SmartNotebook_Audit_Min.txt`.
```powershell
#!ps
$ErrorActionPreference = "SilentlyContinue"
$OutDir = "C:\Temp"
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$OutFile = Join-Path $OutDir "SmartNotebook_Audit_Min.txt"
"SMART Notebook minimal audit" | Set-Content $OutFile
("Machine: " + $env:COMPUTERNAME) | Add-Content $OutFile

"== Uninstall keys ==" | Add-Content $OutFile
$regPaths = @(
    "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall",
    "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall",
    "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall",
    "HKCU:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
)
$regMatches = @()
foreach ($p in $regPaths) {
    if (Test-Path $p) {
        $regMatches += Get-ChildItem $p -ErrorAction SilentlyContinue | ForEach-Object {
            $props = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if ($props.DisplayName -and ($props.DisplayName -match '(?i)smart notebook')) {
                [PSCustomObject]@{ Name=$props.DisplayName; Version=$props.DisplayVersion }
            }
        }
    }
}
("Uninstall entries found: " + $regMatches.Count) | Add-Content $OutFile

"== Appx/MSIX packages ==" | Add-Content $OutFile
$appxCount = (Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)smart|notebook' -or $_.Publisher -match '(?i)smart' }).Count
("Count: " + $appxCount) | Add-Content $OutFile

"== Folder checks ==" | Add-Content $OutFile
foreach ($f in @(
    "C:\Program Files\SMART Technologies\SMART Notebook",
    "C:\Program Files (x86)\SMART Technologies\SMART Notebook",
    "C:\ProgramData\SMART Technologies"
)) { ("Exists: " + (Test-Path $f) + " - " + $f) | Add-Content $OutFile }

"== Services/Processes ==" | Add-Content $OutFile
$svcCount = (Get-Service -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)smart|notebook' -or $_.DisplayName -match '(?i)smart|notebook' }).Count
$procCount = (Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '(?i)smart|notebook' }).Count
("Services: " + $svcCount + " | Processes: " + $procCount) | Add-Content $OutFile

Write-Output ("Minimal audit written to: " + $OutFile)
```

### Sweep-SmartNotebook-MSI
**Runs as:** SYSTEM
> Enumerates all SMART/Notebook MSI registrations via COM. `$UninstallAll = $false` by default — safe to run as an audit first. Output to `C:\Temp\SmartNotebook_ResetDetect2.txt`.
```powershell
#!ps
$ErrorActionPreference = "SilentlyContinue"
$OutDir = "C:\Temp"; if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
$Out = Join-Path $OutDir "SmartNotebook_ResetDetect2.txt"
$UninstallAll = $false  # <-- change to $true to remove all matching MSI registrations
"SMART MSI sweep" | Set-Content $Out

$matches = @()
try {
  $ins = New-Object -ComObject WindowsInstaller.Installer
  foreach ($p in $ins.ProductsEx("", "", 7)) {
    $name = $p.InstallProperty("ProductName")
    if ($name -match '(?i)smart|notebook') {
      $matches += [PSCustomObject]@{
        Name = $name; Version = $p.InstallProperty("VersionString")
        ProductCode = $p.ProductCode(); Assignment = $p.InstallProperty("AssignmentType")
      }
    }
  }
} catch { ("COM query failed: " + $_.Exception.Message) | Add-Content $Out }

if ($matches.Count -gt 0) {
  foreach ($m in $matches) { (" - " + $m.Name + " v" + $m.Version + " [" + $m.ProductCode + "]") | Add-Content $Out }
} else { "No SMART/Notebook MSI registrations found." | Add-Content $Out }

if ($UninstallAll -and $matches.Count -gt 0) {
  foreach ($m in $matches) {
    $proc = Start-Process -FilePath "msiexec.exe" -ArgumentList ("/x " + $m.ProductCode + " /qn /norestart") -Wait -PassThru
    ("Uninstalled " + $m.ProductCode + " exit code: " + $proc.ExitCode) | Add-Content $Out
  }
}

Stop-Service IntuneManagementExtension -Force 2>$null
Start-Service IntuneManagementExtension 2>$null
$tasks = Get-ScheduledTask -TaskPath "\Microsoft\Windows\EnterpriseMgmt\" -ErrorAction SilentlyContinue
foreach ($t in $tasks) { try { Start-ScheduledTask -TaskName $t.TaskName -TaskPath $t.TaskPath } catch {} }
Write-Output ("Report: " + $Out)
```

---

## 5. Network

### Get-NetworkAdapters
**Runs as:** Either
> All network adapters with status, MAC, and link speed.
```powershell
#!ps
Get-NetAdapter | Select-Object Name, InterfaceDescription, Status, MacAddress, LinkSpeed | Format-Table -AutoSize
```

### Reset-Winsock
**Runs as:** SYSTEM
> Resets the Winsock catalog. Requires reboot to fully apply.
```powershell
#!ps
netsh winsock reset
```

### Reset-WinHTTPProxy
**Runs as:** SYSTEM
> Resets the WinHTTP proxy configuration.
```powershell
#!ps
netsh winhttp reset proxy
```

### Reset-DNS
**Runs as:** SYSTEM
> Flushes and re-registers DNS.
```powershell
#!ps
ipconfig /flushdns
ipconfig /registerdns
```

### Force-GPUpdate-Computer
**Runs as:** SYSTEM
> Forces a computer-side Group Policy update.
```powershell
#!ps
gpupdate /target:computer /force
```

### Stop-StuckGPScript
**Runs as:** SYSTEM
> Kills any hung `gpscript` processes.
```powershell
#!ps
Get-WmiObject Win32_Process | Where-Object { $_.CommandLine -match 'gpscript' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
```

### Disable-WiFiAdapter
**Runs as:** SYSTEM
⚠️ Verify the adapter name first with `Get-NetworkAdapters` — this assumes it's literally named "Wi-Fi".
> Disables the Wi-Fi adapter.
```powershell
#!ps
Disable-NetAdapter -Name "$AdapterName" -Confirm:$false
```

### Remove-WLANProfile
**Runs as:** SYSTEM
> Deletes a saved wireless profile and disconnects.
```powershell
#!ps
$ProfileName = "<SSID_NAME>"
netsh wlan delete profile name="$ProfileName"
netsh wlan disconnect
```

### Get-GPResultReport
**Runs as:** SYSTEM
> Outputs a Resultant Set of Policy HTML report to `C:\Temp\gpresult.html` — retrieve via the SC file browser.
```powershell
#!ps
if (-not (Test-Path "C:\Temp")) { New-Item -Path "C:\Temp" -ItemType Directory | Out-Null }
gpresult /h "C:\Temp\gpresult.html" /f
```

### Restart-NetworkServices
**Runs as:** SYSTEM
> Full network stack recovery: restarts 6 core services, flushes DNS, resets WinHTTP proxy, bounces the first active NIC, forces a computer-side gpupdate.
```powershell
#!ps
$svcList = 'Netlogon','Dnscache','NlaSvc','Netprofm','LanmanWorkstation','LanmanServer'
foreach ($s in $svcList) { try { Restart-Service -Name $s -Force -ErrorAction SilentlyContinue } catch {} }
ipconfig /flushdns | Out-Null
ipconfig /registerdns | Out-Null
netsh winhttp reset proxy | Out-Null
$nic = Get-NetAdapter | Where-Object { $_.Status -eq 'Up' -and $_.HardwareInterface } | Sort-Object ifIndex | Select-Object -First 1
if ($nic) {
    Disable-NetAdapter -Name $nic.Name -Confirm:$false
    Start-Sleep -Seconds 3
    Enable-NetAdapter -Name $nic.Name -Confirm:$false
}
try { gpupdate /target:computer /force /wait:30 | Out-Null } catch {}
```

---

## 6. Services & Logon Pipeline

### Restart-Explorer
**Runs as:** User
⚠️ `explorer.exe` is a per-user process — running this as SYSTEM restarts SYSTEM's own (invisible) Explorer instance, not the logged-in user's desktop. Must run in the user's session.
> Kills zombie Explorer and starts fresh, plus ShellExperienceHost/sihost if needed — a "soft reboot" of the desktop shell.
```powershell
#!ps
Get-Process explorer -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Process explorer.exe
$seh = "$env:windir\SystemApps\ShellExperienceHost_cw5n1h2txyewy\ShellExperienceHost.exe"
if (Test-Path $seh) { Start-Process $seh -ErrorAction SilentlyContinue }
$sih = "$env:windir\System32\sihost.exe"
if (Test-Path $sih) { Start-Process $sih -ErrorAction SilentlyContinue }
```

### Reboot-Taskbar
**Runs as:** User
> Simple alternative to the above — kills `explorer.exe`; it restarts itself automatically.
```cmd
#!cmd
taskkill /IM explorer.exe /F
```

### Restart-LogonPipelineServices
**Runs as:** SYSTEM
> Restarts services that commonly stall logon (Group Policy, AppX, WMI, NLA, DNS). Lighter/first-try version — see Restart-CriticalServices below if this doesn't resolve it.
```powershell
#!ps
$servicesToRestart = @('gpsvc','AppXSvc','AppReadiness','DsmSvc','StateRepository','Winmgmt','NlaSvc','Dnscache')
foreach ($svc in $servicesToRestart) {
  try {
    Restart-Service -Name $svc -Force -ErrorAction Stop
    Write-Output ("Restarted service: {0}" -f $svc)
  } catch {
    Write-Output ("Skipped {0}: {1}" -f $svc, $_.Exception.Message)
  }
}
```

### Restart-CriticalServices
**Runs as:** SYSTEM
⚠️ Heavier than the above — includes RpcSs and TermService. Use only when the lighter list doesn't resolve the issue.
> Restarts core services that can hang the logon pipeline.
```powershell
#!ps
$critical = @('ProfSvc','gpsvc','LanmanWorkstation','LanmanServer','RpcSs','TermService','Winmgmt')
foreach ($svc in $critical) {
    try {
        Restart-Service -Name $svc -Force -ErrorAction Stop
        Write-Host "Restarted: $svc"
    } catch {
        Write-Host "Skipped $svc: $($_.Exception.Message)"
    }
}
```

### Disable-AppReadinessDsmSvc
**Runs as:** SYSTEM
⚠️ **Diagnostic test only** — not a permanent fix. Re-enable (`Set-Service -StartupType Automatic`) after testing, and reboot.
> Disables AppReadiness and Device Setup Manager as a test fix for slow logon.
```powershell
#!ps
Set-Service  -Name AppReadiness -StartupType Disabled
Stop-Service -Name DsmSvc -Force -ErrorAction SilentlyContinue
Set-Service  -Name DsmSvc -StartupType Disabled
Write-Output "Disabled AppReadiness and DsmSvc for test. Reboot next."
```

### Suppress-VerboseLogonMessages
**Runs as:** SYSTEM
> Removes the VerboseStatus key and sets DisableStatusMessages to suppress "Please wait..." logon screen text.
```powershell
#!ps
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process -Force
$regPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System"
if (Test-Path "$regPath\verbosestatus") {
    Remove-ItemProperty -Path $regPath -Name "verbosestatus" -Force
}
Set-ItemProperty -Path $regPath -Name "DisableStatusMessages" -Value 1 -Type DWord
```

### Set-AutoAdminLogonFlag
**Runs as:** SYSTEM
> Sets just the AutoAdminLogon flag without credentials. Incomplete alone — see the full autologon commands in [Kiosk / Assigned Access](#14-kiosk--assigned-access) for credentials.
```powershell
#!ps
$winlogon = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'
New-ItemProperty -Path $winlogon -Name AutoAdminLogon -Value '1' -PropertyType String -Force | Out-Null
Write-Host "AutoAdminLogon set to 1."
```

### Restart-ProfSvc
**Runs as:** SYSTEM
> Restarts the User Profile Service.
```powershell
#!ps
Restart-Service ProfSvc -Force
```

### Restart-LSM
**Runs as:** SYSTEM
> Restarts the Local Session Manager service.
```powershell
#!ps
Restart-Service -Name LSM -Force
```

### Stop-CommonBootBlockers
**Runs as:** SYSTEM
⚠️ Kills `dwm` and `smss` — this can crash the current session. Use only as a targeted diagnostic, not routine maintenance.
> Kills a set of processes commonly implicated in boot/logon hangs.
```powershell
#!ps
$procs = 'AppXDeploymentServer','smss','dwm','ShellExperienceHost','HPCommRecovery','TouchpointAnalyticsClientService'
foreach ($p in $procs) {
    Get-Process -Name $p -ErrorAction SilentlyContinue | Stop-Process -Force
}
```

---

## 7. Boot / LSM Hang Investigation

### Diagnose-LSM-Hang-Quick
**Runs as:** SYSTEM
> Fast, ScreenConnect-friendly LSM hang diagnostic — everything to console, no files written. Boot perf events, PnP/UMDF errors, WLAN warnings, LSM/Winlogon events, HID device health, credential providers. Run this first.
```powershell
#!ps
$ErrorActionPreference = 'SilentlyContinue'
function Hdr($t){ Write-Output ""; Write-Output "=== $t ===" }
function Short($s,$n=160){ if([string]::IsNullOrEmpty($s)){return ""}; if($s.Length -le $n){$s}else{$s.Substring(0,$n)+' …'} }
function GetEvents($log,[int[]]$ids){
  try{
    $fh=@{LogName=$log;StartTime=$start;EndTime=$end}
    if($ids -and $ids.Count){$fh.Id=$ids}
    Get-WinEvent -FilterHashtable $fh -ErrorAction Stop
  }catch{ @() }
}
Write-Output "===== BEGIN LSM QUICK DIAG ====="
$os = Get-CimInstance Win32_OperatingSystem
$boot = $os.LastBootUpTime
$uptime = (Get-Date) - $boot
$mins = [math]::Max([int]$uptime.TotalMinutes, 5)
$WindowMins = [math]::Min($mins, 45)
$start = $boot; $end = $boot.AddMinutes($WindowMins)
Write-Output ("Machine: {0} | OS: {1} {2} | Boot: {3:u} | Uptime: {4:dd}d {4:hh}h {4:mm}m" -f $env:COMPUTERNAME,$os.Caption,$os.Version,$boot,$uptime)

Hdr "Boot Performance (Diag-Perf 100/101/103)"
$dp = GetEvents 'Microsoft-Windows-Diagnostics-Performance/Operational' (100,101,103)
if(!$dp){ Write-Output "No boot-performance events in window." } else {
  $dp103 = $dp | Where-Object Id -eq 103
  if($dp103){
    Write-Output ("Service delays (Event 103): {0}" -f $dp103.Count)
    $svc = foreach($e in $dp103){ $m=$e.Message; if($m -match 'Service Name:\s*([^;\r\n]+)'){ $matches[1].Trim() } else { Short $m 80 } }
    $svc | Group-Object | Sort-Object Count -desc | Select-Object -First 7 | ForEach-Object { Write-Output ("{0}  (x{1})" -f $_.Name,$_.Count) }
  } else { Write-Output "No 103 service delays found." }
}

Hdr "Device/Driver Issues near Boot"
$k219 = GetEvents 'System' 219
if($k219){ Write-Output ("Kernel-PnP 219 driver-load failures: {0}" -f $k219.Count) } else { Write-Output "No Kernel-PnP 219 errors in window." }

Hdr "WLAN-AutoConfig (errors/warnings)"
$wlan = GetEvents 'Microsoft-Windows-WLAN-AutoConfig/Operational' $null | Where-Object { $_.Level -le 3 }
if($wlan){ $wlan | Select-Object -First 5 | ForEach-Object { Write-Output ("[{0:t}] {1}" -f $_.TimeCreated, (Short $_.Message 150)) } }
else { Write-Output "No WLAN AutoConfig warnings/errors in window." }

Hdr "Local Session Manager / Winlogon"
$lsm = GetEvents 'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational' $null | Where-Object { $_.Level -le 3 }
$wlg = GetEvents 'Microsoft-Windows-Winlogon/Operational' $null | Where-Object { $_.Level -le 3 }
if($lsm){ Write-Output ("LSM warn/error: {0}" -f $lsm.Count) } else { Write-Output "No LSM warnings/errors." }
if($wlg){ Write-Output ("Winlogon warn/error: {0}" -f $wlg.Count) } else { Write-Output "No Winlogon warnings/errors." }

Hdr "HID (Touch/Inputs) device health"
$hid = Get-PnpDevice -Class HIDClass -ErrorAction SilentlyContinue
if($hid){
  $bad = $hid | Where-Object { $_.Status -ne 'OK' -or ($_.ProblemCode -as [int]) -gt 0 }
  if($bad){ $bad | Select-Object -First 8 | ForEach-Object { Write-Output ("{0} | {1} | ProblemCode={2}" -f ($_.Status), (Short $_.FriendlyName 60), ($_.ProblemCode)) } }
  else { Write-Output "All HID devices report OK." }
}

Hdr "Credential Providers (GUID : Name)"
$cpKey = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Authentication\Credential Providers'
if(Test-Path $cpKey){
  Get-ChildItem $cpKey -ErrorAction SilentlyContinue | ForEach-Object {
      $name = (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).'(Default)'
      Write-Output ("{0} : {1}" -f $_.PSChildName, ($name -as [string]))
  }
}
Write-Output "===== END LSM QUICK DIAG ====="
```

### Collect-LSM-HangBundle
**Runs as:** SYSTEM
> Full diagnostic bundle for offline review: 8 event-log channels as `.evtx`, focused CSVs, gpresult HTML, auto-start services, credential providers, pending-reboot state, disk/volume health — all zipped to `C:\Temp\LSMhang\`.
```powershell
#!ps
$ErrorActionPreference = 'SilentlyContinue'
$dir = 'C:\Temp\LSMhang'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$sys = @{
  ComputerName = $env:COMPUTERNAME
  OS           = (Get-CimInstance Win32_OperatingSystem).Caption
  LastBoot     = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
  DomainJoined = (Get-CimInstance Win32_ComputerSystem).PartOfDomain
}
$sys | ConvertTo-Json | Out-File "$dir\00-System.json" -Encoding utf8
$boot = [datetime]$sys.LastBoot
$since = $boot.AddMinutes(-15)

$targets = @(
  'System','Application',
  'Microsoft-Windows-Diagnostics-Performance/Operational',
  'Microsoft-Windows-GroupPolicy/Operational',
  'Microsoft-Windows-Winlogon/Operational',
  'Microsoft-Windows-User Profile Service/Operational',
  'Microsoft-Windows-TerminalServices-LocalSessionManager/Operational',
  'Microsoft-Windows-TaskScheduler/Operational'
)
$available = (Get-WinEvent -ListLog * | Select-Object -ExpandProperty LogName)
foreach ($log in $targets) {
  if ($available -contains $log) {
    $safe = ($log -replace '[\\/ ]','_')
    wevtutil epl "$log" "$dir\EVT-$safe.evtx"
  }
}

function Save-EventsCsv {
  param($Log,$Ids,$Path)
  try {
    Get-WinEvent -FilterHashtable @{LogName=$Log; Id=$Ids; StartTime=$since} |
      Select-Object TimeCreated, Id, ProviderName, LevelDisplayName, Message |
      Sort-Object TimeCreated | Export-Csv -NoTypeInformation -Encoding UTF8 -Path $Path
  } catch {}
}
Save-EventsCsv -Log 'Microsoft-Windows-Diagnostics-Performance/Operational' -Ids 100,101,102,103 -Path "$dir\DiagPerf-100-103.csv"
Save-EventsCsv -Log 'System' -Ids (7000..7012 + 7030..7036 + 7045) -Path "$dir\SCM-ServiceIssues.csv"

gpresult /h "$dir\gpresult.html" /f | Out-Null

Get-CimInstance Win32_Service | Where-Object { $_.StartMode -eq 'Auto' } |
  Select-Object Name, DisplayName, State, StartName, StartMode, PathName |
  Sort-Object State, Name | Export-Csv "$dir\Services-Auto.csv" -NoTypeInformation -Encoding UTF8

$cpOut = @()
$cpKeys = Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Authentication\Credential Providers' -ErrorAction SilentlyContinue
foreach ($k in $cpKeys) {
  $clsid = $k.PSChildName
  $dll = (Get-ItemProperty "HKLM:\SOFTWARE\Classes\CLSID\{$clsid}\InprocServer32" -ErrorAction SilentlyContinue).'(default)'
  $cpOut += [pscustomobject]@{ CLSID=$clsid; Dll=$dll }
}
$cpOut | Export-Csv "$dir\CredentialProviders.csv" -NoTypeInformation -Encoding UTF8

$pending = [ordered]@{
  CBS_RebootPending_Key = Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending'
  WU_RebootRequired_Key = Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
  PendingXmlExists      = Test-Path 'C:\Windows\WinSxS\pending.xml'
}
$pending | ConvertTo-Json | Out-File "$dir\PendingState.json" -Encoding utf8

Get-Volume | Select-Object DriveLetter, FileSystem, HealthStatus, SizeRemaining, Size | Export-Csv "$dir\Volumes.csv" -NoTypeInformation -Encoding UTF8
Get-Disk | Select-Object Number, FriendlyName, OperationalStatus, HealthStatus, BusType | Export-Csv "$dir\Disks.csv" -NoTypeInformation -Encoding UTF8

$zip = Join-Path $dir ("LSMhang-$env:COMPUTERNAME-{0:yyyyMMdd-HHmmss}.zip" -f (Get-Date))
Compress-Archive -Path "$dir\*" -DestinationPath $zip -Force
Write-Host "Bundle created: $zip"
```

### Set-HPServices-DelayedAuto
**Runs as:** SYSTEM
> The conservative, production-safe LSM-hang test fix: disables HP Comm Recover and any SECOMN-like service, and sets the HP HSA/telemetry stack to **Delayed Auto** (rather than fully disabling — keeps the services, just reduces boot pressure). Also enables the Diagnostics-Performance event channel so the next boot is captured.
```powershell
#!ps
function Set-DelayedAutoStart($name) { sc.exe config "$name" start= delayed-auto | Out-Null }

Stop-Service -Name 'HP Comm Recover' -Force -ErrorAction SilentlyContinue
Set-Service  -Name 'HP Comm Recover' -StartupType Disabled

$hpServices = @('HPAppHelperCap','HPAudioAnalytics','HPDiagsCap','HPNetworkCap','HPSysInfoCap','HpTouchpointAnalyticsService')
foreach ($s in $hpServices) {
  try {
    Set-Service -Name $s -StartupType Automatic
    Set-DelayedAutoStart $s
    Write-Host "Set Delayed Auto: $s"
  } catch { Write-Host "Skipped $s: $_" }
}

Get-Service | Where-Object { $_.DisplayName -match 'SECOMN' -or $_.Name -match 'SECOMN' } | ForEach-Object {
  Stop-Service -Name $_.Name -Force -ErrorAction SilentlyContinue
  Set-Service  -Name $_.Name -StartupType Disabled
}

wevtutil sl "Microsoft-Windows-Diagnostics-Performance/Operational" /e:true
Write-Host "Done. Reboot to test."
```

### Enable-DiagPerfEventChannel
**Runs as:** SYSTEM
> Enables the Diagnostics-Performance event channel so boot timing events (100/101/103) are captured before the next reboot.
```powershell
#!ps
wevtutil sl "Microsoft-Windows-Diagnostics-Performance/Operational" /e:true
```

### Start-WPRBootTrace
**Runs as:** SYSTEM
⚠️ **Fragment** — no capture/stop/export step included. You must manually run `wpr -stop <output.etl>` after the reboot you're tracing, then analyze in WPA.
> Enables the paging executive and starts a Windows Performance Recorder boot trace.
```powershell
#!ps
wpr -disablepagingexecutive on
wpr -start Boot -filemode
```

---

## 8. System Repair

### Repair-System-SFC-DISM
**Runs as:** SYSTEM
⚠️ `chkdsk C:` schedules for next reboot — it will not run live.
> Full system file and image repair combo.
```powershell
#!ps
chkdsk C: /f /r
sfc /scannow
DISM /Online /Cleanup-Image /RestoreHealth
```

### Repair-AppX
**Runs as:** User
⚠️ `Get-AppXPackage` without `-AllUsers` returns packages for the **calling context**. Run this as the affected user (not SYSTEM) to actually fix their Start Menu/UWP apps.
> Re-registers all installed AppX packages. Fixes broken Start Menu / UWP apps.
```powershell
#!ps
Get-AppXPackage | ForEach-Object { Add-AppxPackage -DisableDevelopmentMode -Register "$($_.InstallLocation)\AppXManifest.xml" }
```

### Start-AutomaticRepair
**Runs as:** SYSTEM
⚠️ Fragment — this cmdlet requires WinRE context and may not exist/work when invoked from a normal ScreenConnect session.
> Triggers Windows Automatic Repair.
```powershell
#!ps
Start-AutomaticRepair
```

### Clear-EdgeCache-Legacy
**Runs as:** SYSTEM
⚠️ **Legacy path** — this is the pre-Chromium Edge cache location. For current (Chromium) Edge, use `Clear-EdgeCookies-AllUsers` below instead.
> Removes cache files from the old pre-Chromium Edge cache path.
```powershell
#!ps
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process -Force
Remove-Item -Path "$env:LOCALAPPDATA\Packages\Microsoft.MicrosoftEdge_*\AC\#!001\MicrosoftEdge\Cache\*" -Recurse -Force
```

### Clear-EdgeCookies-AllUsers ⭐ Flagship
**Runs as:** SYSTEM
> Multi-channel (Stable/Beta/Dev/Canary), multi-profile, multi-user Edge cookie and site-data wipe. Stops Edge first, builds the profile list from registry + `C:\Users`, deletes cookie DB files and site-data dirs, reports a summary.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
$ErrorActionPreference = 'SilentlyContinue'

Get-Process -Name msedge, msedgewebview2 -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 500

$excludedNames = @('Public','Default','Default User','All Users','WDAGUtilityAccount')
$profilePaths = @()
try {
    Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' | ForEach-Object {
        $p = (Get-ItemProperty $_.PSPath).ProfileImagePath
        if ($p -and (Test-Path $p)) { $profilePaths += $p }
    }
} catch {}
try {
    Get-ChildItem 'C:\Users' -Directory | ForEach-Object {
        if ($excludedNames -notcontains $_.Name) { $profilePaths += $_.FullName }
    }
} catch {}
$profilePaths = $profilePaths |
    Where-Object { $_ -and (Test-Path $_) } |
    Where-Object { ($excludedNames | ForEach-Object { $_.ToLower() }) -notcontains (Split-Path $_ -Leaf).ToLower() } |
    Sort-Object -Unique
if (-not $profilePaths) { Write-Host "No user profiles found. Nothing to do."; exit 0 }

$channels = @(
  'Microsoft\Edge\User Data', 'Microsoft\Edge Beta\User Data',
  'Microsoft\Edge Dev\User Data', 'Microsoft\Edge SxS\User Data'
)
$siteDataDirs = @('Storage','Local Storage','IndexedDB','Service Worker','Session Storage')

[int]$profilesTouched = 0; [int]$cookieFilesDeleted = 0; [int]$siteDirsCleared = 0
foreach ($userRoot in $profilePaths) {
    foreach ($channel in $channels) {
        $userDataRoot = Join-Path (Join-Path $userRoot 'AppData\Local') $channel
        if (-not (Test-Path $userDataRoot)) { continue }
        Get-ChildItem $userDataRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $profilePath = $_.FullName
            $networkPath = Join-Path $profilePath 'Network'
            $touchedThisProfile = $false
            if (Test-Path $networkPath) {
                $cookieFiles = Get-ChildItem $networkPath -Filter 'Cookies*' -File -ErrorAction SilentlyContinue
                foreach ($f in $cookieFiles) {
                    try {
                        attrib -R $f.FullName 2>$null
                        Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop
                        $cookieFilesDeleted++; $touchedThisProfile = $true
                    } catch {}
                }
            }
            foreach ($dirName in $siteDataDirs) {
                $dirPath = Join-Path $profilePath $dirName
                if (Test-Path $dirPath) {
                    try {
                        Remove-Item $dirPath -Recurse -Force -ErrorAction Stop
                        $siteDirsCleared++; $touchedThisProfile = $true
                    } catch {}
                }
            }
            if ($touchedThisProfile) { $profilesTouched++ }
        }
    }
}
Write-Host "----- Summary -----"
Write-Host "Profiles touched      : $profilesTouched"
Write-Host "Cookie files deleted  : $cookieFilesDeleted"
Write-Host "Site-data dirs cleared: $siteDirsCleared"
```

---

## 9. Devices & Drivers

### Get-PnpProblems
**Runs as:** Either
> All PnP devices with a non-zero problem code.
```powershell
#!ps
Get-PnpDevice | Where-Object { $_.ProblemCode -gt 0 } | Select-Object Class, FriendlyName, InstanceId, ProblemCode
```

### Get-USBDevices
**Runs as:** Either
> All USB-class PnP devices and status.
```powershell
#!ps
Get-PnpDevice -Class USB | Select-Object Status, Class, FriendlyName, InstanceId
```

### Get-MediaDevices
**Runs as:** Either
> All media/audio PnP devices with status.
```powershell
#!ps
Get-PnpDevice -Class Media | Format-Table Status, Class, FriendlyName, InstanceId
```

### Get-AudioDrivers
**Runs as:** Either
> Installed audio/Synaptics driver versions via WMI.
```powershell
#!ps
Get-WmiObject Win32_PnPSignedDriver | Where-Object { $_.DeviceClass -eq 'MEDIA' } | Select-Object DeviceName, DriverVersion, DriverProviderName, DriverDate | Format-Table -AutoSize
```

### Get-SynapticsDriverVersion
**Runs as:** Either
> Synaptics driver version specifically.
```powershell
#!ps
Get-WmiObject Win32_PnPSignedDriver | Where-Object { $_.DeviceName -like '*Synaptics*' } | Select-Object DeviceName, DriverVersion, DriverProviderName
```

### Get-IntelDrivers
**Runs as:** Either
> All Intel-signed drivers.
```powershell
#!ps
Get-WmiObject Win32_PnPSignedDriver |
  Where-Object { $_.DriverProviderName -match 'Intel' } |
  Sort-Object DeviceName |
  Select-Object DeviceName, DriverProviderName, DriverVersion, DriverDate
```

### Get-DriverByInstanceId
**Runs as:** Either
> Template — look up driver provider, version, and INF path for specific hardware IDs. Swap in the InstanceId patterns you're chasing.
```powershell
#!ps
$ids = @(
  '<INSTANCE_ID_PATTERN_1>',
  '<INSTANCE_ID_PATTERN_2>'
)
foreach($pattern in $ids){
  $devs = Get-PnpDevice | Where-Object { $_.InstanceId -like "$pattern*" }
  foreach($d in $devs){
    $props = @{
      DriverProvider = (Get-PnpDeviceProperty -InstanceId $d.InstanceId -KeyName 'DEVPKEY_Device_DriverProvider' -ErrorAction SilentlyContinue).Data
      DriverVersion  = (Get-PnpDeviceProperty -InstanceId $d.InstanceId -KeyName 'DEVPKEY_Device_DriverVersion'  -ErrorAction SilentlyContinue).Data
    }
    [pscustomobject]@{ InstanceId=$d.InstanceId; Status=$d.Status; Class=$d.Class } + $props | Format-Table
  }
}
```

### Get-GoGuardianStatus
**Runs as:** Either
> Dual-vector audit: checks the GoGuardian app (registry) AND the Edge extension across all users/profiles.
```powershell
#!ps
$regPaths = @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
    "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
)
$app = $regPaths | ForEach-Object { Get-ItemProperty $_ -ErrorAction SilentlyContinue } | Where-Object { $_.DisplayName -like "*GoGuardian*" }
if ($app) {
    Write-Host "[APP] GoGuardian FOUND" -ForegroundColor Green
    $app | Select-Object DisplayName, DisplayVersion, InstallLocation | Format-List
} else { Write-Host "[APP] GoGuardian NOT found" -ForegroundColor Yellow }

$ggExtId = "jelgkbopbbiaihpoaofijlfjdlgmgoif"
$found = @()
Get-ChildItem "C:\Users" -Directory | ForEach-Object {
    $extPath = "$($_.FullName)\AppData\Local\Microsoft\Edge\User Data"
    if (Test-Path $extPath) {
        Get-ChildItem $extPath -Directory | Where-Object { $_.Name -like "Profile*" -or $_.Name -eq "Default" } | ForEach-Object {
            $ggPath = "$($_.FullName)\Extensions\$ggExtId"
            if (Test-Path $ggPath) {
                $found += [PSCustomObject]@{ User = $_.Parent.Parent.Parent.Name; Profile = $_.Name; ExtPath = $ggPath }
            }
        }
    }
}
if ($found) { Write-Host "`n[EXT] GoGuardian Edge Extension FOUND" -ForegroundColor Green; $found | Format-Table -AutoSize }
else { Write-Host "`n[EXT] GoGuardian Edge Extension NOT found" -ForegroundColor Yellow }
```

### Add-GoGuardianLicense
**Runs as:** SYSTEM
⚠️ **Forces an immediate reboot** with no warning/delay.
> Adds the GoGuardian license registry key.
```cmd
#!cmd
reg add "HKLM\SOFTWARE\Policies\GoGuardian" /f & reg add "HKLM\SOFTWARE\Policies\GoGuardian" /v LicenseTag /t REG_SZ /d "<LICENSE_NUMBER>" /f & reg add "HKLM\SOFTWARE\Policies\GoGuardian" /v MinimizeToSystemTray /t REG_SZ /d "true" /f & reg add "HKLM\SOFTWARE\Policies\GoGuardian" /v StartMinimizedToSystemTray /t REG_SZ /d "true" /f & shutdown /r /f /t 0
```

### Enable-Touchscreen
**Runs as:** SYSTEM
> Re-enables a disabled touchscreen HID driver.
```powershell
#!ps
Get-PnpDevice -Class 'HIDClass' | Where-Object {$_.FriendlyName -like '*touch screen*'} | Enable-PnpDevice -Confirm:$false
```

---

## 10. Audio

### Get-AudioDevice
**Runs as:** User
⚠️ Requires the `AudioDeviceCmdlets` module and an interactive audio session — no meaningful result under SYSTEM.
> Lists all audio devices with their index numbers.
```powershell
#!ps
Get-AudioDevice -list
```

### Set-AudioDevice
**Runs as:** User
> Sets a specific audio device as active output by index. Run `Get-AudioDevice` first for the index.
```cmd
#!cmd
Powershell -command "Set-AudioDevice -Index $Index"
```

### Set-AudioVolume-100
**Runs as:** User
> Sets playback volume to 100%.
```powershell
#!ps
Set-AudioDevice -PlaybackVolume 100
```

### Disable-AudioEnhancements-AllDevices
**Runs as:** SYSTEM
> Disables audio enhancements for every playback device via registry (`FxProperties` GUID set to 0). Append `Restart-Service AudioSrv -Force` to apply without a reboot.
```powershell
#!ps
$basePath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio\Render"
$enhancementProperty = "{f1f67c9b-4f52-40f7-82a0-89e58c06b6c2},0"
$deviceKeys = Get-ChildItem -Path $basePath
foreach ($device in $deviceKeys) {
    $fxPath = Join-Path -Path $device.PSPath -ChildPath "FxProperties"
    if (Test-Path $fxPath) {
        try {
            Set-ItemProperty -Path $fxPath -Name $enhancementProperty -Value 0 -Force
            Write-Host "Disabled enhancements for device: $($device.PSChildName)"
        } catch {
            Write-Warning ('Failed to update {0}: {1}' -f $device.PSChildName, $_)
        }
    }
}
# Restart-Service AudioSrv -Force   # <-- uncomment to apply without reboot
```

### Restart-AudioServices
**Runs as:** SYSTEM
> Restarts the core audio services.
```powershell
#!ps
Restart-Service AudioSrv -Force
Restart-Service AudioEndpointBuilder -Force
```

### Test-SynapticsAppxPackage
**Runs as:** Either
> Checks whether the Synaptics Audio Controls AppX package is present.
```powershell
#!ps
Get-AppxPackage -AllUsers *Synaptics* | Where-Object { $_.PackageFamilyName -like 'SynapticsIncorporate.AudioControls*' }
```

### Fix-AudioEndpointDevice
**Runs as:** SYSTEM
> Removes and force-rediscovers audio endpoint devices (`SWD\MMDEVAPI*` using `audioendpoint.inf`). Logged to `C:\ProgramData\AudioEndpointFixLog.txt`.
```powershell
#!ps
function Log {
    param([string]$msg)
    Write-Host $msg
    Add-Content -Path "$env:ProgramData\AudioEndpointFixLog.txt" -Value "$(Get-Date -Format 'u') - $msg"
}
Log "[Audit] Searching for audio endpoint devices using audioendpoint.inf..."
$AudioEndpoints = Get-PnpDevice | Where-Object { $_.InstanceId -like "SWD\MMDEVAPI*" -and $_.Driver -eq "audioendpoint.inf" }
if ($AudioEndpoints.Count -eq 0) {
    Log "No audioendpoint.inf devices found. Nothing to reinstall."
} else {
    foreach ($device in $AudioEndpoints) {
        try {
            Log "Removing device: $($device.InstanceId)"
            Remove-PnpDevice -InstanceId $device.InstanceId -Confirm:$false
        } catch { Log "Failed to remove device: $($device.InstanceId)" }
    }
    Log "Rescanning for hardware changes..."
    try { Get-PnpDevice -PresentOnly | Out-Null; Log "Scan complete." } catch { Log "Hardware rescan failed." }
}
Log "[Complete] Review log at C:\ProgramData\AudioEndpointFixLog.txt"
```

### Diagnose-SynapticsAudio
**Runs as:** SYSTEM
> Multi-step Synaptics audio triage: driver audit, old-driver removal via `pnputil`, `audioendpoint.inf` block check, AppLocker audit-mode merge, Synaptics AppX check. In-memory `$Log` array output — preferred for ScreenConnect output capture over writing straight to console.
```powershell
#!ps
$Log = @()
$Log += "[Audit] Checking installed audio drivers..."
$AudioDrivers = Get-WmiObject Win32_PnPSignedDriver | Where-Object { $_.DeviceClass -eq "MEDIA" -and $_.DeviceName -like "*Audio*" }
foreach ($driver in $AudioDrivers) { $Log += "Found: $($driver.DeviceName) - $($driver.InfName) - v$($driver.DriverVersion)" }

$Log += "[Cleanup] Removing outdated Synaptics drivers..."
foreach ($driver in $AudioDrivers) {
    if ($driver.DeviceName -like "*Synaptics*" -and $driver.DriverVersion -lt "$MinimumAcceptableVersion") {
        try { pnputil /delete-driver $driver.InfName /uninstall /force | Out-Null; $Log += "Removed: $($driver.InfName)" }
        catch { $Log += "Failed to remove: $($driver.InfName)" }
    }
}

$Log += "[Policy Check] Checking for audioendpoint.inf block..."
try {
    $BlockedEvents = Get-WinEvent -LogName "Microsoft-Windows-Kernel-PnP/Configuration" | Where-Object { $_.Id -eq 402 -and $_.Message -like "*audioendpoint.inf*" }
    $Log += if ($BlockedEvents) { "audioendpoint.inf is blocked by policy." } else { "audioendpoint.inf is NOT blocked." }
} catch { $Log += "Could not access Kernel-PnP event log." }

$Log += "[AppLocker] Enabling audit mode..."
try {
    $Policy = Get-AppLockerPolicy -Local
    Set-AppLockerPolicy -PolicyObject $Policy -Merge -ErrorAction SilentlyContinue
    $Log += "AppLocker audit mode enabled."
} catch { $Log += "Failed to enable AppLocker audit mode." }

$SynApp = Get-AppxPackage -AllUsers *Synaptics* | Where-Object { $_.PackageFamilyName -like "SynapticsIncorporate.AudioControls*" }
$Log += if (-not $SynApp) { "Synaptics AppX package not found. Reinstall may be needed manually." } else { "Synaptics AppX package installed: $($SynApp.PackageFamilyName)" }

$Log | Out-String
```

---

## 11. Printers

### Get-PrinterList
**Runs as:** Either
> Lists all installed printers.
```cmd
#!cmd
Powershell -command "Get-Printer"
```

### Add-PrinterWithPort
**Runs as:** SYSTEM
> Adds a network printer by IP, name, and driver. Checks for port conflicts first.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$IPAddress   = "<PRINTER_IP>"
$PrinterName = "<PRINTER_NAME>"
$Driver      = "<DRIVER_NAME>"

if (-not (Get-PrinterPort -Name $IPAddress -ErrorAction SilentlyContinue)) {
    Add-PrinterPort -Name $IPAddress -PrinterHostAddress $IPAddress
}
Add-Printer -Name $PrinterName -PortName $IPAddress -DriverName $Driver
```

### Remove-PrinterByName
**Runs as:** SYSTEM
> Removes a printer by exact name (case-sensitive). Confirm the name with `Get-PrinterList` first.
```powershell
#!ps
Remove-Printer -Name "$PrinterName"
```

### Remove-AllWSDPrinters
**Runs as:** SYSTEM
> Wipes phantom WSD (network discovery) printers spawned by driver updates.
```powershell
#!ps
#timeout=10000000
Get-Printer | Where-Object { $_.PortName -like "*WSD*" } | ForEach-Object {
    Remove-Printer -Name $_.Name
}
```

### Update-PrinterPort
**Runs as:** SYSTEM
> Migrates all printers from an old IP port to a new one. Checks for conflicts before creating the new port.
```powershell
#!ps
$OldIP = "<OLD_IP>"
$NewIP = "<NEW_IP>"

$Printers = Get-Printer | Where-Object { $_.PortName -like "*$OldIP*" }
$ExistingNewIPPrinter = Get-Printer | Where-Object { $_.PortName -eq $NewIP }
if ($ExistingNewIPPrinter) {
    Write-Host "A printer already exists using port $NewIP. No changes made."
    return
}
if (-not (Get-PrinterPort | Where-Object { $_.Name -eq $NewIP })) {
    Add-PrinterPort -Name $NewIP -PrinterHostAddress $NewIP
}
if ($Printers) {
    foreach ($Printer in $Printers) {
        Write-Host "Updating printer '$($Printer.Name)' to use port $NewIP"
        Set-Printer -Name $Printer.Name -PortName $NewIP
    }
}
```

### Rename-Printer
**Runs as:** SYSTEM
> Renames a printer.
```powershell
#!ps
Rename-Printer -Name "$OldName" -NewName "$NewName"
```

### Clear-DefaultPrinter
**Runs as:** User
⚠️ The default printer is a per-user setting — run this in the user's session, not SYSTEM.
> Clears the default printer.
```powershell
#!ps
(New-Object -ComObject WScript.Network).SetDefaultPrinter('')
```

### Restart-PrintSpooler
**Runs as:** SYSTEM
> Stops the spooler, clears the print queue, restarts. Fixes stuck print jobs.
```cmd
#!cmd
net stop spooler
echo y|del C:\Windows\System32\spool\PRINTERS\*.*
net start spooler
```

### Print-CatFacts
**Runs as:** Either
> Pulls random cat facts from catfact.ninja and prints them to a printer on a loop. Already parameterized.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process

$printerName = "$PrinterName"
$repeatCount = 20
$delaySeconds = 10
$apiUrl = "https://catfact.ninja/fact"

for ($i = 1; $i -le $repeatCount; $i++) {
    try {
        $response = Invoke-RestMethod -Uri $apiUrl -Method Get
        $fact = $response.fact
    } catch {
        $fact = "Cats are mysterious creatures... (fallback fact)"
    }
    $tempFile = [System.IO.Path]::GetTempFileName() + ".txt"
    Set-Content -Path $tempFile -Value $fact
    Start-Process -FilePath $tempFile -Verb PrintTo -ArgumentList $printerName
    Start-Sleep -Seconds 5
    Remove-Item $tempFile -ErrorAction SilentlyContinue
    if ($i -lt $repeatCount) { Start-Sleep -Seconds $delaySeconds }
}
```

---

## 12. User & Profile Management

### Remove-LocalGroupMember
**Runs as:** SYSTEM
> Generic template — removes a member from a local group.
```powershell
#!ps
Remove-LocalGroupMember -Group "Administrators" -Member "$MemberName"
```

### Clean-AdministratorsGroup
**Runs as:** SYSTEM
⚠️ Review the member list before running — removes everyone from local Administrators except machine-local accounts and AzureAD accounts.
> Good cleanup tool post-imaging or after users get added incorrectly.
```powershell
#!ps
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
function Clean-AdministratorGroup {
$administrators =
@(([ADSI]"WinNT://./Administrators").psbase.Invoke('Members') | ForEach-Object { $_.GetType().InvokeMember('AdsPath', 'GetProperty', $null, $_, $null) }) -match '^WinNT:'
$administrators = $administrators -replace 'WinNT://', ''
foreach ($admin in $administrators) {
if ($admin -like "$env:COMPUTERNAME/*" -or $admin -like "AzureAD/*") {
continue
}
Remove-LocalGroupMember -Group 'Administrators' -Member $admin
 }
}
Clean-AdministratorGroup
```

### Delete-UserProfile
**Runs as:** SYSTEM
⚠️ **Destructive.** Confirm the user is logged off first.
> Deletes a user's profile folder and its registry ProfileList entry.
```powershell
#!ps
$Username = "$Username"
Remove-Item -Path "C:\Users\$Username" -Recurse -Force -ErrorAction SilentlyContinue
$sid = (Get-WmiObject Win32_UserAccount | Where-Object { $_.Name -eq $Username }).SID
if ($sid) {
    Remove-Item -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "Profile and registry entry removed for: $Username"
} else {
    Write-Host "SID not found - folder removed but registry entry may need manual cleanup."
}
```

### Rename-UserProfileFolder
**Runs as:** SYSTEM
> Reference/backup only — renames the folder but does **not** update the registry ProfileList, so Windows will still expect the old path.
```powershell
#!ps
Rename-Item "C:\Users\$OldName" "C:\Users\$OldName.old"
```

### Delete-UsrClass-AllUsers
**Runs as:** SYSTEM
> Deletes `UsrClass.dat` for every user profile — resets Start Menu/UWP registration state. Logs each action with a timestamp to `C:\Temp`.
```powershell
#!ps
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
$logFile = "C:\Temp\UsrClass_Delete_Log_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
if (-not (Test-Path "C:\Temp")) { New-Item -Path "C:\Temp" -ItemType Directory | Out-Null }
$users = Get-ChildItem -Path "C:\Users" -Directory
foreach ($user in $users) {
    $usrclassPath = Join-Path -Path $user.FullName -ChildPath "AppData\Local\Microsoft\Windows\UsrClass.dat"
    if (Test-Path $usrclassPath) {
        try {
            Remove-Item -Path $usrclassPath -Force
            Write-Host "Deleted: $usrclassPath" -ForegroundColor Green
            Add-Content -Path $logFile -Value "[$(Get-Date)] Deleted: $usrclassPath"
        } catch {
            Write-Warning "Error deleting $($usrclassPath): $($_.Exception.Message)"
            Add-Content -Path $logFile -Value "[$(Get-Date)] Error deleting $($usrclassPath): $($_.Exception.Message)"
        }
    } else {
        Write-Host "Not found: $usrclassPath" -ForegroundColor Yellow
        Add-Content -Path $logFile -Value "[$(Get-Date)] Not found: $usrclassPath"
    }
}
```

---

## 13. Security, AppLocker & WDAC

### Get-DeviceGuardStatus
**Runs as:** Either
> Device Guard / HVCI status.
```powershell
#!ps
Get-CimInstance -Namespace "root\Microsoft\Windows\DeviceGuard" -ClassName Win32_DeviceGuard
```

### Get-SmartScreenEvents
**Runs as:** Either
> SmartScreen debug events mentioning a specific URL/domain.
```powershell
#!ps
Get-WinEvent -LogName "Microsoft-Windows-SmartScreen/Debug" -MaxEvents 100 |
  Where-Object { $_.Message -like "*$DomainOrUrl*" } |
  Format-List TimeCreated, Message
```

### Disable-RunDialog
**Runs as:** SYSTEM
> Disables the Run dialog via policy.
```powershell
#!ps
Set-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer" "NoRun" 1
```

### Enable-RunDialog
**Runs as:** SYSTEM
> Re-enables the Run dialog.
```powershell
#!ps
Remove-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer" "NoRun" -ErrorAction SilentlyContinue
```

### Export-AppLockerPolicy
**Runs as:** Either
> Exports the effective AppLocker policy as XML to `C:\Temp\AppLockerPolicy.xml`.
```powershell
#!ps
Get-AppLockerPolicy -Effective -Xml | Out-File "C:\Temp\AppLockerPolicy.xml"
Write-Host "Written to C:\Temp\AppLockerPolicy.xml"
```

### Get-ExplorerPolicyRestrictions
**Runs as:** Either
> Checks HKCU + HKLM Explorer policy keys (NoControlPanel, NoRun, NoViewOnDrive, DisallowRun).
```powershell
#!ps
'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer',
'HKLM:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer' |
  ForEach-Object {
    Write-Host "`n[$_]"
    try {
      Get-ItemProperty $_ | Select-Object NoControlPanel, NoRun, *DisallowRun*, NoViewOnDrive | Format-List
      if (Test-Path (Join-Path $_ 'DisallowRun')) {
        Get-Item (Join-Path $_ 'DisallowRun') | Get-ItemProperty | Format-List
      }
    } catch { Write-Host "  (key not present)" }
  }
```

### Get-AppLockerEvents
**Runs as:** Either
> Pulls recent AppLocker blocked/would-block events (8004, 8007, 8029, 8037) across all four log channels — EXE, MSI/Script, Packaged app-Deployment, Packaged app-Execution.
```powershell
#!ps
$blockedEventIDs = @(8004, 8007, 8029, 8037)
$applockerLogs = @(
    "Microsoft-Windows-AppLocker/EXE and DLL",
    "Microsoft-Windows-AppLocker/MSI and Script",
    "Microsoft-Windows-AppLocker/Packaged app-Deployment",
    "Microsoft-Windows-AppLocker/Packaged app-Execution"
)
foreach ($log in $applockerLogs) {
    Write-Host "`nBlocked events from: $log" -ForegroundColor Cyan
    Get-WinEvent -FilterHashtable @{ LogName = $log; ID = $blockedEventIDs } -ErrorAction SilentlyContinue |
      Format-Table TimeCreated, Id, Message -AutoSize
}
```

### Get-CodeIntegrityEvents
**Runs as:** Either
> Pulls WDAC/CodeIntegrity block/audit events (3033, 3077, 3063, 3089). Parses XML on 3033 for full structured detail. Parameterized time window.
```powershell
#!ps
$start = (Get-Date).AddHours(-$HoursBack)
Get-WinEvent -FilterHashtable @{ LogName='Microsoft-Windows-CodeIntegrity/Operational'; StartTime=$start } -ErrorAction SilentlyContinue |
  Where-Object { $_.Id -in 3033, 3077, 3063, 3089 } |
  Sort-Object TimeCreated -Descending |
  Select-Object -First 40 |
  ForEach-Object {
    if ($_.Id -eq 3033) {
      $xml = [xml]$_.ToXml()
      $data = $xml.Event.EventData.Data
      Write-Host "----- 3033 at $($_.TimeCreated) -----"
      $data | ForEach-Object { "{0} = {1}" -f $_.Name, $_.'#text' }
    } else {
      $_ | Select-Object TimeCreated, Id, Message
    }
  }
```

### Get-AppLockerPolicyStatus
**Runs as:** Either
> Multi-source audit: AppLocker enforcement, WDAC registry keys (HVCI/UMCI/CredGuard), AppX deployment block, Windows Store policy.
```powershell
#!ps
Write-Host "`n--- AppLocker Policy Status ---" -ForegroundColor Cyan
Get-AppLockerPolicy -Effective -Xml | Select-String "<RuleCollection Type="

Write-Host "`n--- WDAC Policy Registry Keys ---" -ForegroundColor Cyan
$wdacKeys = @(
    "HKLM:\SYSTEM\CurrentControlSet\Control\DeviceGuard\Scenarios\HypervisorEnforcedCodeIntegrity",
    "HKLM:\SYSTEM\CurrentControlSet\Control\DeviceGuard\Scenarios\UserModeCodeIntegrity",
    "HKLM:\SYSTEM\CurrentControlSet\Control\DeviceGuard\Scenarios\CredentialGuard"
)
foreach ($key in $wdacKeys) {
    if (Test-Path $key) { Get-ItemProperty -Path $key | Format-List }
    else { Write-Host "Key not found: $key" -ForegroundColor DarkGray }
}

Write-Host "`n--- AppX Deployment Block Check ---" -ForegroundColor Cyan
$blockKey = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\Appx"
if (Test-Path $blockKey) { Get-ItemProperty -Path $blockKey | Format-List } else { Write-Host "No Appx policy key found." -ForegroundColor DarkGray }

Write-Host "`n--- Microsoft Store Policy Check ---" -ForegroundColor Cyan
$storeKey = "HKLM:\SOFTWARE\Policies\Microsoft\WindowsStore"
if (Test-Path $storeKey) { Get-ItemProperty -Path $storeKey | Format-List } else { Write-Host "No WindowsStore policy key found." -ForegroundColor DarkGray }
```

### Search-EventLogsByKeyword
**Runs as:** Either
> Generalized multi-log keyword search — parameterize `$keywords` and `$logsToSearch` for any investigation. Supersedes several narrower Synaptics-specific variants (see graveyard).
```powershell
#!ps
$keywords = @("<KEYWORD_1>", "<KEYWORD_2>")
$logsToSearch = @(
    "System", "Application", "Setup"
    # add more log channels as needed
)
$outputPath = "C:\Temp\EventLogSearch_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
if (-not (Test-Path "C:\Temp")) { New-Item -Path "C:\Temp" -ItemType Directory | Out-Null }
"" | Out-File -FilePath $outputPath -Encoding UTF8

foreach ($log in $logsToSearch) {
    try {
        $events = Get-WinEvent -LogName $log -MaxEvents 300 -ErrorAction SilentlyContinue
        foreach ($event in $events) {
            foreach ($keyword in $keywords) {
                if ($event.Message -and $event.Message.ToLower().Contains($keyword.ToLower())) {
                    Add-Content -Path $outputPath -Value "`nMatch found in log: $log"
                    Add-Content -Path $outputPath -Value "TimeCreated: $($event.TimeCreated)"
                    Add-Content -Path $outputPath -Value "Id: $($event.Id)"
                    Add-Content -Path $outputPath -Value "Message: $($event.Message)"
                    Add-Content -Path $outputPath -Value "----------------------------------------"
                    break
                }
            }
        }
    } catch { continue }
}
Write-Host "Search complete. Results saved to $outputPath"
```

### Search-EventLogsByTimeRange
**Runs as:** Either
> Searches configurable log targets within a precise time window.
```powershell
#!ps
$startTime = Get-Date "$StartDateTime"
$endTime = Get-Date "$EndDateTime"
$logsToSearch = @("System", "Application", "Setup", "Microsoft-Windows-CodeIntegrity/Operational", "Microsoft-Windows-WDAC/Operational")
foreach ($log in $logsToSearch) {
    Write-Host "`nSearching log: $log" -ForegroundColor Cyan
    try {
        $events = Get-WinEvent -FilterHashtable @{ LogName = $log; StartTime = $startTime; EndTime = $endTime } -ErrorAction Stop
        if ($events.Count -gt 0) {
            $events | Select-Object TimeCreated, Id, ProviderName, Message | Format-Table -AutoSize
        } else {
            Write-Host "No events found in $log during specified time." -ForegroundColor DarkGray
        }
    } catch { Write-Host "Error reading log: $log." -ForegroundColor Red }
}
```

---

## 14. Kiosk / Assigned Access

### Set-KioskAutologon-Registry
**Runs as:** SYSTEM
> Configures registry-based autologon for a kiosk/loaner account, including the `LimitBlankPasswordUse` override.
```powershell
#!ps
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process -Force
$RegPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
Set-ItemProperty -Path $RegPath -Name "AutoAdminLogon" -Value "1" -Type String -Force
Set-ItemProperty -Path $RegPath -Name "DefaultUsername" -Value "$Username" -Type String -Force
Set-ItemProperty -Path $RegPath -Name "DefaultPassword" -Value "$Password" -Type String -Force
Set-ItemProperty -Path $RegPath -Name "DefaultDomainName" -Value "$DomainName" -Type String -Force
Set-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa" -Name "LimitBlankPasswordUse" -Value 0 -Force
```

### Set-KioskAutologon-Sysinternals
**Runs as:** SYSTEM
> Configures autologon using Sysinternals Autologon64.exe (handles credential encryption more cleanly than raw registry writes). `$AutologonPath` should point to wherever you've staged the tool.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process

$Username      = "$Username"
$Domain        = "AzureAD"
$Password      = "$Password"
$AutologonPath = "$PathToAutologon64Exe"

Start-Process -FilePath $AutologonPath -ArgumentList "/accepteula $Username $Domain $Password" -Wait
```

### Diagnose-KioskRestrictions
**Runs as:** SYSTEM
> Triage for misbehaving kiosk devices: AppLocker 8003/8004, CodeIntegrity, AssignedAccess channel (auto-enables it if disabled), AppX deployment, Intune MDM admin errors, Explorer policy registry. Covers the last 120 minutes.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process

$minutes = 120
$start   = (Get-Date).AddMinutes(-$minutes)
$logs    = @(
  'Microsoft-Windows-AppLocker/EXE and DLL',
  'Microsoft-Windows-AppLocker/MSI and Script',
  'Microsoft-Windows-AppLocker/Packaged app-Execution',
  'Microsoft-Windows-CodeIntegrity/Operational',
  'Microsoft-Windows-AppXDeploymentServer/Operational',
  'Microsoft-Windows-AppReadiness/Operational',
  'Microsoft-Windows-DeviceManagement-Enterprise-Diagnostic-Provider/Admin',
  'Microsoft-Windows-AssignedAccess/Operational'
)
try {
  $ch = Get-WinEvent -ListLog 'Microsoft-Windows-AssignedAccess/Operational' -ErrorAction Stop
  if (-not $ch.IsEnabled) { wevtutil.exe set-log 'Microsoft-Windows-AssignedAccess/Operational' /e:true | Out-Null }
} catch {}

Write-Host "=== Summary (last $minutes min) ===`n"

$applocker = Get-WinEvent -FilterHashtable @{ LogName=$logs[0..2]; StartTime=$start } -ErrorAction SilentlyContinue
$blocked   = $applocker | Where-Object { $_.Id -eq 8004 -or $_.Id -eq 8003 }
$blocked |
  ForEach-Object {
    $xml = [xml]$_.ToXml()
    $data = $xml.Event.UserData.RuleAndFileData
    [PSCustomObject]@{
      Time = $_.TimeCreated; EventId = $_.Id; File = $data.FilePath
      RuleName = $data.RuleName; PolicyName = $data.PolicyName; TargetUser = $data.TargetUser
    }
  } | Sort-Object Time -Descending | Select-Object -First 15 | Format-List

Get-WinEvent -FilterHashtable @{ LogName='Microsoft-Windows-CodeIntegrity/Operational'; StartTime=$start } -ErrorAction SilentlyContinue |
  Where-Object { $_.LevelDisplayName -in 'Error','Warning' } |
  Select-Object TimeCreated, Id, ProviderName, Message |
  Sort-Object TimeCreated -Descending | Select-Object -First 10 | Format-List

Get-WinEvent -FilterHashtable @{ LogName='Microsoft-Windows-AssignedAccess/Operational'; StartTime=$start } -ErrorAction SilentlyContinue |
  Select-Object TimeCreated, Id, Message |
  Sort-Object TimeCreated -Descending | Select-Object -First 10 | Format-List

Get-WinEvent -FilterHashtable @{ LogName=@('Microsoft-Windows-AppXDeploymentServer/Operational','Microsoft-Windows-AppReadiness/Operational'); StartTime=$start } -ErrorAction SilentlyContinue |
  Where-Object { $_.LevelDisplayName -in 'Error','Warning' } |
  Select-Object TimeCreated, Id, ProviderName, Message |
  Sort-Object TimeCreated -Descending | Select-Object -First 10 | Format-List

Get-WinEvent -FilterHashtable @{ LogName='Microsoft-Windows-DeviceManagement-Enterprise-Diagnostic-Provider/Admin'; StartTime=$start } -ErrorAction SilentlyContinue |
  Where-Object { $_.LevelDisplayName -in 'Error','Warning' } |
  Select-Object TimeCreated, Id, Message |
  Sort-Object TimeCreated -Descending | Select-Object -First 15 | Format-List

'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer',
'HKLM:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer' |
  ForEach-Object {
    Write-Host "`n[$_]"
    try {
      Get-ItemProperty $_ | Select-Object NoControlPanel, NoRun, *DisallowRun*, NoViewOnDrive | Format-List
      if (Test-Path (Join-Path $_ 'DisallowRun')) {
        Get-Item (Join-Path $_ 'DisallowRun') | Get-ItemProperty | Format-List
      }
    } catch { Write-Host "  (key not present)" }
  }
```

### Switch-User-Enable
**Runs as:** SYSTEM
⚠️ If the computer name contains `LAB` or `CART`, an Intune policy will likely re-apply and disable this again — rename the computer first if it needs to stick.
> Re-enables the Switch User button (Fast User Switching).
```powershell
#!ps
$regPath   = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System'
$valueName = 'HideFastUserSwitching'

if (-not (Test-Path $regPath)) { New-Item -Path $regPath -Force | Out-Null }

$currentValue = (Get-ItemProperty -Path $regPath -Name $valueName -ErrorAction SilentlyContinue).$valueName

if ($currentValue -eq 1) {
    Set-ItemProperty -Path $regPath -Name $valueName -Value 0 -Type DWord
    Write-Output "Fast User Switching was disabled. It has now been enabled."
} elseif ($currentValue -eq $null) {
    New-ItemProperty -Path $regPath -Name $valueName -Value 0 -PropertyType DWord -Force
    Write-Output "Fast User Switching value was missing. It has now been created and enabled."
} else {
    Write-Output "Fast User Switching is already enabled."
}
```

### Remote-Lock-Device
**Runs as:** SYSTEM
> Locks the device so no one can log in — sets a legal notice on the login screen, excludes all credential providers, forces a logoff if a user is signed in. Pair with Remote-Unlock-Device below to reverse.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$LegalNoticeTitle   = "Computer Locked"
$LegalNoticeMessage = "$LockMessage"
$CredentialProviders = "$CredentialProviderGuidsCsv"

$RegistryPath   = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System"
$RegistryNames  = @("LegalNoticeCaption","LegalNoticeText","ExcludedCredentialProviders")
$RegistryValues = @("$LegalNoticeTitle","$LegalNoticeMessage","$CredentialProviders")

$i = 0
While ($i -lt $RegistryNames.Count) {
    $Value = Get-ItemProperty -Path $RegistryPath -Name $RegistryNames[$i] -ErrorAction SilentlyContinue
    if ($Value.($RegistryNames[$i]) -ne $($RegistryValues[$i])) {
        Set-ItemProperty -Path $RegistryPath -Name $($RegistryNames[$i]) -Value $($RegistryValues[$i])
    }
    $i++
}

If ((Get-CimInstance -ClassName Win32_ComputerSystem).Username -ne $null) {
    Invoke-CimMethod -Query 'SELECT * FROM Win32_OperatingSystem' -MethodName 'Win32ShutdownTracker' -Arguments @{ Flags = 4; Comment = 'Computer Locked' }
} Else {
    Stop-Process -Name LogonUI
}
```

### Remote-Unlock-Device
**Runs as:** SYSTEM
> Clears the legal notice and credential provider exclusions set by Remote-Lock-Device, restarts the login screen.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$RegistryPath   = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System"
$RegistryNames  = @("LegalNoticeCaption","LegalNoticeText","ExcludedCredentialProviders")
$RegistryValues = @("","","")

$i = 0
While ($i -lt $RegistryNames.Count) {
    $Value = Get-ItemProperty -Path $RegistryPath -Name $RegistryNames[$i] -ErrorAction SilentlyContinue
    if ($Value.($RegistryNames[$i]) -ne $($RegistryValues[$i])) {
        Set-ItemProperty -Path $RegistryPath -Name $($RegistryNames[$i]) -Value $($RegistryValues[$i])
    }
    $i++
}
Stop-Process -Name LogonUI
```

---

## 15. HP & Dell Fleet

### Run-DellCommandUpdate
**Runs as:** SYSTEM
> Runs Dell Command | Update to patch BIOS/firmware/drivers (security, critical, recommended). Handles the reboot-required exit codes and stages a 2-minute warning shutdown when needed.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$dcuCli = "C:\Program Files\Dell\CommandUpdate\dcu-cli.exe"
$updateArgs = "-updateType=bios,firmware,driver -updateSeverity=security,critical,recommended"
$rebootMessage = "This computer will restart in two minutes. Please save and close your work."

function Invoke-Reboot {
    Start-Process -FilePath "shutdown.exe" -ArgumentList "/f /r /t 120 /c `"$rebootMessage`"" -NoNewWindow -Wait
}

$dcuScan = Start-Process -NoNewWindow -Wait -PassThru -FilePath $dcuCli -ArgumentList "/scan $updateArgs"
switch ($dcuScan.ExitCode) {
    0   { Write-Output "DCU scan completed successfully. Proceeding with updates." }
    500 { Write-Output "DCU skipped: System is up to date."; exit 0 }
    default { Write-Output "DCU scan failed with exit code: $($dcuScan.ExitCode)"; exit $dcuScan.ExitCode }
}

$dcuResult = Start-Process -NoNewWindow -Wait -PassThru -FilePath $dcuCli -ArgumentList "/applyUpdates $updateArgs -reboot=enable -silent -autoSuspendBitLocker=enable"
switch ($dcuResult.ExitCode) {
    0    { Write-Output "DCU applyUpdates completed successfully." }
    1    { Invoke-Reboot }
    5    { Invoke-Reboot }
    500  { Write-Output "DCU skipped: System is up to date." }
    3006 { Write-Output "DCU skipped: System is in OOBE state." }
    default { Write-Output "DCU applyUpdates failed with exit code: $($dcuResult.ExitCode)"; exit $dcuResult.ExitCode }
}
```

### Run-HPImageAssistant-Update
**Runs as:** SYSTEM
> Full HP Image Assistant remediation: downloads/installs HPIA if missing, runs List then Install for BIOS/Drivers/Firmware, suppresses reboot during Autopilot/ESP, reports what was processed. Written as an Intune Proactive Remediation script.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$BIOSPwdData       = '<BIOS_PASSWORD_IF_SET>'
$ExcludedSoftpaqs = @(
    '*Wacom*'
)
$HPIAStagingFolder = "$env:ProgramData\HP\HPIAUpdateService"
$HPIAStagingLogs   = "$HPIAStagingFolder\LogFiles"
$HPIAStagingReports= "$HPIAStagingFolder\Reports"
$HPIAStagingProgram= "$env:ProgramFiles\HPIA"

try {
    [void][System.IO.Directory]::CreateDirectory($HPIAStagingFolder)
    [void][System.IO.Directory]::CreateDirectory($HPIAStagingLogs)
    [void][System.IO.Directory]::CreateDirectory($HPIAStagingReports)
    [void][System.IO.Directory]::CreateDirectory($HPIAStagingProgram)
} catch { throw }

$manufacturer = (Get-CimInstance -ClassName Win32_ComputerSystem).Manufacturer
if ($manufacturer -notlike '*HP*' -and $manufacturer -notlike '*Hewlett*') {
    Write-Output 'Not an HP device. Skipping.'
    exit 0
}

$espKey   = 'HKLM:\SOFTWARE\Microsoft\Windows\Autopilot\EnrollmentStatusTracking\Device\Setup'
$espProps = Get-ItemProperty -Path $espKey -ErrorAction SilentlyContinue
$inESP    = ($null -ne $espProps) -and ($espProps.HasProvisioningCompleted -eq 0)

Function Install-HPIA {
    Param($HPIAInstallPath = "$env:ProgramFiles\HP\HPIA\bin")
    $script:TempWorkFolder = "$env:windir\Temp\HPIA"
    $ProgressPreference = 'SilentlyContinue'
    $HPIACABUrl = "https://hpia.hpcloud.hp.com/HPIAMsg.cab"
    [void][System.IO.Directory]::CreateDirectory($HPIAInstallPath)
    [void][System.IO.Directory]::CreateDirectory($TempWorkFolder)
    $OutFile = "$TempWorkFolder\HPIAMsg.cab"
    Invoke-WebRequest -Uri $HPIACABUrl -UseBasicParsing -OutFile $OutFile
    if (Test-Path "$env:windir\System32\expand.exe") {
        Start-Process cmd.exe -ArgumentList "/c C:\Windows\System32\expand.exe -F:* $OutFile $TempWorkFolder\HPIAMsg.xml" -Wait
    }
    if (Test-Path "$TempWorkFolder\HPIAMsg.xml") {
        [XML]$HPIAXML = Get-Content -Path "$TempWorkFolder\HPIAMsg.xml"
        $HPIADownloadURL = $HPIAXML.ImagePal.HPIALatest.SoftpaqURL
        $HPIAVersion     = $HPIAXML.ImagePal.HPIALatest.Version
        $HPIAFileName    = $HPIADownloadURL.Split('/')[-1]
    } else {
        $HPIAWebUrl = "https://ftp.hp.com/pub/caps-softpaq/cmit/HPIA.html"
        $HTML = Invoke-WebRequest -Uri $HPIAWebUrl -ErrorAction Stop
        $HPIADownloadURL = ($HTML.Links | Where-Object { $_.href -match "hp-hpia-" }).href
        $HPIAFileName    = $HPIADownloadURL.Split('/')[-1]
        $HPIAVersion     = ($HPIAFileName.Split("-") | Select-Object -Last 1).Replace(".exe","")
    }

    $HPIAIsCurrent = $false
    If (Test-Path "$HPIAInstallPath\HPImageAssistant.exe") {
        $HPIAExtractedVersion = (Get-Item "$HPIAInstallPath\HPImageAssistant.exe").VersionInfo.FileVersion
        if ($HPIAExtractedVersion -match $HPIAVersion) { $HPIAIsCurrent = $true }
    }

    if ($HPIAIsCurrent -eq $false) {
        if (!(Test-Path -Path "$TempWorkFolder\$HPIAFileName")) {
            $BitsJob = Start-BitsTransfer -Source $HPIADownloadURL -Destination "$TempWorkFolder\$HPIAFileName" -Asynchronous -DisplayName "$HPIAFileName" -RetryInterval 60 -ErrorAction Stop
            do { Start-Sleep -Seconds 5 } until ($BitsJob.JobState -in ("Transferred","Error"))
            If ($BitsJob.JobState -eq "Error") { throw }
            Complete-BitsTransfer -BitsJob $BitsJob
        }
        Start-Process -FilePath "$TempWorkFolder\$HPIAFileName" -WorkingDirectory $HPIAInstallPath -ArgumentList "/s /f .\ /e" -NoNewWindow -PassThru -Wait -ErrorAction Stop | Out-Null
        Start-Sleep -Seconds 5
    }
}

Function Run-HPIA {
    Param(
        [ValidateSet("Analyze","DownloadSoftPaqs")]$Operation = "Analyze",
        [ValidateSet("All","BIOS","Drivers","Software","Firmware","Accessories","BIOS,Drivers,Firmware")]$Category = "BIOS,Drivers,Firmware",
        [ValidateSet("All","Critical","Recommended","Routine")]$Selection = "All",
        [ValidateSet("List","Download","Extract","Install","UpdateCVA")]$Action = "List",
        $LogFolder = "$env:systemdrive\ProgramData\HP\Logs",
        $ReportsFolder = "$env:systemdrive\ProgramData\HP\HPIA",
        $HPIAInstallPath = "$env:ProgramFiles\HP\HPIA\bin",
        $ReferenceFile, $BIOSPwdData, [switch]$AutoCleanup
    )
    $DateTime = Get-Date -Format "yyyyMMdd-HHmmss"
    $script:CurrentReportsFolder = "$ReportsFolder\$DateTime"
    $script:TempWorkFolder = "$env:temp\HPIA"
    [void][System.IO.Directory]::CreateDirectory($LogFolder)
    [void][System.IO.Directory]::CreateDirectory($TempWorkFolder)
    [void][System.IO.Directory]::CreateDirectory($script:CurrentReportsFolder)
    [void][System.IO.Directory]::CreateDirectory($HPIAInstallPath)

    Install-HPIA -HPIAInstallPath $HPIAInstallPath

    $HPIAArgs = "/Operation:$Operation /Category:$Category /Selection:$Selection /Action:$Action /Silent /Debug /IgnoreGenericOsError /NoReboot /ReportFolder:$script:CurrentReportsFolder"
    if ($AutoCleanup)   { $HPIAArgs += " /AutoCleanup" }
    if ($BIOSPwdData)   { $HPIAArgs += " /BIOSPwdData:$BIOSPwdData" }
    if ($ReferenceFile) { $HPIAArgs += " /ReferenceFile:$ReferenceFile" }

    $Process = Start-Process -FilePath "$HPIAInstallPath\HPImageAssistant.exe" -WorkingDirectory $TempWorkFolder -ArgumentList $HPIAArgs -NoNewWindow -PassThru -Wait -ErrorAction Stop
    switch ($Process.ExitCode) {
        3010 { $script:RebootRequired = $true }
    }
    return $Process.ExitCode
}

$listExitCode = Run-HPIA -Operation Analyze -Category 'BIOS,Drivers,Firmware' -Selection All -Action List `
    -LogFolder $HPIAStagingLogs -ReportsFolder $HPIAStagingReports -HPIAInstallPath $HPIAStagingProgram -BIOSPwdData $BIOSPwdData

if ($listExitCode -eq 256 -or $listExitCode -eq 257) {
    Write-Output 'Summary: No updates found. Remediation complete.'
    exit 0
}

$installExitCode = Run-HPIA -Operation Analyze -Category 'BIOS,Drivers,Firmware' -Selection All -Action Install `
    -LogFolder $HPIAStagingLogs -ReportsFolder $HPIAStagingReports -HPIAInstallPath $HPIAStagingProgram -BIOSPwdData $BIOSPwdData -AutoCleanup

if ($installExitCode -eq 3010) {
    if ($inESP) {
        Write-Output 'ESP/Autopilot in progress. Skipping shutdown -- Intune will handle the restart.'
    } else {
        Manage-bde -protectors -Disable C: -RebootCount 1
        shutdown /f /r /t 120 /c "This computer will restart in two minutes. Please save and close your work."
    }
}
Write-Output "Summary: Remediation complete."
```

---

## 16. Utilities & Field Tricks

### Search-PSHistory
**Runs as:** Either
> Searches PSReadLine command history for a keyword passed as an argument. Note: searches whichever context's history — SYSTEM's history if run as SYSTEM.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$find = $args;
Write-Host "Finding in full history using {`$_ -like `"*$find*`"}";
Get-Content (Get-PSReadlineOption).HistorySavePath | ? {$_ -like "*$find*"} | Get-Unique | more
```

### Install-JapaneseLanguage
**Runs as:** User
⚠️ The language list is per-user — running as SYSTEM adds it to SYSTEM's own profile, not the logged-in user's.
> Installs the Japanese language pack/IME without changing the default input method.
```powershell
#!ps
Install-Language -Language ja-JP

$languageList = Get-WinUserLanguageList
if (-not ($languageList.LanguageTag -contains "ja-JP")) {
    $languageList.Add("ja-JP")
    Set-WinUserLanguageList -LanguageList $languageList -Force
}

Set-WinDefaultInputMethodOverride -InputTip "0409:00000409"
Write-Host "Done. Sign out or reboot for the IME to fully activate."
```

### Rename-Computer
**Runs as:** SYSTEM
> Renames the computer. Requires a restart to take effect.
```powershell
#!ps
Rename-Computer "$NewComputerName"
```
```cmd
#!cmd
shutdown -r
```

### Restart-Computer-Immediate
**Runs as:** SYSTEM
> Forces an immediate restart.
```cmd
#!cmd
shutdown /f /r /t 0
```

### Invoke-BitLockerForceRecovery
**Runs as:** SYSTEM
⚠️ **Destructive** — triggers an immediate forced reboot. The user will need the BitLocker recovery key to get back in.
> Forces BitLocker recovery mode on next boot.
```cmd
#!cmd
powershell -command "manage-bde -forcerecovery C:"
shutdown /f /r /t 0
```

### Fix-HovercamShortcut
**Runs as:** SYSTEM
> Removes the broken Hovercam Flex11 desktop shortcut and recreates it pointing at the correct executable.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
$DesktopPath  = "C:\Users\Public\Desktop"
$OldShortcut  = Join-Path $DesktopPath "Hovercam Flex11.lnk"

if (Test-Path $OldShortcut) {
    Remove-Item $OldShortcut -Force
}

$ShortcutPath = Join-Path $DesktopPath "Hovercam Flex11.lnk"
$TargetPath   = "C:\Program Files (x86)\Hovercam Flex11_v4\Flex11App.exe"

$WScriptShell = New-Object -ComObject WScript.Shell
try {
    $Shortcut = $WScriptShell.CreateShortcut($ShortcutPath)
    $Shortcut.TargetPath = $TargetPath
    $Shortcut.WorkingDirectory = Split-Path $TargetPath
    $Shortcut.Save()
    Write-Output "Shortcut successfully created."
} catch {
    Write-Output "ERROR: Failed to create shortcut. $($_.Exception.Message)"
}
```

### Close-Edge
**Runs as:** User
⚠️ Closing/opening Edge only makes sense in the interactive session — running as SYSTEM affects a different (headless) Edge instance the user never sees.
> Force-kills Microsoft Edge.
```cmd
#!cmd
taskkill /IM msedge.exe /F
```

### Open-Edge
**Runs as:** User
> Launches Microsoft Edge.
```cmd
#!cmd
start "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
```

### Sync-Time
**Runs as:** SYSTEM
> Forces a time sync on the device.
```cmd
#!cmd
W32tm /resync /force
```

---

## 17. Novelty / Use With Judgment

*These are real field tools with legitimate uses (device recovery deterrent, a harmless prank) but deserve a second thought before running — one is a loud, attention-grabbing message aimed at whoever is holding the device.*

### Alert-StolenLaptop-TTS
**Runs as:** User
⚠️ Must run in the logged-in user's session to be audible — SYSTEM has no speaker output tied to the visible desktop.
⚠️ **Fully parameterized below — never hardcode a real person's name into this script.** Consider also softening any language that implies law-enforcement action ("the police will be sent to your house") unless that's actually true and authorized by your district — an empty threat like that is a liability, not a deterrent.
> Sets volume to 100% and uses Windows TTS to announce a loud theft/return message — a last-resort deterrent for a device reported lost or stolen.
```powershell
#!ps
#MaxLength=100000
#timeout=10000000
Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
Set-AudioDevice -PlaybackVolume 100
Add-Type -AssemblyName System.speech
$speak = New-Object System.Speech.Synthesis.SpeechSynthesizer
$message = "THIS LAPTOP HAS BEEN REPORTED STOLEN FROM $SchoolOrOrgName. PLEASE RETURN IT TO $ReturnLocation IMMEDIATELY."
$speak.Speak($message)
```

---

*End of Master Command Sheet.*
