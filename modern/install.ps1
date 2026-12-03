param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
$arch = (Get-Content -Raw (Join-Path $PSScriptRoot 'architecture.txt')).Trim()
if ($arch -notin @('x86','x64')) { throw 'Invalid package architecture.' }
if ($arch -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) { throw 'This package requires 64-bit Windows.' }
if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { throw 'Close Outlook completely before installing or uninstalling.' }
$folder = Join-Path $env:LOCALAPPDATA "KeepOutlookRunning\$arch"
$installed = Join-Path $folder 'KeepOutlookRunning.dll'
if ($arch -eq 'x86' -and [Environment]::Is64BitOperatingSystem) { $regsvr = Join-Path $env:WINDIR 'SysWOW64\regsvr32.exe' }
else { $regsvr = Join-Path $env:WINDIR 'System32\regsvr32.exe' }
if ($Uninstall) {
    if (!(Test-Path -LiteralPath $installed)) { throw "Installed DLL not found: $installed" }
    $p = Start-Process -FilePath $regsvr -ArgumentList @('/s','/u',('"{0}"' -f $installed)) -Wait -PassThru
    if ($p.ExitCode -ne 0) { throw "Unregistration failed: $($p.ExitCode)" }
    Remove-Item -LiteralPath $folder -Recurse -Force
    Write-Host 'Uninstalled for the current user.'
} else {
    $source = Join-Path $PSScriptRoot 'KeepOutlookRunning.dll'
    if (!(Test-Path -LiteralPath $source)) { throw "DLL not found: $source" }
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    Copy-Item -LiteralPath $source -Destination $installed -Force
    $p = Start-Process -FilePath $regsvr -ArgumentList @('/s',('"{0}"' -f $installed)) -Wait -PassThru
    if ($p.ExitCode -ne 0) { throw "Registration failed: $($p.ExitCode)" }
    Write-Host "Installed $arch for the current user. Start classic Outlook."
}
