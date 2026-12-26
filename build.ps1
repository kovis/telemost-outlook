#Requires -Version 5.1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$proj = Join-Path $root "TelemostJoin.Addin"
$outDir = Join-Path $root "bin"
$deploy = Join-Path $env:LOCALAPPDATA "TelemostJoin"
New-Item -ItemType Directory -Force -Path $outDir, $deploy | Out-Null

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$fx = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
$outlook = (Get-ChildItem "C:\Windows\assembly\GAC_MSIL\Microsoft.Office.Interop.Outlook" -Recurse -Filter "*.dll" | Select-Object -First 1).FullName
$office = (Get-ChildItem "C:\Windows\assembly\GAC_MSIL\Office" -Recurse -Filter "OFFICE.DLL" | Select-Object -First 1).FullName
$extGac = "C:\Windows\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll"
if (-not (Test-Path $csc)) { throw "csc not found: $csc" }
if (-not $outlook) { throw "Outlook PIA not found in GAC" }
if (-not $office) { throw "Office PIA not found in GAC" }
if (-not (Test-Path $extGac)) { throw "Extensibility.dll not found: $extGac" }

$ico = Join-Path $root "setup\Vovremya.ico"
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root "setup\Make-Icon.ps1")
if (-not (Test-Path -LiteralPath $ico)) { throw "Icon was not created: $ico" }

$dll = Join-Path $outDir "TelemostJoin.Addin.dll"
$sources = @(
    "Properties\AssemblyInfo.cs",
    "Connect.cs",
    "Services\AddinLog.cs",
    "Services\JoinSettings.cs",
    "Services\JoinState.cs",
    "Services\TelemostLinks.cs",
    "Services\JoinPlan.cs",
    "Services\TelemostLauncher.cs",
    "Services\MicrophoneUse.cs",
    "Services\AlarmSound.cs",
    "Services\OutlookPresence.cs",
    "Services\MeetingSchedule.cs",
    "Services\TrayLaunch.cs",
    "Services\CalendarWatch.cs",
    "Services\UpdateCheck.cs",
    "UI\PopupDpi.cs",
    "UI\UpdateForm.cs",
    "UI\EarlyAlertForm.cs",
    "UI\LateJoinForm.cs",
    "UI\SettingsForm.cs"
)
$rsp = New-Object System.Collections.Generic.List[string]
$rsp.Add("/target:library")
$rsp.Add("/platform:anycpu")
$rsp.Add("/optimize+")
$rsp.Add('/out:"' + $dll + '"')
foreach ($r in @("$fx\System.dll", "$fx\System.Core.dll", "$fx\System.Drawing.dll", "$fx\System.Windows.Forms.dll", "$fx\System.Web.Extensions.dll")) {
    $rsp.Add('/reference:"' + $r + '"')
}
$rsp.Add('/link:"' + $outlook + '"')
$rsp.Add('/link:"' + $office + '"')
$rsp.Add('/reference:"' + $extGac + '"')
$rsp.Add('/resource:"' + $ico + '",Vovremya.ico')
foreach ($s in $sources) { $rsp.Add('"' + (Join-Path $proj $s) + '"') }
$rspPath = Join-Path $outDir "build.rsp"
[IO.File]::WriteAllLines($rspPath, $rsp)
Push-Location $outDir
try {
    & $csc /noconfig /nologo "@build.rsp"
    if ($LASTEXITCODE -ne 0) { throw "csc failed: $LASTEXITCODE" }
}
finally { Pop-Location }

$smoke = Join-Path $outDir "TelemostJoin.Smoke.exe"
$smokeRsp = New-Object System.Collections.Generic.List[string]
$smokeRsp.Add("/target:exe")
$smokeRsp.Add("/platform:anycpu")
$smokeRsp.Add('/out:"' + $smoke + '"')
$smokeRsp.Add('/reference:"' + $fx + '\System.dll"')
$smokeRsp.Add('/reference:"' + $fx + '\System.Core.dll"')
$smokeRsp.Add('/reference:"' + $fx + '\System.Web.Extensions.dll"')
foreach ($s in @(
    "Services\AddinLog.cs",
    "Services\UpdateCheck.cs",
    "Services\MicrophoneUse.cs",
    "Services\JoinSettings.cs",
    "Services\JoinState.cs",
    "Services\TelemostLinks.cs",
    "Services\TelemostLauncher.cs",
    "Services\JoinPlan.cs",
    "Services\MeetingSchedule.cs"
)) { $smokeRsp.Add('"' + (Join-Path $proj $s) + '"') }
$smokeRsp.Add('"' + (Join-Path $root "smoke\Program.cs") + '"')
$smokeRspPath = Join-Path $outDir "smoke.rsp"
[IO.File]::WriteAllLines($smokeRspPath, $smokeRsp)
& $csc /noconfig /nologo "@$smokeRspPath"
if ($LASTEXITCODE -ne 0) { throw "smoke csc failed: $LASTEXITCODE" }
& $smoke
if ($LASTEXITCODE -ne 0) { throw "smoke tests failed" }

$tray = Join-Path $outDir "Vovremya.exe"
$trayRsp = New-Object System.Collections.Generic.List[string]
$trayRsp.Add("/target:winexe")
$trayRsp.Add("/platform:anycpu")
$trayRsp.Add("/optimize+")
$trayRsp.Add('/out:"' + $tray + '"')
$trayRsp.Add('/win32icon:"' + $ico + '"')
foreach ($r in @("$fx\System.dll", "$fx\System.Core.dll", "$fx\System.Drawing.dll", "$fx\System.Windows.Forms.dll")) {
    $trayRsp.Add('/reference:"' + $r + '"')
}
$trayRsp.Add('/reference:"' + $dll + '"')
$trayRsp.Add('"' + (Join-Path $root "tray\AssemblyInfo.cs") + '"')
$trayRsp.Add('"' + (Join-Path $root "tray\Program.cs") + '"')
$trayRspPath = Join-Path $outDir "tray.rsp"
[IO.File]::WriteAllLines($trayRspPath, $trayRsp)
& $csc /noconfig /nologo "@$trayRspPath"
if ($LASTEXITCODE -ne 0) { throw "tray csc failed: $LASTEXITCODE" }

$setup = Join-Path $root "Vovremya-setup.exe"
$setupRsp = New-Object System.Collections.Generic.List[string]
$setupRsp.Add("/target:winexe")
$setupRsp.Add("/platform:anycpu")
$setupRsp.Add("/optimize+")
$setupRsp.Add('/out:"' + $setup + '"')
$setupRsp.Add('/reference:"' + $fx + '\System.dll"')
$setupRsp.Add('/reference:"' + $fx + '\System.Drawing.dll"')
$setupRsp.Add('/reference:"' + $fx + '\System.Windows.Forms.dll"')
$setupRsp.Add('/win32icon:"' + $ico + '"')
$setupRsp.Add('/resource:"' + $dll + '",AddinDll')
$setupRsp.Add('/resource:"' + $extGac + '",ExtDll')
$setupRsp.Add('/resource:"' + $tray + '",TrayExe')
$setupRsp.Add('"' + (Join-Path $root "setup\AssemblyInfo.cs") + '"')
$setupRsp.Add('"' + (Join-Path $root "setup\Setup.cs") + '"')
$setupRspPath = Join-Path $outDir "setup.rsp"
[IO.File]::WriteAllLines($setupRspPath, $setupRsp)
& $csc /noconfig /nologo "@$setupRspPath"
if ($LASTEXITCODE -ne 0) { throw "setup csc failed: $LASTEXITCODE" }
Write-Host "Installer: $setup"

# The tray exe calls into the add-in DLL, so the two are deployed together or not at all:
# a new tray next to an old DLL fails with MissingMethodException.
$deployDll = Join-Path $deploy "TelemostJoin.Addin.dll"
$deployTray = Join-Path $deploy "Vovremya.exe"
$dllDeployed = $false
$trayDeployed = $false
try {
    Copy-Item $dll $deployDll -Force -ErrorAction Stop
    Copy-Item $extGac (Join-Path $deploy "Extensibility.dll") -Force -ErrorAction Stop
    Write-Host "Deployed: $deployDll"
    $dllDeployed = $true
    Copy-Item $tray $deployTray -Force -ErrorAction Stop
    Write-Host "Tray: $deployTray"
    $trayDeployed = $true
}
catch { }

if (-not $trayDeployed) {
    if (-not $dllDeployed) { Copy-Item $dll ($deployDll + ".new") -Force }
    Copy-Item $tray ($deployTray + ".new") -Force
    $swap = Join-Path $deploy "Apply-NewDll.ps1"
    @'
$dir = Join-Path $env:LOCALAPPDATA "TelemostJoin"
$files = @("TelemostJoin.Addin.dll", "Vovremya.exe" | ForEach-Object { Join-Path $dir $_ } | Where-Object { Test-Path ($_ + ".new") })
if ($files.Count -eq 0) { exit 0 }
for ($i = 0; $i -lt 300; $i++) {
  try {
    foreach ($f in $files) { [IO.File]::Open($f, "Open", "ReadWrite", "None").Close() }
    foreach ($f in $files) {
      Copy-Item ($f + ".new") $f -Force -ErrorAction Stop
      Remove-Item ($f + ".new") -Force
    }
    Write-Host "Swapped the add-in DLL and the tray exe"
    exit 0
  } catch { Start-Sleep -Seconds 2 }
}
Write-Host "Still locked. Quit Outlook and the Вовремя tray icon, then run this script again."
exit 1
'@ | Set-Content -LiteralPath $swap -Encoding UTF8
    Write-Warning "Add-in files are locked. Quit Outlook and the Вовремя tray icon; Apply-NewDll.ps1 will replace both."
    Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile","-ExecutionPolicy","Bypass","-File",$swap -WindowStyle Hidden
}
Write-Host "Built: $dll"
