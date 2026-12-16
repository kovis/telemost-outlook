#Requires -Version 5.1
$ErrorActionPreference = "Stop"
$deploy = Join-Path $env:LOCALAPPDATA "TelemostJoin"
$dll = Join-Path $deploy "TelemostJoin.Addin.dll"
if (-not (Test-Path $dll)) { throw "Build first: .\build.ps1" }

$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"
$regfile = Join-Path $deploy "TelemostJoin.Addin.reg"
$hkcuReg = Join-Path $deploy "TelemostJoin.Addin.HKCU.reg"

& $regasm $dll /codebase /regfile:$regfile
if ($LASTEXITCODE -ne 0) { throw "regasm failed: $LASTEXITCODE" }
$text = Get-Content $regfile -Raw
$hkcu = $text -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'
Set-Content -Path $hkcuReg -Value $hkcu -Encoding Unicode
reg import $hkcuReg | Out-Null

$codeBase = ([Uri]$dll).AbsoluteUri
$clsid = '{E4A91C27-8B36-4F5D-A1E0-6C9D2B7F4835}'
foreach ($sub in @("InprocServer32", "InprocServer32\1.0.0.0")) {
    $p = "HKCU:\Software\Classes\CLSID\$clsid\$sub"
    if (Test-Path $p) { Set-ItemProperty -Path $p -Name "CodeBase" -Value $codeBase }
}

$progId = "TelemostJoin.Connect"
$key = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId"
New-Item -Path $key -Force | Out-Null
Set-ItemProperty -Path $key -Name "FriendlyName" -Value "Вовремя"
Set-ItemProperty -Path $key -Name "Description" -Value "Открывает Яндекс Телемост к началу встречи"
Set-ItemProperty -Path $key -Name "LoadBehavior" -Type DWord -Value 3
Set-ItemProperty -Path $key -Name "CommandLineSafe" -Type DWord -Value 0

$doNotDisable = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
New-Item -Path $doNotDisable -Force | Out-Null
New-ItemProperty -Path $doNotDisable -Name $progId -PropertyType DWord -Value 1 -Force | Out-Null

Write-Host "Registered: $dll"
Write-Host "Quit Outlook completely, then start it again."
Write-Host "Button: ribbon Вовремя → Автооткрытие. Log: $env:LOCALAPPDATA\TelemostJoin\join.log"
