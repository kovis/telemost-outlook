#Requires -Version 5.1
# Ставит надстройку в профиль текущего пользователя. Права администратора не нужны.
# Запуск из папки, где лежат TelemostJoin.Addin.dll и Extensibility.dll:
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
# Снятие:
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -Remove
param([switch]$Remove)

$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$deploy = Join-Path $env:LOCALAPPDATA "TelemostJoin"
$progId = "TelemostJoin.Connect"
$clsid = "{E4A91C27-8B36-4F5D-A1E0-6C9D2B7F4835}"
$addinKey = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId"

if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) {
    throw "Сначала полностью выйдите из Outlook: Файл → Выход. Затем запустите скрипт снова."
}

if ($Remove) {
    Remove-Item $addinKey -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item "HKCU:\Software\Classes\$progId" -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item "HKCU:\Software\Classes\CLSID\$clsid" -Recurse -Force -ErrorAction SilentlyContinue
    Remove-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList" -Name $progId -ErrorAction SilentlyContinue
    Write-Host "Надстройка снята. Папка $deploy осталась, её можно удалить вручную."
    exit 0
}

$srcDll = Join-Path $here "TelemostJoin.Addin.dll"
$srcExt = Join-Path $here "Extensibility.dll"
if (-not (Test-Path $srcDll)) { throw "Рядом со скриптом нет TelemostJoin.Addin.dll" }
if (-not (Test-Path $srcExt)) { throw "Рядом со скриптом нет Extensibility.dll" }

New-Item -ItemType Directory -Force -Path $deploy | Out-Null
Copy-Item $srcDll (Join-Path $deploy "TelemostJoin.Addin.dll") -Force
Copy-Item $srcExt (Join-Path $deploy "Extensibility.dll") -Force

$dll = Join-Path $deploy "TelemostJoin.Addin.dll"
$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"
if (-not (Test-Path $regasm)) { $regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\regasm.exe" }
if (-not (Test-Path $regasm)) { throw "Нужен .NET Framework 4." }

$regfile = Join-Path $deploy "TelemostJoin.Addin.reg"
$hkcuReg = Join-Path $deploy "TelemostJoin.Addin.HKCU.reg"
& $regasm $dll /codebase /regfile:$regfile
if ($LASTEXITCODE -ne 0) { throw "regasm failed: $LASTEXITCODE" }
$hkcu = (Get-Content $regfile -Raw) -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'
Set-Content -Path $hkcuReg -Value $hkcu -Encoding Unicode
reg import $hkcuReg | Out-Null

$codeBase = ([Uri]$dll).AbsoluteUri
foreach ($sub in @("InprocServer32", "InprocServer32\1.0.0.0")) {
    $p = "HKCU:\Software\Classes\CLSID\$clsid\$sub"
    if (Test-Path $p) { Set-ItemProperty -Path $p -Name "CodeBase" -Value $codeBase }
}

New-Item -Path $addinKey -Force | Out-Null
Set-ItemProperty -Path $addinKey -Name "FriendlyName" -Value "Вовремя"
Set-ItemProperty -Path $addinKey -Name "Description" -Value "Открывает Яндекс Телемост к началу встречи"
Set-ItemProperty -Path $addinKey -Name "LoadBehavior" -Type DWord -Value 3
Set-ItemProperty -Path $addinKey -Name "CommandLineSafe" -Type DWord -Value 0

$doNotDisable = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
New-Item -Path $doNotDisable -Force | Out-Null
New-ItemProperty -Path $doNotDisable -Name $progId -PropertyType DWord -Value 1 -Force | Out-Null

Write-Host "Готово: $dll"
Write-Host "Откройте Outlook. Кнопка на вкладках Почта, Календарь и Встреча: Вовремя → Автооткрытие."
