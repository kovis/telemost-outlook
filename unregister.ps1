#Requires -Version 5.1
$ErrorActionPreference = "Continue"
$deploy = Join-Path $env:LOCALAPPDATA "TelemostJoin"
$dll = Join-Path $deploy "TelemostJoin.Addin.dll"
$regasm = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\regasm.exe"
if (Test-Path $dll) {
    $unreg = Join-Path $deploy "TelemostJoin.unreg.reg"
    & $regasm $dll /unregister /regfile:$unreg 2>$null
    if (Test-Path $unreg) {
        $t = (Get-Content $unreg -Raw) -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'
        $p = Join-Path $deploy "TelemostJoin.unreg.HKCU.reg"
        Set-Content $p $t -Encoding Unicode
        reg import $p | Out-Null
    }
}
Remove-Item "HKCU:\Software\Microsoft\Office\Outlook\Addins\TelemostJoin.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Classes\TelemostJoin.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList" -Name "TelemostJoin.Connect" -ErrorAction SilentlyContinue
Write-Host "Unregistered Telemost Join"
