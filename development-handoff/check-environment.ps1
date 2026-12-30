$ErrorActionPreference = 'Stop'
Write-Output "Windows: $([Environment]::OSVersion.VersionString)"
Write-Output "64-bit OS: $([Environment]::Is64BitOperatingSystem)"
try {
    $net = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full'
    Write-Output ".NET Framework release: $($net.Release)"
} catch { Write-Output '.NET Framework release: unavailable' }
foreach ($name in @('python','git','powershell.exe')) {
    $cmd = Get-Command $name -ErrorAction SilentlyContinue
    if ($cmd) { Write-Output "$name available" } else { Write-Output "$name missing" }
}
$compiler = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
Write-Output "C# compiler: $(Test-Path -LiteralPath $compiler)"
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    Write-Output "Excel COM version: $($excel.Version)"
} catch { Write-Output "Excel COM unavailable: $($_.Exception.Message)" }
finally { if ($excel) { $excel.Quit() } }
