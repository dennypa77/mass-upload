param(
    [Parameter(Mandatory = $true)]
    [string]$Config,
    [switch]$CekFolder,
    [switch]$Outline
)

$ErrorActionPreference = 'Stop'
$configPath = (Resolve-Path -LiteralPath $Config).Path
$worker = Join-Path $PSScriptRoot 'unduh_bahan_host.py'
$python = (Get-Command python -CommandType Application | Select-Object -First 1).Source
$directory = Join-Path $env:LOCALAPPDATA 'HOG\Unduh Bahan Desain Host'
New-Item -ItemType Directory -Path $directory -Force | Out-Null
$log = Join-Path $directory 'worker.log'
$user = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$name = 'HOG - Unduh Bahan Desain Host'
if ($Outline) {
    $foto = Get-ScheduledTask -TaskName 'HOG Desain Host Foto', 'Desain Host' -ErrorAction SilentlyContinue |
        Where-Object State -NE 'Disabled'
    if ($foto) {
        throw 'Jadikan PC ini khusus Outline dahulu. Dua pengambil CorelDRAW dapat mengganggu dokumen aktif.'
    }
    $name = 'HOG - Outline Desain Host'
    $worker = Join-Path $PSScriptRoot 'outline_host.py'
    $log = Join-Path $directory 'outline.log'
}

# Google Drive tersedia saat pengguna ini masuk. Jangan mengambil job CorelDRAW
# dari PC yang hanya disiapkan untuk mengunduh bahan.
function Quote-PowerShell([string]$Value) {
    return "'" + $Value.Replace("'", "''") + "'"
}

$workerArg = Quote-PowerShell $worker
$configArg = Quote-PowerShell $configPath
$pythonArg = Quote-PowerShell $python
$logArg = Quote-PowerShell $log
$opsiCek = if ($CekFolder -and -not $Outline) { ' --cek-folder' } else { '' }
$command = '$ErrorActionPreference = ''Stop''; ' + "& $pythonArg -u $workerArg --config $configArg --pantau$opsiCek *>> $logArg; exit " + '$LASTEXITCODE'
$encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($command))
$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -NonInteractive -WindowStyle Hidden -EncodedCommand $encoded" -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -Hidden -StartWhenAvailable -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 5 -RestartInterval (New-TimeSpan -Minutes 1)
$lama = Get-ScheduledTask -TaskName $name -ErrorAction SilentlyContinue
if ($lama.State -eq 'Running') {
    Stop-ScheduledTask -TaskName $name
}
Register-ScheduledTask -TaskName $name -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force | Out-Null
Start-ScheduledTask -TaskName $name
Write-Output "Pengambil bahan dijalankan. Log berada di $log"
