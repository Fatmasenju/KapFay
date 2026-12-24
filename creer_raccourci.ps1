$dossier = Split-Path -Parent $MyInvocation.MyCommand.Path
$lanceur = Join-Path $dossier 'kapfay.pyw'

# pythonw.exe (Python sans fenetre noire), trouve via le lanceur py
$pyw = $null
foreach ($cmd in @('py', 'python')) {
    try {
        $exe = & $cmd -3 -c "import sys;print(sys.executable)" 2>$null
        if (-not $exe) { $exe = & $cmd -c "import sys;print(sys.executable)" 2>$null }
        if ($exe) {
            $cand = Join-Path (Split-Path $exe -Parent) 'pythonw.exe'
            if (Test-Path $cand) { $pyw = $cand; break }
        }
    } catch {}
}
if ($pyw) {
    $cible = $pyw
    $arguments = '"' + $lanceur + '"'
} else {
    $cible = Join-Path $dossier 'LANCER_RELANCES.bat'
    $arguments = ''
}

$emplacements = @(
    [Environment]::GetFolderPath('Desktop'),
    (Join-Path ([Environment]::GetFolderPath('StartMenu')) 'Programs')
)
$wsh = New-Object -ComObject WScript.Shell
foreach ($e in $emplacements) {
    $s = $wsh.CreateShortcut((Join-Path $e 'KapFay.lnk'))
    $s.TargetPath = $cible
    $s.Arguments = $arguments
    $s.WorkingDirectory = $dossier
    $s.IconLocation = (Join-Path $dossier 'assets\kfay27.ico') + ',0'
    $s.Description = 'KapFay - relances clients KAP'
    $s.Save()
}
Write-Host ''
Write-Host ('Lanceur utilise : ' + $cible)
Write-Host 'KapFay est pret : sur ton bureau et dans le menu Demarrer (touche Windows puis KapFay).'
