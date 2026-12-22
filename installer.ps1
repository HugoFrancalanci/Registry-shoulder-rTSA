# Installation du registre sur ce PC : vérifie Python, openpyxl et les chemins de config.json,
# puis crée le raccourci « Registre épaule » sur le bureau.
# Lancement : powershell -ExecutionPolicy Bypass -File .\installer.ps1
$ErrorActionPreference = 'Stop'
$dossier = Split-Path -Parent $MyInvocation.MyCommand.Path

$python = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $python) { Write-Host 'Python introuvable : installer Python 3.12 (python.org), cocher « Add to PATH ».' -ForegroundColor Red; exit 1 }
Write-Host "Python : $python"

& $python -c "import openpyxl" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Installation de openpyxl...'
    & $python -m pip install --user openpyxl
}

Write-Host 'Chemins des sources (config.json + config.local.json) :'
& $python -I -B -c "import sys, os; sys.path.insert(0, r'$dossier'); import config_registre as c; cfg = c.charger(); [print(('  ok      ' if os.path.exists(v) else '  ABSENT  ') + k + ' : ' + v) for k, v in list(cfg['sources'].items()) + [('sauvegardes', cfg['sauvegardes'])]]"
Write-Host '  (un chemin ABSENT se corrige dans config.local.json, voir docs/GUIDE_TECHNIQUE.md)'

$vbs = Join-Path $dossier 'Ouvrir le registre.vbs'  # cherche pythonw.exe, sinon celui du PATH

$ws = New-Object -ComObject WScript.Shell
$lien = $ws.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Registre épaule.lnk'))
$lien.TargetPath = "$env:WINDIR\System32\wscript.exe"
$lien.Arguments = '"' + $vbs + '"'
$lien.WorkingDirectory = $dossier
$lien.IconLocation = (Join-Path $dossier 'static\registre.ico') + ',0'
$lien.Description = "Registre biomécanique de l'épaule symptomatique"
$lien.Save()
Write-Host 'Raccourci « Registre épaule » créé sur le bureau.' -ForegroundColor Green
