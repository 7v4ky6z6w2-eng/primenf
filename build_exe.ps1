# ============================================================
#  Construction de Prime Import + installeur Windows (PowerShell)
#      powershell -ExecutionPolicy Bypass -File build_exe.ps1
#  Resultat :
#      dist\PrimeImport\PrimeImport.exe          (l'application)
#      installeur\PrimeImport-Setup-X.Y.Z.exe    (a donner aux clients)
# ============================================================
#  Prerequis (une seule fois) :
#   1. py gestion_licences.py init   -> cree la paire de cles de licence
#   2. Inno Setup 6 (gratuit) pour l'installeur : https://jrsoftware.org/isdl.php
#  Python est detecte automatiquement. Pour FORCER une version
#  (ex. 32 bits pour un Firebird 2.5 32 bits) :
#      .\build_exe.ps1 -Py "py -3.11-32"
# ============================================================

#  Sans installation : le build cree aussi installeur\PrimeImport-portable-X.Y.Z.zip
#  (dossier complet a decompresser). Pour UN SEUL .exe :  .\build_exe.ps1 -OneFile
# ============================================================

param([string]$Py = "", [switch]$OneFile)
Set-Location -Path $PSScriptRoot

if (-not (Test-Path "licence_public.txt")) {
    Write-Host "licence_public.txt introuvable." -ForegroundColor Red
    Write-Host "Creez d'abord vos cles de licence (une seule fois) :  py gestion_licences.py init"
    exit 1
}

function Find-Python {
    $candidates = @(
        @('py','-3.14'), @('py','-3.13'), @('py','-3.12'), @('py','-3.11'),
        @('py','-3.10'), @('py','-3.9'), @('py','-3'), @('py'), @('python')
    )
    foreach ($c in $candidates) {
        $exe  = $c[0]
        $rest = @($c[1..($c.Count - 1)])
        try {
            & $exe @rest --version *> $null 2>&1
            if ($LASTEXITCODE -eq 0) { return ,@($exe, $rest) }
        } catch { }
    }
    return $null
}

if ($Py -ne "") {
    $parts = $Py.Split(' ')
    $pyExe = $parts[0]; $pyArgs = @($parts[1..($parts.Count - 1)])
} else {
    $found = Find-Python
    if ($null -eq $found) {
        Write-Host "Aucun Python trouve." -ForegroundColor Red
        Write-Host "Installez Python depuis https://www.python.org/downloads/ (cochez 'Add to PATH')."
        Write-Host "Versions detectees :" -ForegroundColor Yellow
        try { py -0 } catch { }
        exit 1
    }
    $pyExe = $found[0]; $pyArgs = $found[1]
}

Write-Host "== Python utilise ==" -ForegroundColor Cyan
Write-Host ("  " + $pyExe + " " + ($pyArgs -join ' '))
& $pyExe @pyArgs --version
& $pyExe @pyArgs -c "import struct; print('Architecture :', struct.calcsize('P')*8, 'bits')"

Write-Host "`n== Installation des dependances ==" -ForegroundColor Cyan
& $pyExe @pyArgs -m pip install --upgrade pip
& $pyExe @pyArgs -m pip install pyinstaller -r requirements-gui.txt
if ($LASTEXITCODE -ne 0) { Write-Host "Echec d'installation des dependances." -ForegroundColor Red; exit 1 }

# --- Version (lue dans le code) + fiche "Proprietes" de l'exe ---
$ver = (Select-String -Path import_bon_reception_gui.py -Pattern 'APP_VERSION = "([^"]+)"').Matches[0].Groups[1].Value
$v4 = ($ver.Split('.') + @('0','0','0'))[0..3] -join ','
New-Item -ItemType Directory -Force -Path build | Out-Null
@"
VSVersionInfo(
  ffi=FixedFileInfo(filevers=($v4), prodvers=($v4), mask=0x3f, flags=0x0,
                    OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040C04B0', [
      StringStruct('CompanyName', 'Prime Office'),
      StringStruct('FileDescription', 'Prime Import - import des bons fournisseurs'),
      StringStruct('FileVersion', '$ver'),
      StringStruct('InternalName', 'PrimeImport'),
      StringStruct('LegalCopyright', 'Prime Office'),
      StringStruct('OriginalFilename', 'PrimeImport.exe'),
      StringStruct('ProductName', 'Prime Import'),
      StringStruct('ProductVersion', '$ver')])]),
    VarFileInfo([VarStruct('Translation', [1036, 1200])])
  ]
)
"@ | Set-Content -Encoding UTF8 build\version_info.txt

Write-Host "`n== Construction de l'application (version $ver) ==" -ForegroundColor Cyan
# --onedir (defaut) : demarrage rapide (pas de decompression a chaque lancement).
# --onefile (-OneFile) : un seul PrimeImport.exe, plus lent a chaque action.
# --collect-all : modules importes dynamiquement, a forcer.
$mode = if ($OneFile) { "--onefile" } else { "--onedir" }
& $pyExe @pyArgs -m PyInstaller --noconfirm --clean $mode --windowed `
    --name PrimeImport `
    --icon assets\app.ico `
    --version-file build\version_info.txt `
    --collect-all openpyxl `
    --collect-all et_xmlfile `
    --collect-all fdb `
    --collect-all pikepdf `
    --collect-all pdfplumber `
    --collect-all pdfminer `
    --collect-all fontTools `
    --hidden-import licence `
    --add-data "import_bon_reception.py;." `
    --add-data "nettoyer_articles.py;." `
    --add-data "reparer_encodage.py;." `
    --add-data "licence_public.txt;." `
    --add-data "assets;assets" `
    import_bon_reception_gui.py
if ($LASTEXITCODE -ne 0) { Write-Host "Echec de la construction." -ForegroundColor Red; exit 1 }
New-Item -ItemType Directory -Force -Path installeur | Out-Null

if ($OneFile) {
    Copy-Item dist\PrimeImport.exe "installeur\PrimeImport-$ver.exe" -Force
    Write-Host "`nTermine ! Fichier unique a distribuer : installeur\PrimeImport-$ver.exe" -ForegroundColor Green
    Write-Host "  (Un seul fichier, mais chaque lancement / recherche / enregistrement prend quelques secondes de plus.)"
    exit 0
}
Write-Host "Application construite : dist\PrimeImport\PrimeImport.exe" -ForegroundColor Green

# --- Version portable (sans installation) : le dossier complet en ZIP ---
$zip = "installeur\PrimeImport-portable-$ver.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path dist\PrimeImport -DestinationPath $zip
Write-Host "Version portable (sans installation) : $zip" -ForegroundColor Green

# --- Installeur (Inno Setup) ---
Write-Host "`n== Creation de l'installeur ==" -ForegroundColor Cyan
$iscc = @("${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
          "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
          "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe") |
        Where-Object { Test-Path $_ } | Select-Object -First 1
if ($iscc) {
    & $iscc "/DMyAppVersion=$ver" installer.iss
    if ($LASTEXITCODE -ne 0) { Write-Host "Echec de l'installeur." -ForegroundColor Red; exit 1 }
    Write-Host "`nTermine ! Installeur a distribuer : installeur\PrimeImport-Setup-$ver.exe" -ForegroundColor Green
} else {
    Write-Host "Inno Setup n'est pas installe : pas d'installeur cree." -ForegroundColor Yellow
    Write-Host "  -> Installez-le (gratuit) : https://jrsoftware.org/isdl.php puis relancez ce script."
    Write-Host "  -> En attendant, le dossier dist\PrimeImport fonctionne tel quel (copier tout le dossier)."
}
