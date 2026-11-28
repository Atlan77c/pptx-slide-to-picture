<#
.SYNOPSIS
  Fabrique le package Windows autonome du convertisseur (aucune installation requise sur les postes cibles).

.DESCRIPTION
  A lancer UNE FOIS, sur un poste de build disposant d'un JDK 17+ complet (avec jlink et jmods) et de Maven.
  Produit  dist\pptx2picture\  contenant :
      runtime\          runtime Java minimal (jlink), sans JDK a installer
      lib\pptx2picture.jar  fat jar (code + Apache POI + Batik + dependances)
      convert.bat       lanceur en ligne de commande
      python\pptx2picture.py  wrapper Python (sans dependance)
  Le dossier est relocalisable : copier-le tel quel sur les autres postes Windows 64 bits.

.EXAMPLE
  .\build-dist.ps1
  .\build-dist.ps1 -RunTests
#>
param(
    [string]$OutDir = (Join-Path $PSScriptRoot "dist"),
    [switch]$RunTests,
    [switch]$SkipMaven   # Maven deja lance a la main : utilise le fat jar existant dans target\
)

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

function Invoke-Native {
    param([string]$Description, [scriptblock]$Command)
    & $Command
    if ($LASTEXITCODE -ne 0) { throw "$Description a echoue (code $LASTEXITCODE)" }
}

# --- Outils -----------------------------------------------------------------
foreach ($tool in "java", "jlink", "jdeps", "mvn") {
    if (-not (Get-Command $tool -ErrorAction SilentlyContinue)) {
        throw "'$tool' introuvable dans le PATH. Installer un JDK 17+ complet (ex. Temurin 21) et Maven, puis rouvrir le terminal."
    }
}
$jmods = Join-Path (Split-Path (Split-Path (Get-Command jlink).Source)) "jmods"
if (-not (Test-Path $jmods)) { throw "Le JDK utilise n'a pas de dossier 'jmods' ($jmods) : jlink exige un JDK complet, pas un JRE." }

# --- 1. Fat jar -------------------------------------------------------------
if ($SkipMaven) {
    Write-Host "==> Maven saute (-SkipMaven) : utilisation du fat jar existant" -ForegroundColor Yellow
} else {
    [string[]]$mvnArgs = @("-B", "-Pdist", "clean", "package", "-Dmaven.javadoc.skip=true", "-Dmaven.source.skip=true")
    if (-not $RunTests) { $mvnArgs += "-DskipTests" }
    Write-Host "==> Maven : fat jar (profil dist)" -ForegroundColor Cyan
    Write-Host "    mvn $($mvnArgs -join ' ')"
    Invoke-Native "mvn package" { & mvn $mvnArgs }
}
$fatJar = Get-ChildItem target -Filter "*-cli.jar" | Select-Object -First 1
if (-not $fatJar) { throw "Fat jar '*-cli.jar' introuvable dans target\" }

# --- 2. Runtime Java minimal (jlink) ----------------------------------------
Write-Host "==> jdeps : modules Java necessaires" -ForegroundColor Cyan
# jdeps peut afficher des avertissements ("Module Warning: split package...") sur stdout :
# on ne garde que la ligne qui est une vraie liste de modules (ex. java.base,java.desktop).
$depsRaw = & jdeps --multi-release 17 --ignore-missing-deps --print-module-deps $fatJar.FullName 2>$null
$deps = ($depsRaw | Where-Object { $_ -match '^[A-Za-z0-9_.,]+$' } | Select-Object -Last 1)
if (-not $deps) { Write-Host "    (jdeps sans liste exploitable : on utilise la liste de securite seule)" -ForegroundColor Yellow; $deps = "java.base" }
# Ajouts de securite : modules charges par reflexion / SPI que jdeps ne voit pas.
$extra = "java.desktop,java.xml,java.logging,java.naming,java.sql,java.prefs,java.management,jdk.unsupported,jdk.crypto.ec,java.xml.crypto"
$modules = (($deps -split ",") + ($extra -split ",") | Where-Object { $_ } | Sort-Object -Unique) -join ","
Write-Host "    modules : $modules"

$pkg = Join-Path $OutDir "pptx2picture"
if (Test-Path $pkg) { Remove-Item $pkg -Recurse -Force }
New-Item -ItemType Directory -Path (Join-Path $pkg "lib") | Out-Null

Write-Host "==> jlink : runtime embarque" -ForegroundColor Cyan
Invoke-Native "jlink" {
    jlink --add-modules $modules --output (Join-Path $pkg "runtime") --strip-debug --no-header-files --no-man-pages --compress=2
}

# --- 3. Assemblage ----------------------------------------------------------
Copy-Item $fatJar.FullName (Join-Path $pkg "lib\pptx2picture.jar")
Copy-Item (Join-Path $PSScriptRoot "dist-files\convert.bat") $pkg
New-Item -ItemType Directory -Path (Join-Path $pkg "python") | Out-Null
Copy-Item (Join-Path $PSScriptRoot "python\pptx2picture.py") (Join-Path $pkg "python")

# --- 4. Controle ------------------------------------------------------------
Write-Host "==> Controle" -ForegroundColor Cyan
Invoke-Native "controle --help" { & (Join-Path $pkg "runtime\bin\java.exe") -jar (Join-Path $pkg "lib\pptx2picture.jar") --help | Out-Null }

$size = [math]::Round(((Get-ChildItem $pkg -Recurse | Measure-Object Length -Sum).Sum) / 1MB)
Write-Host ""
Write-Host "OK : $pkg  (~$size Mo)" -ForegroundColor Green
Write-Host "Test rapide :"
Write-Host "  $pkg\convert.bat mon_fichier.pptx --slides 1 --out test.png"
