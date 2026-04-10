# compile_winps.ps1 - Compilation LiveWebNQ via Windows PowerShell 5.1
$ErrorActionPreference = "Stop"

Write-Host "========================================"
Write-Host "LiveWebNQ - Compilateur WinPS 5.1"
Write-Host "========================================"

# Verifier fichiers source
$srcFiles = @("src\ModuleUtils.bas", "src\ThisPresentation.bas", "src\ModuleWebForm.bas")
foreach ($f in $srcFiles) {
    if (-not (Test-Path $f)) { Write-Host "[ERREUR] Manquant: $f"; exit 1 }
}
Write-Host "[OK] Fichiers source verifies"

# Supprimer XLSTART pour eviter le verrouillage
$xlstart = "$env:APPDATA\Microsoft\PowerPoint\XLSTART"
Remove-Item "$xlstart\LiveWebNQ.*" -Force -ErrorAction SilentlyContinue

# Tuer PowerPoint
Get-Process powerpnt -ErrorAction SilentlyContinue | ForEach-Object {
    Write-Host "Fermeture de PowerPoint (PID $($_.Id))..."
    $_ | Stop-Process -Force
}
Start-Sleep -Seconds 10

# Preparer build
$buildDir = "X:\LiveWebPPTX\build"
if (-not (Test-Path $buildDir)) { New-Item $buildDir -ItemType Directory | Out-Null }
Remove-Item "$buildDir\LiveWebNQ*" -Force -ErrorAction SilentlyContinue

# Activer l'acces VBA project object model (requis pour l'import)
$regPath = "HKCU:\SOFTWARE\Microsoft\Office\16.0\PowerPoint\Security"
$curVBOM = (Get-ItemProperty -Path $regPath -Name "AccessVBOM" -ErrorAction SilentlyContinue).AccessVBOM
if ($curVBOM -ne 1) {
    Write-Host "Activation de l'acces VBA Project Object Model..."
    Set-ItemProperty -Path $regPath -Name "AccessVBOM" -Value 1 -Type DWord
}

# IE11 Browser Emulation pour le controle WebBrowser
$featurePath = "HKCU:\SOFTWARE\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION"
if (-not (Test-Path $featurePath)) { New-Item -Path $featurePath -Force | Out-Null }
Set-ItemProperty -Path $featurePath -Name "POWERPNT.EXE" -Value 11001 -Type DWord
Write-Host "IE11 Browser Emulation configure"

# === CONNEXION COM ===
Add-Type -AssemblyName System.Windows.Forms
Write-Host "Lancement de PowerPoint..."
Start-Process "C:\Program Files\Microsoft Office\root\Office16\powerpnt.exe"
Start-Sleep -Seconds 15

# Envoyer Escape pour fermer l'ecran d'accueil
for ($e = 1; $e -le 3; $e++) {
    [System.Windows.Forms.SendKeys]::SendWait('{ESCAPE}')
    Start-Sleep -Seconds 3
}

# Connecter via GetActiveObject avec validation
Write-Host "Connexion COM..."
$ppt = $null
for ($i = 1; $i -le 20; $i++) {
    try {
        $obj = [System.Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
        # Valider que l'objet repond vraiment
        $testName = $obj.Name
        if ($testName) {
            $ppt = $obj
            Write-Host "  [OK] Connecte: $testName (tentative $i)"
            break
        }
    } catch {}
    Write-Host "  Tentative $i/20..."
    if ($i % 4 -eq 0) {
        [System.Windows.Forms.SendKeys]::SendWait('{ESCAPE}')
    }
    Start-Sleep -Seconds 2
}

if ($null -eq $ppt) {
    Write-Host "[ERREUR] Impossible de se connecter a PowerPoint"
    Get-Process powerpnt -ErrorAction SilentlyContinue | Stop-Process -Force
    exit 1
}

# Fermer les presentations existantes avec retry
Write-Host "Fermeture des presentations existantes..."
for ($r = 1; $r -le 5; $r++) {
    try {
        while ($ppt.Presentations.Count -gt 0) {
            $ppt.Presentations.Item(1).Close()
        }
        break
    } catch {
        Start-Sleep -Seconds 2
    }
}

# Creer presentation avec retry
Write-Host "Creation presentation..."
$presentation = $null
for ($r = 1; $r -le 10; $r++) {
    try {
        $presentation = $ppt.Presentations.Add()
        if ($null -ne $presentation) {
            Write-Host "  [OK] Presentation creee (tentative $r)"
            break
        }
    } catch {
        Write-Host "  Retry $r/10 - $($_.Exception.Message)"
        Start-Sleep -Seconds 3
    }
}

if ($null -eq $presentation) {
    Write-Host "[ERREUR] Impossible de creer une presentation"
    try { $ppt.Quit() } catch {}
    Get-Process powerpnt -ErrorAction SilentlyContinue | Stop-Process -Force
    exit 1
}

# Importer les modules VBA
Write-Host "Import des modules VBA..."
$vbProject = $null
for ($r = 1; $r -le 5; $r++) {
    try {
        $vbProject = $presentation.VBProject
        if ($null -ne $vbProject) {
            $null = $vbProject.VBComponents.Count
            Write-Host "  [OK] VBProject accessible ($($vbProject.VBComponents.Count) composants)"
            break
        }
    } catch {
        Write-Host "  VBProject retry $r/5 - $($_.Exception.Message)"
        Start-Sleep -Seconds 2
        $vbProject = $null
    }
}

if ($null -eq $vbProject) {
    Write-Host "[ERREUR] VBProject non accessible. Verifiez:"
    Write-Host "  Fichier > Options > Centre de gestion de la confidentialite"
    Write-Host "  > Parametres > Parametres des macros"
    Write-Host "  > Cocher 'Acceder au modele objet des projets VBA'"
    try { $ppt.Quit() } catch {}
    Get-Process powerpnt -ErrorAction SilentlyContinue | Stop-Process -Force
    exit 1
}

foreach ($f in $srcFiles) {
    $fullPath = (Resolve-Path $f).Path
    Write-Host "  Import: $f"
    try {
        $vbProject.VBComponents.Import($fullPath) | Out-Null
        Write-Host "    [OK]"
    } catch {
        Write-Host "    [ERREUR] $_"
        exit 1
    }
}
Write-Host "[OK] Modules importes ($($vbProject.VBComponents.Count) composants)"

# ========================================
# Creer le UserForm frmLiveWeb (sans bordure, WebBrowser)
# ========================================
Write-Host "Creation du UserForm frmLiveWeb..."
try {
    $formComp = $vbProject.VBComponents.Add(3) # vbext_ct_MSForm
    $formComp.Name = "frmLiveWeb"
    $formComp.Properties.Item("Caption").Value = ""
    $formComp.Properties.Item("Width").Value = 900
    $formComp.Properties.Item("Height").Value = 600
    $formComp.Properties.Item("StartUpPosition").Value = 1
    $formComp.Properties.Item("BorderStyle").Value = 0 # fmBorderStyleNone

    $d = $formComp.Designer

    # WebBrowser remplit tout le formulaire
    $wb = $d.Controls.Add("Shell.Explorer.2", "WebBrowser1")
    $wb.Left = 0
    $wb.Top = 0
    $wb.Width = 900
    $wb.Height = 600

    # Code VBA du formulaire
    $lines = @(
        "Private Sub UserForm_Initialize()"
        "    Me.WebBrowser1.Silent = True"
        "End Sub"
        ""
        "Public Sub NavigateTo(ByVal sUrl As String)"
        "    Me.WebBrowser1.Navigate sUrl"
        "End Sub"
        ""
        "Public Sub RefreshPage()"
        "    Me.WebBrowser1.Refresh"
        "End Sub"
    )
    $vbaCode = $lines -join "`r`n"
    $formComp.CodeModule.AddFromString($vbaCode)

    Write-Host "  [OK] UserForm cree ($($vbProject.VBComponents.Count) composants)"
} catch {
    Write-Host "  [WARN] UserForm echoue: $_"
    Write-Host "  Le plugin utilisera Edge comme navigateur de secours"
}

# Sauvegarder en .pptm
$pptmPath = "$buildDir\LiveWebNQ_temp.pptm"
$outputPath = "$buildDir\LiveWebNQ.ppam"

Write-Host "Sauvegarde..."
for ($r = 1; $r -le 5; $r++) {
    try {
        [void]$presentation.SaveCopyAs($pptmPath)
        Write-Host "  [OK] SaveCopyAs reussi"
        break
    } catch {
        Write-Host "  SaveCopyAs retry $r/5..."
        Start-Sleep -Seconds 2
    }
}

# Fermer PowerPoint
try { $presentation.Close() } catch {}
try { $ppt.Quit() } catch {}
Start-Sleep -Seconds 3
Get-Process powerpnt -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2

if (-not (Test-Path $pptmPath)) {
    Write-Host "[ERREUR] Fichier PPTM non genere"
    exit 1
}

# Convertir .pptm -> .ppam (patcher Content_Types.xml)
Write-Host "Conversion PPTM -> PPAM..."
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$zip = [System.IO.Compression.ZipFile]::Open($pptmPath, 'Update')
$entry = $zip.GetEntry('[Content_Types].xml')

$stream = $entry.Open()
$reader = New-Object System.IO.StreamReader($stream)
$content = $reader.ReadToEnd()
$reader.Close()
$stream.Close()

$content = $content.Replace('presentation.macroEnabled.main+xml', 'addin.macroEnabled.main+xml')
if ($content -notmatch 'addin\.macroEnabled') {
    Write-Host "[ERREUR] Patch Content_Types.xml echoue!"
    $zip.Dispose()
    exit 1
}
Write-Host "  [OK] Content_Types.xml patche"

$entry.Delete()
$newEntry = $zip.CreateEntry('[Content_Types].xml', [System.IO.Compression.CompressionLevel]::Optimal)
$writer = New-Object System.IO.StreamWriter($newEntry.Open())
$writer.Write($content)
$writer.Close()

$zip.Dispose()

Move-Item $pptmPath $outputPath -Force
Write-Host "  [OK] Conversion PPAM reussie"

# Installer dans XLSTART
if (-not (Test-Path $xlstart)) { New-Item $xlstart -ItemType Directory | Out-Null }
Remove-Item "$xlstart\LiveWebNQ.*" -Force -ErrorAction SilentlyContinue
Copy-Item $outputPath "$xlstart\LiveWebNQ.ppam" -Force

$size = (Get-Item $outputPath).Length
Write-Host ""
Write-Host "========================================"
Write-Host "COMPILATION REUSSIE!"
Write-Host "========================================"
Write-Host "Fichier: $outputPath ($size bytes)"
Write-Host "Installe: $xlstart\LiveWebNQ.ppam"
Write-Host ""
Write-Host "Ouvrez PowerPoint pour tester!"
