#Requires -Version 5.1
<#
.SYNOPSIS
    Installs SpamReporter macro into Microsoft Outlook automatically.

.DESCRIPTION
    - Sets macro security to "notify" (level 2)
    - Imports SpamReporter.bas into Outlook's VBA project via COM
    - Adds a "Report Spam" button to the Quick Access Toolbar
    - Revokes temporary VBA object model access when done

.NOTES
    No admin rights required. Run as current user.
    Outlook must be installed. Script closes Outlook if running.
#>

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$BasFile   = Join-Path $ScriptDir "SpamReporter.bas"

# ── UI helpers ───────────────────────────────────────────────
function Write-Banner {
    Write-Host ""
    Write-Host "  +-------------------------------------------------+" -ForegroundColor DarkCyan
    Write-Host "  |   Spam Reporter  -  Outlook Installer           |" -ForegroundColor White
    Write-Host "  |   github.com/void143/outlook-spam-reporter      |" -ForegroundColor DarkGray
    Write-Host "  +-------------------------------------------------+" -ForegroundColor DarkCyan
    Write-Host ""
}
function Write-Step($msg)  { Write-Host "  [..] $msg" -ForegroundColor Cyan }
function Write-OK($msg)    { Write-Host "  [OK] $msg" -ForegroundColor Green }
function Write-Warn($msg)  { Write-Host "  [!!] $msg" -ForegroundColor Yellow }
function Write-Err($msg)   { Write-Host "  [XX] $msg" -ForegroundColor Red }

Write-Banner

# ── Pre-flight checks ────────────────────────────────────────
if (-not (Test-Path $BasFile)) {
    Write-Err "SpamReporter.bas not found next to this script."
    Write-Err "Expected: $BasFile"
    exit 1
}

# Detect installed Office version from registry
$officeVersion = Get-ChildItem "HKCU:\Software\Microsoft\Office" -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d+\.\d+$' } |
    Sort-Object   { [decimal]$_.PSChildName } |
    Select-Object -Last 1 -ExpandProperty PSChildName

if (-not $officeVersion) { $officeVersion = "16.0" }
Write-OK "Office version detected: $officeVersion"

$secPath = "HKCU:\Software\Microsoft\Office\$officeVersion\Outlook\Security"

# ── Close Outlook ────────────────────────────────────────────
$outlookProc = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
if ($outlookProc) {
    Write-Step "Outlook is running — closing it..."
    $outlookProc | Stop-Process -Force
    Start-Sleep -Seconds 3
    Write-OK "Outlook closed"
}

# ── Registry: macro security ─────────────────────────────────
Write-Step "Configuring macro security..."
if (-not (Test-Path $secPath)) { New-Item -Path $secPath -Force | Out-Null }

# Level 2 = "Notifications for all macros" (user can approve on first run)
Set-ItemProperty -Path $secPath -Name "Level"      -Value 2 -Type DWord -Force
# Temporarily allow VBA object model access so we can import the module
Set-ItemProperty -Path $secPath -Name "AccessVBOM" -Value 1 -Type DWord -Force
Write-OK "Macro level set to 2 (notify), VBA project access enabled"

# ── Import macro via COM ─────────────────────────────────────
Write-Step "Importing SpamReporter into Outlook VBA project..."
$outlook = $null
try {
    $outlook = New-Object -ComObject Outlook.Application

    # Give Outlook a moment to initialise its VBA engine
    Start-Sleep -Milliseconds 800

    $vbProject = $outlook.VBE.ActiveVBProject

    # Remove stale copy if present
    $toRemove = $vbProject.VBComponents | Where-Object { $_.Name -eq "SpamReporter" }
    if ($toRemove) {
        $vbProject.VBComponents.Remove($toRemove)
        Write-Warn "Removed previous SpamReporter module"
    }

    $vbProject.VBComponents.Import($BasFile) | Out-Null
    Write-OK "SpamReporter module imported successfully"

} catch {
    Write-Err "Failed to import macro: $_"
    Write-Warn "Possible cause: Outlook is in Protected View or VBA project is locked."
    Write-Warn "Try running Outlook once manually, then re-run this installer."
} finally {
    if ($outlook) {
        $outlook.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null
        $outlook = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

# ── Revoke VBA object model access (security hygiene) ────────
Set-ItemProperty -Path $secPath -Name "AccessVBOM" -Value 0 -Type DWord -Force
Write-OK "VBA object model access revoked"

# ── Write QAT button ─────────────────────────────────────────
Write-Step "Adding 'Report Spam' button to Quick Access Toolbar..."

$qatFile = "$env:APPDATA\Microsoft\Office\Outlook.officeUI"
$msoNs   = "http://schemas.microsoft.com/office/2009/07/customui"

$newButton = @{
    id        = "SpamReporterBtn"
    label     = "Report Spam"
    imageMso  = "BlockSender"          # built-in Office "block sender" icon
    onAction  = "ReportSpamBtn"        # matches Public Sub ReportSpamBtn(control As Object)
    screentip = "Report Spam"
    supertip  = "Look up RDAP abuse contacts and send an X-ARF formatted spam report."
}

function Add-QATButton($xmlDoc, $ns, $attrs) {
    # Ensure ribbon/qat/documentControls path exists
    $ribbon = $xmlDoc.SelectSingleNode("//mso:ribbon", $ns)
    if (-not $ribbon) {
        $ribbon = $xmlDoc.CreateElement("mso", "ribbon", $msoNs)
        $xmlDoc.DocumentElement.AppendChild($ribbon) | Out-Null
    }
    $qat = $xmlDoc.SelectSingleNode("//mso:qat", $ns)
    if (-not $qat) {
        $qat = $xmlDoc.CreateElement("mso", "qat", $msoNs)
        $ribbon.AppendChild($qat) | Out-Null
    }
    $docCtrl = $xmlDoc.SelectSingleNode("//mso:qat/mso:documentControls", $ns)
    if (-not $docCtrl) {
        $docCtrl = $xmlDoc.CreateElement("mso", "documentControls", $msoNs)
        $qat.AppendChild($docCtrl) | Out-Null
    }

    # Remove old button if already present
    $old = $xmlDoc.SelectSingleNode("//mso:button[@id='$($attrs.id)']", $ns)
    if ($old) { $old.ParentNode.RemoveChild($old) | Out-Null }

    # Create button element
    $btn = $xmlDoc.CreateElement("mso", "button", $msoNs)
    foreach ($key in $attrs.Keys) { $btn.SetAttribute($key, $attrs[$key]) }
    $docCtrl.AppendChild($btn) | Out-Null
}

if (Test-Path $qatFile) {
    try {
        [xml]$qatXml = Get-Content $qatFile -Encoding UTF8
        $nsMgr = New-Object System.Xml.XmlNamespaceManager($qatXml.NameTable)
        $nsMgr.AddNamespace("mso", $msoNs)
        Add-QATButton $qatXml $nsMgr $newButton
        $qatXml.Save($qatFile)
        Write-OK "Button added to existing QAT customization"
    } catch {
        Write-Warn "Existing Outlook.officeUI could not be parsed — backing up and recreating."
        Copy-Item $qatFile "$qatFile.bak" -Force
        $qatXml = $null
    }
}

if (-not (Test-Path $qatFile) -or -not (Get-Item $qatFile -ErrorAction SilentlyContinue)) {
    # Create fresh QAT file
    [xml]$qatXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<mso:customUI xmlns:mso="$msoNs">
  <mso:ribbon>
    <mso:qat>
      <mso:documentControls/>
    </mso:qat>
  </mso:ribbon>
</mso:customUI>
"@
    $nsMgr = New-Object System.Xml.XmlNamespaceManager($qatXml.NameTable)
    $nsMgr.AddNamespace("mso", $msoNs)
    Add-QATButton $qatXml $nsMgr $newButton
    $qatXml.Save($qatFile)
    Write-OK "New QAT file created with Report Spam button"
}

# ── Done ─────────────────────────────────────────────────────
Write-Host ""
Write-Host "  +-----------------------------------------------+" -ForegroundColor DarkGreen
Write-Host "  |  Installation complete!                       |" -ForegroundColor Green
Write-Host "  |                                               |" -ForegroundColor DarkGreen
Write-Host "  |  1. Open Outlook                              |" -ForegroundColor White
Write-Host "  |  2. Click [Allow] when asked about macros     |" -ForegroundColor White
Write-Host "  |  3. Select a spam email                       |" -ForegroundColor White
Write-Host "  |  4. Click the [Report Spam] button in the QAT|" -ForegroundColor White
Write-Host "  +-----------------------------------------------+" -ForegroundColor DarkGreen
Write-Host ""
