# Removes the SpamReporter QAT button from Outlook.officeUI on uninstall
$qatFile = "$env:APPDATA\Microsoft\Office\Outlook.officeUI"
if (-not (Test-Path $qatFile)) { exit 0 }

try {
    [xml]$xml = Get-Content $qatFile -Encoding UTF8
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace("mso", "http://schemas.microsoft.com/office/2009/07/customui")
    $btn = $xml.SelectSingleNode("//mso:button[@id='SpamReporterBtn']", $ns)
    if ($btn) {
        $btn.ParentNode.RemoveChild($btn) | Out-Null
        $xml.Save($qatFile)
    }
} catch { }

# Remove registry install marker
Remove-ItemProperty -Path "HKCU:\Software\SpamReporter" -Name "InstallPath" -ErrorAction SilentlyContinue
Remove-Item -Path "HKCU:\Software\SpamReporter" -ErrorAction SilentlyContinue
