param(
    [string]$ProjectRoot = ""
)

$ErrorActionPreference = "Stop"
if (-not $ProjectRoot) {
    $ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
}

$basPath = Join-Path $ProjectRoot "vba\KPIBuilder.bas"
$customUiSrc = Join-Path $ProjectRoot "vba\customUI14.xml"
$addinDir = Join-Path $ProjectRoot "addin"
$tmplDir = Join-Path $ProjectRoot "templates"
New-Item -ItemType Directory -Path $addinDir -Force | Out-Null
New-Item -ItemType Directory -Path $tmplDir -Force | Out-Null

$xlamPath = Join-Path $addinDir "KPI_Builder.xlam"
$xlsmPath = Join-Path $tmplDir "kpi_macro_template.xlsm"

if (Test-Path $xlamPath) { Remove-Item $xlamPath -Force }
if (Test-Path $xlsmPath) { Remove-Item $xlsmPath -Force }

$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    # 1. Build macro-enabled .xlsm template (xlOpenXMLWorkbookMacroEnabled = 52)
    $wbTmpl = $excel.Workbooks.Add()
    $wbTmpl.VBProject.VBComponents.Import($basPath) | Out-Null
    $wbTmpl.SaveAs($xlsmPath, 52)
    $wbTmpl.Close($false)
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wbTmpl) | Out-Null

    # 2. Build standalone Excel Add-in .xlam (xlOpenXMLAddIn = 55)
    $wbAddin = $excel.Workbooks.Add()
    $wbAddin.VBProject.VBComponents.Import($basPath) | Out-Null
    $wbAddin.IsAddin = $true
    $wbAddin.SaveAs($xlamPath, 55)
    $wbAddin.Close($false)
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wbAddin) | Out-Null
} finally {
    if ($excel) {
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

# 3. Inject customUI/customUI14.xml Ribbon into KPI_Builder.xlam
Add-Type -AssemblyName System.IO.Compression.FileSystem
$tempExtract = Join-Path $env:TEMP ("xlam_build_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tempExtract -Force | Out-Null
try {
    [System.IO.Compression.ZipFile]::ExtractToDirectory($xlamPath, $tempExtract)

    $customUiDir = Join-Path $tempExtract "customUI"
    New-Item -ItemType Directory -Path $customUiDir -Force | Out-Null
    Copy-Item -Path $customUiSrc -Destination (Join-Path $customUiDir "customUI14.xml") -Force

    $relsPath = Join-Path $tempExtract "_rels\.rels"
    [xml]$relsXml = Get-Content -Path $relsPath -Raw
    $ns = $relsXml.DocumentElement.NamespaceURI
    $existing = $relsXml.Relationships.Relationship | Where-Object { $_.Id -eq "rIdCustomUI14" }
    if (-not $existing) {
        $rel = $relsXml.CreateElement("Relationship", $ns)
        $rel.SetAttribute("Id", "rIdCustomUI14")
        $rel.SetAttribute("Type", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility")
        $rel.SetAttribute("Target", "customUI/customUI14.xml")
        $relsXml.Relationships.AppendChild($rel) | Out-Null
        $relsXml.Save($relsPath)
    }

    Remove-Item $xlamPath -Force
    [System.IO.Compression.ZipFile]::CreateFromDirectory($tempExtract, $xlamPath)
} finally {
    Remove-Item $tempExtract -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "Built Excel Add-in: $xlamPath" -ForegroundColor Green
Write-Host "Built XLSM Template: $xlsmPath" -ForegroundColor Green
