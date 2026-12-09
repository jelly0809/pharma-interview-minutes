param(
    [Parameter(Mandatory = $true)]
    [string]$Docx,

    [Parameter(Mandatory = $true)]
    [string]$OutputDir,

    [int]$Dpi = 120
)

$ErrorActionPreference = "Stop"
$source = (Resolve-Path -LiteralPath $Docx).Path
$out = [System.IO.Path]::GetFullPath($OutputDir)
$pdfTopPpm = Get-Command pdftoppm.exe, pdftoppm -ErrorAction SilentlyContinue |
    Select-Object -First 1

if (-not $pdfTopPpm) {
    throw "pdftoppm was not found on PATH."
}

New-Item -ItemType Directory -Force -Path $out | Out-Null
$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("memo-render-" + [guid]::NewGuid())
New-Item -ItemType Directory -Force -Path $tempRoot | Out-Null
$asciiDocx = Join-Path $tempRoot "input.docx"
$asciiPdf = Join-Path $tempRoot "input.pdf"
Copy-Item -LiteralPath $source -Destination $asciiDocx

$word = $null
$document = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open($asciiDocx, $false, $true)
    $document.ExportAsFixedFormat($asciiPdf, 17)
}
finally {
    if ($document -ne $null) {
        $document.Close($false)
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($document) | Out-Null
    }
    if ($word -ne $null) {
        $word.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    }
}

if (-not (Test-Path -LiteralPath $asciiPdf)) {
    throw "Word did not create a PDF."
}

$pdfName = [System.IO.Path]::GetFileNameWithoutExtension($source) + ".pdf"
$finalPdf = Join-Path $out $pdfName
Copy-Item -LiteralPath $asciiPdf -Destination $finalPdf -Force

& $pdfTopPpm.Source -png -r $Dpi $finalPdf (Join-Path $out "page")
if ($LASTEXITCODE -ne 0) {
    throw "pdftoppm failed with exit code $LASTEXITCODE."
}

$pages = Get-ChildItem -LiteralPath $out -Filter "page-*.png" |
    Sort-Object Name
if ($pages.Count -eq 0) {
    throw "No page PNGs were produced."
}

Write-Output ("PDF=" + $finalPdf)
Write-Output ("PAGES=" + $pages.Count)
foreach ($page in $pages) {
    Write-Output ("PNG=" + $page.FullName)
}

$resolvedTemp = (Resolve-Path -LiteralPath $tempRoot).Path
$systemTemp = [System.IO.Path]::GetFullPath([System.IO.Path]::GetTempPath())
if ($resolvedTemp.StartsWith($systemTemp, [System.StringComparison]::OrdinalIgnoreCase)) {
    Remove-Item -LiteralPath $resolvedTemp -Recurse -Force
}
