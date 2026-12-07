param(
    [Parameter(Mandatory = $true)][string]$DocumentPath,
    [Parameter(Mandatory = $true)][string]$PdfPath
)

$ErrorActionPreference = 'Stop'
$resolvedDocument = (Resolve-Path -LiteralPath $DocumentPath).Path
$resolvedPdf = [System.IO.Path]::GetFullPath($PdfPath)
$pdfDirectory = [System.IO.Path]::GetDirectoryName($resolvedPdf)
New-Item -ItemType Directory -Path $pdfDirectory -Force | Out-Null
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$document = $null
try {
    $document = $word.Documents.Open($resolvedDocument, $false, $true)
    $document.ExportAsFixedFormat($resolvedPdf, 17)
} finally {
    if ($null -ne $document) { $document.Close($false) }
    $word.Quit()
}
