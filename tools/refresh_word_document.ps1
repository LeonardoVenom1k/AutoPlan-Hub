param([Parameter(Mandatory = $true)][string]$DocumentPath)

$ErrorActionPreference = 'Stop'
$resolved = (Resolve-Path -LiteralPath $DocumentPath).Path
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$document = $null
try {
    $document = $word.Documents.Open($resolved)
    $document.Activate()
    $word.ActiveWindow.View.Type = 3
    if ($document.TablesOfContents.Count -eq 0) {
        $heading = $null
        for ($index = 1; $index -le $document.Paragraphs.Count; $index++) {
            $paragraph = $document.Paragraphs.Item($index)
            if ($paragraph.Range.Text.Trim("`r", "`a", " ") -eq 'Sumário') {
                $heading = $paragraph
                break
            }
        }
        if ($null -eq $heading) { throw 'Título Sumário não encontrado.' }
        $range = $document.Range($heading.Range.End, $heading.Range.End)
        $null = $document.TablesOfContents.Add($range, $true, 1, 3, $true, '', $true, $true, '', $true, $true, $true)
    }
    $document.Save()
    $document.Close($false)
    $document = $word.Documents.Open($resolved)
    $document.Activate()
    $word.ActiveWindow.View.Type = 3
    $document.Repaginate()
    for ($index = 1; $index -le $document.TablesOfContents.Count; $index++) {
        $document.TablesOfContents.Item($index).Update()
        $document.Repaginate()
        $document.TablesOfContents.Item($index).UpdatePageNumbers()
    }
    $document.Save()
} finally {
    if ($null -ne $document) { $document.Close($false) }
    $word.Quit()
}
