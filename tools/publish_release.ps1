param(
    [Parameter(Mandatory = $true)]
    [string]$Tag,

    [Parameter(Mandatory = $true)]
    [string]$Title,

    [Parameter(Mandatory = $true)]
    [string]$NotesPath,

    [Parameter(Mandatory = $true)]
    [string]$AssetPath,

    [string]$Repository = 'LeonardoVenom1k/AutoPlan-Hub',
    [string]$Target = 'main'
)

$ErrorActionPreference = 'Stop'

foreach ($path in @($NotesPath, $AssetPath)) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "Arquivo não encontrado: $path"
    }
}

$credentialInput = "protocol=https`nhost=github.com`n`n"
$credentialLines = $credentialInput | git credential fill
$credential = @{}
foreach ($line in $credentialLines) {
    if ($line -match '^([^=]+)=(.*)$') {
        $credential[$matches[1]] = $matches[2]
    }
}

$token = $credential['password']
if ([string]::IsNullOrWhiteSpace($token)) {
    throw 'Não foi possível obter a autenticação salva do GitHub.'
}

$headers = @{
    Authorization = "Bearer $token"
    Accept = 'application/vnd.github+json'
    'X-GitHub-Api-Version' = '2022-11-28'
}

$apiRoot = "https://api.github.com/repos/$Repository"
$encodedTag = [Uri]::EscapeDataString($Tag)
try {
    Invoke-RestMethod -Uri "$apiRoot/releases/tags/$encodedTag" -Headers $headers | Out-Null
    throw "A release $Tag já existe. Nenhuma alteração foi realizada."
}
catch {
    if ($_.Exception.Response.StatusCode.value__ -ne 404) {
        throw
    }
}

$notes = [string](Get-Content -LiteralPath $NotesPath -Raw -Encoding UTF8)

$payload = @{
    tag_name = $Tag
    target_commitish = $Target
    name = $Title
    body = $notes
    draft = $false
    prerelease = $false
    make_latest = 'true'
} | ConvertTo-Json

$release = Invoke-RestMethod `
    -Method Post `
    -Uri "$apiRoot/releases" `
    -Headers $headers `
    -ContentType 'application/json; charset=utf-8' `
    -Body $payload

$asset = Get-Item -LiteralPath $AssetPath
$assetName = [Uri]::EscapeDataString($asset.Name)
$uploadUrl = "https://uploads.github.com/repos/$Repository/releases/$($release.id)/assets?name=$assetName"

Invoke-RestMethod `
    -Method Post `
    -Uri $uploadUrl `
    -Headers $headers `
    -ContentType 'application/octet-stream' `
    -InFile $asset.FullName | Out-Null

Write-Output $release.html_url
