# Belon News — funções compartilhadas pelos scripts de envio.
# Não execute este arquivo diretamente: ele é carregado pelos outros scripts.

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Resolve-NewsletterHtml {
    param([string]$Arquivo)
    $raiz = Split-Path -Parent $PSScriptRoot
    if ($Arquivo) {
        if (-not (Test-Path -LiteralPath $Arquivo)) { throw "Arquivo não encontrado: $Arquivo" }
        return (Resolve-Path -LiteralPath $Arquivo).Path
    }
    # Sem argumento: usa a edição "Email Ready" modificada mais recentemente.
    $alvo = Get-ChildItem -LiteralPath $raiz -Filter '*Email Ready.html' |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $alvo) { throw "Nenhum arquivo '*Email Ready.html' encontrado em $raiz" }
    return $alvo.FullName
}

function Get-MimeType([string]$ext) {
    switch ($ext.ToLowerInvariant()) {
        '.jpg'  { 'image/jpeg' } '.jpeg' { 'image/jpeg' }
        '.png'  { 'image/png' }  '.gif'  { 'image/gif' }
        default { throw "Formato de imagem não suportado: $ext (use JPG, PNG ou GIF)" }
    }
}

# Lê o HTML, descobre as imagens locais e gera a versão com referências CID.
function Get-Newsletter {
    param([Parameter(Mandatory)][string]$HtmlPath)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $html = [IO.File]::ReadAllText($HtmlPath, $utf8)
    $dir  = Split-Path -Parent $HtmlPath

    $m = [regex]::Match($html, '<title>(.*?)</title>', 'Singleline')
    $assunto = if ($m.Success) { [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value.Trim()) } else { 'Belon News' }

    # Imagens aceitas no HTML de envio:
    #   src="cid:arquivo.jpg@belon-news"  -> arquivo lido de assets\arquivo.jpg (padrão)
    #   src="assets/arquivo.jpg"           -> convertido para cid automaticamente
    # Imagens de exemplo do template (src="data:...") bloqueiam o envio.
    $imagens = @()
    $mapa = @{}
    foreach ($s in [regex]::Matches($html, '(?i)<img\b[^>]*?\bsrc="([^"]+)"')) {
        $src = $s.Groups[1].Value
        if ($mapa.ContainsKey($src) -or $src -match '^(?i)https?:') { continue }
        if ($src -match '^(?i)data:') { throw 'Há imagem de exemplo do template (src="data:...") não substituída. Troque por src="cid:ARQUIVO.jpg@belon-news".' }
        if ($src -match '^(?i)cid:([^@"]+)') { $rel = 'assets\' + $Matches[1] } else { $rel = $src -replace '/', '\' }
        $caminho = Join-Path $dir $rel
        if (-not (Test-Path -LiteralPath $caminho)) { throw "Imagem não encontrada: $src (esperado em $caminho)" }
        $nome = Split-Path -Leaf $caminho
        if ($nome -notmatch '^[A-Za-z0-9._-]+$') { throw "Renomeie a imagem '$nome' usando só letras sem acento, números, '-', '_' ou '.'" }
        $cid  = "$nome@belon-news"
        $mapa[$src] = $cid
        $imagens += [pscustomobject]@{
            Src = $src; Caminho = (Resolve-Path -LiteralPath $caminho).Path; Nome = $nome
            Cid = $cid; Mime = (Get-MimeType ([IO.Path]::GetExtension($nome)))
        }
    }
    $htmlCid = $html
    $htmlPrevia = $html
    foreach ($k in $mapa.Keys) {
        $htmlCid = $htmlCid.Replace("src=""$k""", "src=""cid:$($mapa[$k])""")
        $img = $imagens | Where-Object { $_.Src -eq $k }
        $dataUri = "data:$($img.Mime);base64," + [Convert]::ToBase64String([IO.File]::ReadAllBytes($img.Caminho))
        $htmlPrevia = $htmlPrevia.Replace("src=""$k""", "src=""$dataUri""")
    }

    $txtPath = Join-Path $dir (([IO.Path]::GetFileNameWithoutExtension($HtmlPath) -replace ' - Email Ready$', '') + '.txt')
    $texto = if (Test-Path -LiteralPath $txtPath) { [IO.File]::ReadAllText($txtPath, $utf8) } else { $null }

    [pscustomobject]@{
        Caminho = $HtmlPath; Assunto = $assunto; Html = $html; HtmlCid = $htmlCid; HtmlPrevia = $htmlPrevia
        Imagens = $imagens; Texto = $texto; TextoCaminho = $txtPath
    }
}

# Verificações rápidas antes de abrir/gerar a mensagem.
function Show-Verificacao {
    param([Parameter(Mandatory)]$N)
    $kb = [math]::Round([Text.Encoding]::UTF8.GetByteCount($N.HtmlCid) / 1KB, 1)
    Write-Host ''
    Write-Host "Edição : $(Split-Path -Leaf $N.Caminho)"
    Write-Host "Assunto: $($N.Assunto)"
    Write-Host ("HTML   : {0} KB (Gmail corta mensagens acima de ~102 KB; meta: até 80 KB)" -f $kb)
    Write-Host "Imagens: $($N.Imagens.Count) incorporada(s) via CID"
    foreach ($i in $N.Imagens) { Write-Host ("         - {0} ({1:N0} KB)" -f $i.Nome, ((Get-Item -LiteralPath $i.Caminho).Length / 1KB)) }
    $links = [regex]::Matches($N.Html, '(?i)<a\b[^>]*\bhref="(https?://[^"]+)"').Count
    Write-Host "Links  : $links"
    if ($N.Texto) { Write-Host "Texto  : $(Split-Path -Leaf $N.TextoCaminho)" } else { Write-Host "Texto  : (sem .txt; será gerado automaticamente quando necessário)" }
    if ($kb -gt 95) { Write-Warning 'HTML acima de 95 KB: o Gmail pode exibir "[Mensagem cortada]". Reduza o conteúdo ou divida a edição.' }
    elseif ($kb -gt 80) { Write-Warning 'HTML acima da meta de 80 KB. Ainda abaixo do corte do Gmail, mas com pouca margem.' }
    $pend = [regex]::Matches($N.Html, '\{\{[^}]+\}\}')
    if ($pend.Count -gt 0) {
        Write-Warning ("Há {0} marcador(es) do template não preenchido(s), por exemplo: {1}" -f $pend.Count, $pend[0].Value)
    }
    Write-Host ''
}

# Texto puro de emergência (quando não existe o .txt da edição).
function ConvertTo-TextoSimples([string]$html) {
    $t = [regex]::Replace($html, '(?is)<(head|style|script)\b.*?</\1>', '')
    $t = [regex]::Replace($t, '(?is)<!--.*?-->', '')
    $t = [regex]::Replace($t, '(?i)<a\b[^>]*href="([^"]+)"[^>]*>(.*?)</a>', '$2 ($1)')
    $t = [regex]::Replace($t, '(?i)<br\s*/?>|</(p|tr|h1|h2|li|div)>', "`r`n")
    $t = [regex]::Replace($t, '<[^>]+>', '')
    $t = [System.Net.WebUtility]::HtmlDecode($t)
    $t = [regex]::Replace($t, '[ \t ͏‌]+', ' ')
    $t = [regex]::Replace($t, '(\r?\n\s*){3,}', "`r`n`r`n")
    return $t.Trim()
}
