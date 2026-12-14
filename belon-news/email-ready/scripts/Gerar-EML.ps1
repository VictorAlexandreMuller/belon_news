<#
.SYNOPSIS
  Belon News — gera a PRÉVIA (HTML com imagens visíveis no navegador) e o arquivo .eml
  (rascunho MIME) da edição. Apenas grava esses dois arquivos na pasta da edição.

.DESCRIPTION
  Estrutura gerada (padrão de mercado para newsletters com imagens embutidas):
    multipart/alternative
      ├─ text/plain   (versão em texto puro: o .txt da edição)
      └─ multipart/related
           ├─ text/html  (imagens referenciadas por cid:)
           └─ image/*    (Content-ID, Content-Disposition: inline)
  O cabeçalho "X-Unsent: 1" faz o Outlook clássico abrir o arquivo como mensagem NOVA,
  editável, pronta para receber destinatários. Nada é enviado por este script.

.PARAMETER Arquivo
  HTML da edição. Se omitido, usa o '*Email Ready.html' mais recente.

.PARAMETER Abrir
  Abre o .eml gerado com o programa padrão do Windows (Outlook clássico, se for o padrão).
#>
param(
    [Parameter(Position = 0)][string]$Arquivo,
    [switch]$Abrir
)
. (Join-Path $PSScriptRoot '_comum.ps1')

function ConvertTo-Base64Linhas([byte[]]$bytes) {
    $b64 = [Convert]::ToBase64String($bytes)
    $sb = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $b64.Length; $i += 76) {
        [void]$sb.Append($b64.Substring($i, [Math]::Min(76, $b64.Length - $i))).Append("`r`n")
    }
    $sb.ToString()
}

try {
    $html = Resolve-NewsletterHtml $Arquivo
    $n = Get-Newsletter -HtmlPath $html
    Show-Verificacao $n

    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $texto = if ($n.Texto) { $n.Texto } else { ConvertTo-TextoSimples $n.Html }
    $texto = [regex]::Replace($texto, '\r?\n', "`r`n")

    $id = [guid]::NewGuid().ToString('N')
    $bAlt = "alt_$id"; $bRel = "rel_$id"
    $assunto = '=?UTF-8?B?' + [Convert]::ToBase64String($utf8.GetBytes($n.Assunto)) + '?='

    $sb = New-Object System.Text.StringBuilder
    $L = { param($s) [void]$sb.Append($s).Append("`r`n") }
    & $L 'X-Unsent: 1'
    & $L "Subject: $assunto"
    & $L 'MIME-Version: 1.0'
    & $L 'Content-Language: pt-BR'
    & $L "Content-Type: multipart/alternative; boundary=""$bAlt"""
    & $L ''
    & $L 'This is a multi-part message in MIME format.'
    & $L ''
    & $L "--$bAlt"
    & $L 'Content-Type: text/plain; charset="utf-8"'
    & $L 'Content-Transfer-Encoding: base64'
    & $L ''
    [void]$sb.Append((ConvertTo-Base64Linhas $utf8.GetBytes($texto)))
    & $L ''
    & $L "--$bAlt"
    & $L "Content-Type: multipart/related; boundary=""$bRel""; type=""text/html"""
    & $L ''
    & $L "--$bRel"
    & $L 'Content-Type: text/html; charset="utf-8"'
    & $L 'Content-Transfer-Encoding: base64'
    & $L ''
    [void]$sb.Append((ConvertTo-Base64Linhas $utf8.GetBytes($n.HtmlCid)))
    foreach ($img in $n.Imagens) {
        & $L ''
        & $L "--$bRel"
        & $L "Content-Type: $($img.Mime); name=""$($img.Nome)"""
        & $L 'Content-Transfer-Encoding: base64'
        & $L "Content-ID: <$($img.Cid)>"
        & $L "Content-Disposition: inline; filename=""$($img.Nome)"""
        & $L ''
        [void]$sb.Append((ConvertTo-Base64Linhas ([IO.File]::ReadAllBytes($img.Caminho))))
    }
    & $L ''
    & $L "--$bRel--"
    & $L ''
    & $L "--$bAlt--"

    $base = Join-Path (Split-Path -Parent $html) ([IO.Path]::GetFileNameWithoutExtension($html) -replace ' - Email Ready$', '')
    $saida = "$base.eml"
    [IO.File]::WriteAllText($saida, $sb.ToString(), (New-Object System.Text.ASCIIEncoding))
    Write-Host ("Arquivo gerado: {0} ({1:N0} KB)" -f $saida, ((Get-Item -LiteralPath $saida).Length / 1KB)) -ForegroundColor Green

    # Prévia para o navegador: mesmo HTML, com as imagens embutidas (data URI).
    # Serve para revisar e para o envio manual (copiar e colar) no novo Outlook. Não é o arquivo de envio.
    $previa = "$base - Previa.html"
    [IO.File]::WriteAllText($previa, $n.HtmlPrevia, $utf8)
    Write-Host ("Prévia gerada : {0} ({1:N0} KB)" -f $previa, ((Get-Item -LiteralPath $previa).Length / 1KB)) -ForegroundColor Green

    if ($Abrir) {
        Write-Host 'Abrindo com o programa padrão para arquivos .eml...'
        Invoke-Item -LiteralPath $saida
    }
}
catch {
    Write-Host ''
    Write-Host "ERRO: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
