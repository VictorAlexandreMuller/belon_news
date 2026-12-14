<#
.SYNOPSIS
  Belon News — cria a newsletter como mensagem NOVA e EDITÁVEL no Outlook clássico (Windows).

.DESCRIPTION
  Usa a conta já autenticada no Outlook clássico (automação COM local, sem senha e sem
  servidor externo). As imagens entram como anexos inline (CID), invisíveis na lista de
  anexos. A mensagem é apenas ABERTA: nada é enviado. Você informa os destinatários,
  revisa e clica em Enviar.

.PARAMETER Arquivo
  HTML da edição. Se omitido, usa o '*Email Ready.html' mais recente da pasta email-ready.
  Também funciona arrastando o HTML sobre o arquivo .bat.

.PARAMETER Para / Cc / Cco
  Opcionais: preenchem os destinatários (separe vários com ponto e vírgula).
#>
param(
    [Parameter(Position = 0)][string]$Arquivo,
    [string]$Para, [string]$Cc, [string]$Cco
)
. (Join-Path $PSScriptRoot '_comum.ps1')

try {
    $html = Resolve-NewsletterHtml $Arquivo
    $n = Get-Newsletter -HtmlPath $html
    Show-Verificacao $n

    $perfis = Get-ChildItem 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles' -ErrorAction SilentlyContinue
    if (-not $perfis) {
        Write-Host 'O Outlook clássico não tem um perfil de e-mail configurado neste computador.' -ForegroundColor Yellow
        Write-Host 'Opções:' -ForegroundColor Yellow
        Write-Host '  - Abra o Outlook clássico uma vez e entre com a conta institucional; ou' -ForegroundColor Yellow
        Write-Host '  - Use "2 - Criar Rascunho no Novo Outlook e Outlook Web.bat".' -ForegroundColor Yellow
        exit 2
    }

    Write-Host 'Conectando ao Outlook clássico...'
    try { $outlook = New-Object -ComObject Outlook.Application }
    catch { throw "Não foi possível iniciar o Outlook clássico (ele está instalado?). Detalhe: $($_.Exception.Message)" }

    $mail = $outlook.CreateItem(0)            # 0 = olMailItem
    $mail.Subject = $n.Assunto
    $mail.BodyFormat = 2                      # 2 = olFormatHTML
    if ($Para) { $mail.To  = $Para }
    if ($Cc)   { $mail.CC  = $Cc }
    if ($Cco)  { $mail.BCC = $Cco }

    foreach ($img in $n.Imagens) {
        $att = $mail.Attachments.Add($img.Caminho, 1, 0, $img.Nome)   # 1 = olByValue
        $pa = $att.PropertyAccessor
        $pa.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x3712001F', $img.Cid)   # PR_ATTACH_CONTENT_ID
        $pa.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x370E001F', $img.Mime)  # PR_ATTACH_MIME_TAG
        $pa.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x7FFE000B', $true)      # PR_ATTACHMENT_HIDDEN
    }
    $mail.HTMLBody = $n.HtmlCid
    $mail.Display($false)

    Write-Host 'Pronto! A newsletter foi aberta no Outlook como mensagem nova.' -ForegroundColor Green
    Write-Host 'Informe os destinatários (use Cco para listas), revise e clique em Enviar.' -ForegroundColor Green
    Write-Host 'Dica: evite editar o corpo no Outlook; ajuste o HTML e rode este script de novo.'

    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($mail)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($outlook)
}
catch {
    Write-Host ''
    Write-Host "ERRO: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
