<#
.SYNOPSIS
  Belon News — cria UM rascunho novo da newsletter na sua caixa Microsoft 365, para revisar e
  enviar pelo NOVO Outlook, pelo Outlook na Web ou pelo Outlook no celular.

.DESCRIPTION
  O que este script faz, e só isso:
    1. Abre a página oficial de login da Microsoft no seu navegador (a senha nunca passa pelo
       script). Usa o app público da Microsoft "Microsoft Graph Command Line Tools".
    2. Pede uma única permissão delegada: Mail.ReadWrite. É a menor permissão que a Microsoft
       oferece para criar rascunhos. NÃO pede Mail.Send, NÃO pede offline_access (não há token
       de renovação) e NÃO pede nenhuma permissão de administrador.
    3. Faz UMA ÚNICA chamada à API: POST https://graph.microsoft.com/v1.0/me/messages
       (= "criar rascunho novo"). Não lista, não lê, não altera, não exclui e não envia
       nenhuma mensagem.
    4. O token de acesso fica apenas na memória deste processo, nunca é gravado em disco
       e é descartado ao final.
  Não instala módulos, não altera o Windows e não usa servidor externo além da Microsoft.
  O login volta para o próprio computador (http://localhost, porta aleatória, aceita
  conexões apenas locais e fecha logo após o login).

.PARAMETER Arquivo
  HTML de envio da edição. Se omitido, usa o '*Email Ready.html' mais recente.

.PARAMETER Para
  Opcional: destinatários (separe vários com ponto e vírgula).

.PARAMETER Organizacao
  Opcional: domínio da organização Microsoft 365 (ex.: empresa.com.br). Padrão: contas
  corporativas/escolares de qualquer organização.
#>
param(
    [Parameter(Position = 0)][string]$Arquivo,
    [string]$Para,
    [ValidatePattern('^[A-Za-z0-9.-]+$')][string]$Organizacao = 'organizations'
)
. (Join-Path $PSScriptRoot '_comum.ps1')

$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'          # Microsoft Graph Command Line Tools (app público da Microsoft)
$Escopo   = 'https://graph.microsoft.com/Mail.ReadWrite'    # única permissão solicitada
$UrlRascunho = 'https://graph.microsoft.com/v1.0/me/messages' # única chamada à API

function ConvertTo-Base64Url([byte[]]$b) { [Convert]::ToBase64String($b).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
function New-Aleatorio([int]$n) {
    $b = New-Object byte[] $n
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create(); $rng.GetBytes($b); $rng.Dispose()
    ConvertTo-Base64Url $b
}

# Login interativo (OAuth 2.0 Authorization Code + PKCE) com retorno em http://localhost.
function Get-TokenDeAcesso {
    $v4 = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 0)
    $v4.Start()
    $porta = ([Net.IPEndPoint]$v4.LocalEndpoint).Port
    $ouvintes = @($v4)
    try { $v6 = New-Object Net.Sockets.TcpListener([Net.IPAddress]::IPv6Loopback, $porta); $v6.Start(); $ouvintes += $v6 } catch { }

    try {
        $redirect  = "http://localhost:$porta/"
        $verifier  = New-Aleatorio 48
        $sha = [Security.Cryptography.SHA256]::Create()
        $challenge = ConvertTo-Base64Url ($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($verifier)))
        $sha.Dispose()
        $state = New-Aleatorio 16
        $q = [ordered]@{
            client_id = $ClientId; response_type = 'code'; redirect_uri = $redirect; response_mode = 'query'
            scope = $Escopo; state = $state; code_challenge = $challenge; code_challenge_method = 'S256'
            prompt = 'select_account'
        }
        $qs = ($q.GetEnumerator() | ForEach-Object { '{0}={1}' -f $_.Key, [Uri]::EscapeDataString($_.Value) }) -join '&'
        Start-Process "https://login.microsoftonline.com/$Organizacao/oauth2/v2.0/authorize?$qs"
        Write-Host 'Faça o login na janela do navegador (aguardando até 5 minutos)...'

        $limite = (Get-Date).AddMinutes(5)
        $tarefas = @{}
        foreach ($o in $ouvintes) { $tarefas[$o] = $o.AcceptTcpClientAsync() }
        $params = $null
        while (-not $params) {
            $resta = [int](($limite - (Get-Date)).TotalMilliseconds)
            if ($resta -le 0) { throw 'Tempo esgotado aguardando o login (5 minutos).' }
            $lista = [Threading.Tasks.Task[]]@($tarefas.Values)
            $i = [Threading.Tasks.Task]::WaitAny($lista, $resta)
            if ($i -lt 0) { continue }
            $pronta = $lista[$i]
            $dono = $tarefas.Keys | Where-Object { [object]::ReferenceEquals($tarefas[$_], $pronta) }
            $tarefas[$dono] = $dono.AcceptTcpClientAsync()
            if ($pronta.IsFaulted) { continue }
            $cli = $pronta.Result
            try {
                $st = $cli.GetStream(); $st.ReadTimeout = 5000
                $linha = (New-Object IO.StreamReader($st, [Text.Encoding]::ASCII)).ReadLine()
                $p = @{}
                if ($linha -match '^GET /\?(\S*) HTTP/') {
                    foreach ($par in $Matches[1] -split '&') {
                        $kv = $par -split '=', 2
                        if ($kv.Count -eq 2) { $p[[Uri]::UnescapeDataString($kv[0])] = [Uri]::UnescapeDataString($kv[1].Replace('+', ' ')) }
                    }
                }
                $txt = if ($p.ContainsKey('code')) { 'Login concluído. Pode fechar esta aba e voltar à janela do Belon News.' }
                       elseif ($p.ContainsKey('error')) { 'Login não concluído. Veja a mensagem na janela do Belon News.' }
                       else { 'Belon News' }
                $corpo = [Text.Encoding]::UTF8.GetBytes("<!DOCTYPE html><html lang=""pt-BR""><head><meta charset=""utf-8""><title>Belon News</title></head><body style=""font-family:Segoe UI,Arial,sans-serif;padding:40px""><p>$txt</p></body></html>")
                $cab = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($corpo.Length)`r`nCache-Control: no-store`r`nConnection: close`r`n`r`n")
                $st.Write($cab, 0, $cab.Length); $st.Write($corpo, 0, $corpo.Length); $st.Flush()
                if ($p.ContainsKey('code') -or $p.ContainsKey('error')) { $params = $p }
            }
            catch { }  # conexões vazias ou de pré-carregamento do navegador são ignoradas
            finally { $cli.Close() }
        }
    }
    finally { foreach ($o in $ouvintes) { $o.Stop() } }

    if ($params['state'] -ne $state) { throw 'Resposta de login inválida (código de segurança não confere). Tente de novo.' }
    if ($params.ContainsKey('error')) { throw "Login não autorizado: $($params['error']). $($params['error_description'])" }

    $tok = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$Organizacao/oauth2/v2.0/token" `
        -ContentType 'application/x-www-form-urlencoded' -Body @{
            client_id = $ClientId; grant_type = 'authorization_code'; code = $params['code']
            redirect_uri = $redirect; code_verifier = $verifier; scope = $Escopo
        }
    return $tok.access_token
}

try {
    $html = Resolve-NewsletterHtml $Arquivo
    $n = Get-Newsletter -HtmlPath $html
    Show-Verificacao $n

    # Monta o rascunho (nenhuma chamada de rede até aqui).
    $anexos = @()
    foreach ($img in $n.Imagens) {
        $anexos += @{
            '@odata.type' = '#microsoft.graph.fileAttachment'
            name          = $img.Nome
            contentType   = $img.Mime
            contentBytes  = [Convert]::ToBase64String([IO.File]::ReadAllBytes($img.Caminho))
            contentId     = $img.Cid
            isInline      = $true
        }
    }
    $msg = @{
        subject     = $n.Assunto
        body        = @{ contentType = 'HTML'; content = $n.HtmlCid }
        attachments = $anexos
    }
    if ($Para) {
        $msg.toRecipients = @($Para -split '[;,]' | Where-Object { $_.Trim() } | ForEach-Object { @{ emailAddress = @{ address = $_.Trim() } } })
    }
    $json = $msg | ConvertTo-Json -Depth 8 -Compress

    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12  # vale só para este processo
    $token = Get-TokenDeAcesso
    Write-Host 'Login concluído. Criando o rascunho...'
    try {
        $res = Invoke-RestMethod -Method Post -Uri $UrlRascunho -Headers @{ Authorization = "Bearer $token" } `
            -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($json))
    }
    finally { $token = $null }

    Write-Host ''
    Write-Host 'Pronto! Rascunho criado na pasta "Rascunhos". Nada foi enviado.' -ForegroundColor Green
    Write-Host 'No novo Outlook: Rascunhos > abra a newsletter > preencha os destinatários (use Cco) > Enviar.' -ForegroundColor Green
    if ($res.webLink -and $res.webLink -match '^https://outlook\.(office365|office|live)\.com/') {
        Write-Host 'Abrindo o rascunho no Outlook na Web...'
        Start-Process $res.webLink
    }
}
catch {
    Write-Host ''
    Write-Host "ERRO: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Se a mensagem citar "consentimento", "admin" ou "AADSTS65001/90094", a organização bloqueia'
    Write-Host 'este tipo de autorização. Use o envio manual descrito no README (sem API).'
    exit 1
}
