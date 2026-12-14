# Belon News: como enviar

## Arquivos

| Arquivo | O que é |
|---|---|
| `Belon News - Edicao 01 - Email Ready.html` | **HTML de envio** (72 KB, imagens via `cid:`). Não abre as imagens no navegador; é normal. |
| `Belon News - Edicao 01 - Previa.html` | **Prévia** para ver no navegador, com todas as imagens. Também serve para o envio manual. |
| `Belon News - Edicao 01.eml` / `.txt` | E-mail completo (para o Outlook clássico) e versão em texto puro. |
| `Belon News - Template.html` | Modelo das próximas edições. |
| `assets/` | Imagens da edição. |
| `1 - Abrir no Outlook Classico.bat` | Abre a newsletter como mensagem nova no Outlook clássico. |
| `2 - Criar Rascunho no Novo Outlook e Outlook Web.bat` | Cria um rascunho na sua caixa (novo Outlook / Web). |
| `3 - Gerar Previa e EML.bat` | Gera de novo a prévia e o `.eml` depois de editar o HTML. |

Nenhum arquivo daqui envia e-mail sozinho. Você sempre revisa e clica em **Enviar**.

---

## Novo Outlook: opção A (recomendada, cria o rascunho pronto)

1. Dê duplo clique em **`2 - Criar Rascunho no Novo Outlook e Outlook Web.bat`**.
2. O navegador abre a **página de login da Microsoft**. Entre com a conta institucional.
   - Na primeira vez, a Microsoft pede para autorizar **"Microsoft Graph Command Line Tools"** a
     **ler e gravar seus e-mails**. É a menor permissão que existe para criar rascunhos. Aceite.
   - Aparece "Login concluído". Feche a aba.
3. A janela preta mostra **"Rascunho criado"**.
4. No **novo Outlook**, abra **Rascunhos** e clique na newsletter.
5. Preencha os destinatários (para listas, use **Cco**) e clique em **Enviar**.

Se aparecer um erro com "consentimento", "admin" ou "AADSTS", a organização bloqueia esse tipo de
autorização. Use a opção B.

## Novo Outlook: opção B (manual, sem API e sem autorização)

1. Clique com o botão direito em **`Belon News - Edicao 01 - Previa.html`** e escolha
   **Abrir com > Microsoft Edge**.
2. Clique em qualquer lugar da página e tecle **Ctrl+A** e depois **Ctrl+C**.
3. No novo Outlook, clique em **Novo e-mail**, clique no corpo da mensagem e tecle **Ctrl+V**.
4. No **Assunto**, escreva: `Belon News · Edição nº 01 · 14 de dezembro de 2026`
5. Preencha os destinatários (**Cco** para listas).
6. **Envie primeiro só para você** (de preferência também para um Gmail) e confira as imagens e os
   botões. Estando tudo certo, envie para a lista.

> O que muda na opção B: colar desliga o modo escuro e a adaptação para celular, mas o layout continua
> correto (foi testado sem esses recursos). Se alguma imagem não aparecer no teste, apague-a e use
> **Inserir > Imagens** no Outlook para colocar o arquivo da pasta `assets/` no lugar.

## Outlook clássico

Dê duplo clique em **`1 - Abrir no Outlook Classico.bat`** (ou direto no arquivo `.eml`). A mensagem
abre pronta. Preencha os destinatários e clique em **Enviar**. É preciso que o Outlook clássico já
esteja com a conta configurada.

**Em qualquer Outlook:** não edite o texto dentro do Outlook. Para corrigir algo, edite o HTML e gere
de novo.

---

## Próximas edições (template)

1. Copie `Belon News - Template.html` e renomeie para `Belon News - Edicao 02 - Email Ready.html`.
2. Abra no Bloco de Notas ou no VS Code e troque cada `{{MARCADOR}}` pelo conteúdo. As instruções
   estão no topo do arquivo e em cada bloco (`INÍCIO BLOCO` … `FIM BLOCO`: copie para repetir,
   apague para remover). O assunto do e-mail é o texto de `<title>`.
3. **Imagens:** salve na pasta `assets/` (nome sem acento nem espaço, por exemplo `foto-evento.jpg`)
   e troque o `src="data:..."` da imagem de exemplo por `src="cid:foto-evento.jpg@belon-news"`.
4. **Votação:** troque `{{VOTO_URL_1}}` a `{{VOTO_URL_4}}` e `{{VOTO_OPCAO_1}}` a `{{VOTO_OPCAO_4}}`.
5. Crie o texto puro `Belon News - Edicao 02.txt` (use o da edição 01 como modelo).
6. Rode **`3 - Gerar Previa e EML.bat`** e confira a prévia no navegador. O script avisa se sobrou
   algum `{{MARCADOR}}`, se falta alguma imagem ou se o HTML passou de 80 KB.

---

## Segurança (auditoria dos scripts)

| Item | Situação |
|---|---|
| Envio automático | **Nenhum.** Nenhum script chama "Enviar". |
| Permissão Microsoft | Só `Mail.ReadWrite`, delegada (age em nome do usuário logado). **Sem** `Mail.Send`, **sem** `offline_access` e **sem** permissão de administrador. |
| O que a API faz | **Uma única chamada**: `POST /v1.0/me/messages` (criar rascunho novo). Não lista, não lê, não altera, não exclui e não envia outras mensagens. |
| Login e senha | Na página oficial da Microsoft (OAuth 2.0 com PKCE). O script nunca vê a senha. |
| Token | Fica só na memória, nunca é gravado em disco, não existe token de renovação e é apagado ao final. O retorno do login usa `localhost`, aceita apenas conexões locais e fecha logo depois. |
| Dependências | Nenhuma instalação. Usa só o PowerShell que já vem no Windows. |
| Windows | Nada é alterado. O `-ExecutionPolicy Bypass` dos `.bat` vale só para aquela janela; `chcp 65001` só acerta os acentos dela. Sem administrador. |
| Arquivos gravados | Só `3 - Gerar Previa e EML.bat` grava, e apenas a prévia e o `.eml` da edição, nesta pasta. |
| Outlook clássico | Automação local: cria a mensagem e a exibe. Não lê nem altera outros e-mails. |

A autorização dada na opção A fica registrada na sua conta Microsoft. Para removê-la, use
https://myapps.microsoft.com ou peça ao TI.

---

## Validação desta revisão

- **Conteúdo:** os 224 trechos de texto do original estão no HTML de envio. O conteúdo editorial e o
  visual não mudaram (só as imagens passaram de `assets/...` para `cid:...`).
- **Links:** os 19 links foram preservados. Os **4 links de votação** estão inalterados e, como no
  original, apontam os quatro para o mesmo Google Forms.
- **Tamanho:** HTML de envio com 72 KB (meta de 80 KB; o Gmail corta acima de ~102 KB).
- **Prévia:** as 3 imagens aparecem no navegador. O template não tem marcadores estruturais nem
  rolagem horizontal (testado em 375, 540 e 900 px) e funcionou de ponta a ponta preenchido com
  dados de exemplo.
- **Login da opção A:** testado em simulação, sem conta e sem rede. **Não houve teste real** com a sua
  conta nem testes reais de recebimento. Faça o envio de teste para você antes da lista.
- A colagem da opção B no novo Outlook não pôde ser testada aqui. Confira pelo envio de teste.
