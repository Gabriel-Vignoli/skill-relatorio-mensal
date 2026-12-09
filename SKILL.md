---
name: relatorio-mensal
description: Gera o relatório mensal de um cliente da OAK Agência no design padrão, com os dados do dash da OAK (Meta Ads, Google Ads, GA4, Search Console, loja, e-mail e CRM), e sobe no Google Drive como Google Slides. Use quando pedirem "relatório mensal", "/relatorio-mensal", "gera o relatório da <cliente> de <mês>", "report do mês" ou similar. Usa a chave pessoal de relatório do dash (página Skills).
---

# Relatório mensal da OAK

Monta o relatório mensal de um cliente a partir de `https://dash.oakagencia.com.br/api/report`, no
design padrão da OAK, e entrega o link do Google Slides com a lista do que falta preencher à mão.
O perfil de cada cliente (modelo, blocos manuais, tabelas da Meta) e o template vêm do dash: esta
pasta só tem o código.

## 1. Conferir o ambiente (sempre, antes de gerar)

Faça as 4 checagens abaixo **antes** de rodar o relatório. Se alguma falhar, pare e explique em
português simples o que falta e como resolver (a pessoa pode não ser técnica). Não siga adiante
fingindo que deu certo.

1. **Python 3**: rode `python --version` (no Windows, se não achar, tente `py --version` e use `py` no
   lugar de `python` nos próximos comandos). Sem Python, diga:
   "Falta o Python no seu computador. No Windows, abra o PowerShell e rode
   `winget install Python.Python.3.12` (ou baixe em python.org e marque *Add python.exe to PATH*).
   Depois feche e abra o Claude Code e peça o relatório de novo."
   Pode oferecer rodar o `winget` pela pessoa, mas só com o OK dela.
2. **Dependências**: `python -c "import pptx, PIL, imageio_ffmpeg"`. Se falhar, instale sozinho:
   `python -m pip install -r "<pasta da skill>/requirements.txt"` e confira de novo.
3. **Chave de relatório**: confira só se o arquivo `~/.oak/report-key.txt` existe (Windows:
   `Test-Path "$HOME\.oak\report-key.txt"`), **sem abrir, mostrar ou copiar o conteúdo**. Também vale
   se a variável `OAK_REPORT_KEY` ou `OAK_REPORT_KEY_FILE` existir. Sem chave, diga: "Falta a sua chave.
   No dash da OAK, abra a página Skills, clique em Gerar chave de acesso e siga os 3 passos que
   aparecem (o comando vai no PowerShell, não aqui no chat)." Nunca peça a chave no chat.
4. **Conector do Google Drive**: veja se as ferramentas do Google Drive (ex.: `create_file`) estão
   disponíveis nesta sessão. Se não estiverem, avise **antes** de gerar: "O conector do Google Drive
   não está ligado, então o relatório não vai direto para o Drive. Para ligar: no claude.ai, em
   Configurações > Conectores, conecte o Google Drive e reinicie o Claude Code. Quer que eu gere
   mesmo assim? Te passo o arquivo .pptx para você subir à mão." Siga só se a pessoa disser sim.

## 2. Entender o pedido

- **Cliente**: rode `python "<pasta da skill>/scripts/relatorio.py" --listar` (slug, nome, modelo,
  status) e ache o slug pelo nome (ex.: "Casa Faria" → `casa-faria`). Se não achar ou houver dúvida,
  pergunte uma vez, mostrando a lista.
- **Mês**: converta para `AAAA-MM` ("novembro" → o novembro mais recente que já começou). Sem mês, deixe
  em branco: o script usa o último mês fechado. Se o mês pedido é o mês atual, avise que ele ainda não
  acabou (o script também avisa).

## 3. Gerar

```
python "<pasta da skill>/scripts/relatorio.py" <slug> [AAAA-MM] --saida "<pasta de trabalho>"
```

- Use como `--saida` uma pasta em que você consiga ler arquivos (o diretório de trabalho da sessão ou o
  scratchpad), porque o próximo passo sobe o arquivo de lá.
- Na primeira vez o script baixa o template do dash para `~/.oak/cache/` (depois só baixa se mudar).
- O script imprime um JSON com `titulo`, `arquivo` (o .pptx), `modelo` e `pendencias`, e salva ao lado
  `<slug>-<mês>.dados.json` e `<slug>-<mês>.pendencias.json`.
- Erros comuns: 401 = chave inválida/revogada (gerar outra na página Skills); 404 = slug errado;
  429 = muitas chaves erradas, esperar 15 minutos; "Sem acesso ao dash" = sem internet ou dash fora do
  ar. Não tente contornar.

## 4. Subir no Google Drive

O JSON do script traz `drive`: `pasta_cliente` (ID da pasta do cliente no Drive, vem do dash) e
`caminho` (ex.: `["2026", "Relatórios", "11 - Novembro"]`). O relatório vai para
`<pasta do cliente>/2026/Relatórios/11 - Novembro`, como o time já organiza à mão.

**Achar a pasta do mês**, um nível por vez, a partir de `pasta_cliente`:
`search_files` com `parentId = '<id>' and mimeType = 'application/vnd.google-apps.folder'`
(`excludeContentSnippets: true`). Compare os nomes sem diferenciar maiúscula, acento e espaços em
volta do hífen ("Relatorios" = "Relatórios", "11-Novembro" = "11 - Novembro"). Achou, desce para ela.

**Pasta do caminho que não existe** (ano, `Relatórios` ou mês):
- Veja a permissão em `~/.oak/drive.json` (`{"criar_pastas": true}` ou `false`).
- Sem o arquivo, pergunte **uma vez**: "A pasta `<nome>` não existe no Drive da <cliente>. Quando
  faltar uma pasta do caminho (ano, Relatórios, mês), posso criar sozinho daqui para frente?
  (sim / não, pergunte sempre)". Grave a resposta em `~/.oak/drive.json` e siga.
- `true`: crie com `create_file` (`title` = o nome do caminho, `contentMimeType`
  `application/vnd.google-apps.folder`, `parentId` = a pasta de cima) e avise numa linha:
  "Criei `2026/Relatórios/12 - Dezembro` na Pacifiq."
- `false`: pergunte antes de cada criação; se a pessoa não quiser, salve na última pasta que existe.
- **Nunca crie a pasta do cliente** nem nada fora de `pasta_cliente`.

**Sem `pasta_cliente`** (cliente sem pasta cadastrada no dash): pergunte "Qual é a pasta da <cliente>
no Drive? (cole o link)". Use o link nesta vez e diga: "Para não perguntar de novo, cole esse link em
Configurar › Relatório mensal › Pasta do cliente no Google Drive, no dash." Sem link, suba na raiz do
Drive.

**Subir**: `create_file` com o `.pptx`, `contentMimeType`
`application/vnd.openxmlformats-officedocument.presentationml.presentation`, o `titulo` do JSON e
`parentId` = a pasta do mês (ele converte para Google Slides). O `titulo` já termina em ` -dash`, para mostrar que o relatório saiu dos dados do dash; use-o como vem, sem tirar o sufixo. Mande o arquivo por referência
(`sha256:<hash>:<caminho>`; calcule o hash com `sha256sum` ou
`python -c "import hashlib,sys;print(hashlib.sha256(open(sys.argv[1],'rb').read()).hexdigest())" <arquivo>`).

Se o Drive recusar (sem acesso à pasta, `pasta_cliente` apagada ou de outra conta): não tente de novo
nem copie a pasta; suba na raiz do Drive e diga qual pasta falhou, para alguém conferir o link no dash.

Sem conector do Drive: entregue o caminho do `.pptx` e diga para abrir no Google Slides
(Arquivo > Importar slides) ou no PowerPoint.

Não apague nem substitua relatórios que já existem no Drive (se já houver um com o mesmo título na
pasta do mês, suba o novo assim mesmo, ao lado, e avise).

## 5. Responder

Em português, curto:
1. o link do Google Slides e a pasta onde ficou (ex.: `Pacifiq › 2026 › Relatórios › 11 - Novembro`);
2. primeiro os itens de `pendencias` que começam com "Atenção:" (dias faltando no dash, comparação
   distorcida): diga com clareza quais números do relatório podem estar errados e por quê;
3. depois a lista do que preencher à mão (os slides com a etiqueta azul "PREENCHER MANUALMENTE"),
   **sempre com o motivo** que vem depois de "Por quê:" (ex.: o dash não guarda esse dado por mês, a
   fonte não está conectada, a API não manda), lembrando que dá para apagar o tópico que o cliente não usa;
4. se o mês não acabou, o aviso.

## O que a skill faz e o que não faz

- Modelos: **ecommerce** (métricas gerais, comparativos, ano anterior, criativos, produtos,
  demográfico, e-mail, SEO, alinhamento) e **local** (tabelas da Meta e do Google Ads, criativos,
  funil do CRM, alinhamento). Cada cliente recebe **só o que o relatório manual dele tem**: o perfil
  do cliente diz quais slides, tabelas, linhas e etapas do funil entram, e quais slides extras vão
  para preencher à mão. O perfil fica no dash (tela Configurar do cliente, bloco "Relatório
  mensal"); não existe arquivo de perfil nesta pasta. Cliente sem perfil = padrão do modelo.
- Fica manual (etiqueta azul): o que a fonte não tem no dash (loja não conectada, CRM com erro,
  visitas ao perfil e novos seguidores vindos do anúncio, mês sem dado no GA4), os slides extras do
  perfil (ex.: painel de outro sistema, lista de leads, prints) e o que o cliente faz fora do dash.
- Textos do time (próximos passos, revisão do planejamento) vêm com um rascunho: o time revisa.
- Moeda: a do cliente (vem do dash; loja no exterior sai em euro).
- E-mail: edrone (carga manual) ou Klaviyo (sync); na Klaviyo os números são das campanhas enviadas no mês.
- Nunca mostra dado pessoal de lead: a API manda o CRM só em contagens.
- Atualizar a skill: `git pull` nesta pasta.
