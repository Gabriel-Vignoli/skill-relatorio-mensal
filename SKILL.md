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

Com o conector do Google Drive: `create_file` com o `.pptx`, `contentMimeType`
`application/vnd.openxmlformats-officedocument.presentationml.presentation` e o `titulo` do JSON
(ele converte para Google Slides). Mande o arquivo por referência (`sha256:<hash>:<caminho>`; calcule o
hash com `sha256sum` ou `python -c "import hashlib,sys;print(hashlib.sha256(open(sys.argv[1],'rb').read()).hexdigest())" <arquivo>`).
Se a pessoa disser a pasta do Drive do cliente, use-a como `parentId`.

Sem conector do Drive: entregue o caminho do `.pptx` e diga para abrir no Google Slides
(Arquivo > Importar slides) ou no PowerPoint.

Não apague nem substitua relatórios que já existem no Drive.

## 5. Responder

Em português, curto:
1. o link do Google Slides;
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
