---
name: relatorio-mensal
description: Gera o relatório mensal de um cliente da OAK Agência no design padrão, com os dados do dash da OAK (Meta Ads, Google Ads, GA4, Search Console, loja, e-mail e CRM), e sobe no Google Drive como Google Slides. Use quando pedirem "relatório mensal", "/relatorio-mensal", "gera o relatório da <cliente> de <mês>", "report do mês" ou similar. Usa a chave pessoal de relatório do dash (página Skills).
---

# Relatório mensal da OAK

Monta o relatório mensal de um cliente a partir de `https://dash.oakagencia.com.br/api/report`, no
design padrão da OAK, e entrega o link do Google Slides com a lista do que falta preencher à mão.
O perfil de cada cliente (modelo, blocos manuais, tabelas da Meta) e o template vêm do dash: esta
pasta só tem o código.

## 1. Entender o pedido

- **Cliente**: rode `python "<pasta da skill>/scripts/relatorio.py" --listar` (slug, nome, modelo,
  status) e ache o slug pelo nome (ex.: "Casa Faria" → `casa-faria`). Se não achar ou houver dúvida,
  pergunte uma vez, mostrando a lista.
- **Mês**: converta para `AAAA-MM` ("novembro" → o novembro mais recente que já começou). Sem mês, deixe
  em branco: o script usa o último mês fechado. Se o mês pedido é o mês atual, avise que ele ainda não
  acabou (o script também avisa).

## 2. Conferir o ambiente (só na primeira vez ou se der erro)

- Python 3 com as dependências: `python -m pip install -r "<pasta da skill>/requirements.txt"`.
- Chave de relatório: o script lê `~/.oak/report-key.txt` (ou as variáveis `OAK_REPORT_KEY` /
  `OAK_REPORT_KEY_FILE`). **Nunca peça a chave no chat, nunca a mostre, nunca abra o arquivo e nunca a
  grave em outro lugar.** Se faltar ou der 401, explique: a pessoa entra no dash da OAK, abre a página
  **Skills**, clica em "Gerar chave de acesso" e roda no terminal o comando que aparece (ele salva o
  arquivo).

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
  429 = muitas chaves erradas, esperar 15 minutos. Não tente contornar.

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
2. a lista de `pendencias` (o que preencher à mão; os slides com a etiqueta azul "PREENCHER MANUALMENTE"
   são os mesmos), lembrando que dá para apagar o tópico que o cliente não usa;
3. se o mês não acabou, o aviso.

## O que a skill faz e o que não faz

- Modelos: **ecommerce** (métricas gerais, comparativo, ano anterior, criativos, produtos, demográfico,
  e-mail, SEO, alinhamento) e **local** (Meta Ads e Google Ads só com os campos do relatório manual,
  criativos, resultado geral com o funil do CRM, alinhamento). O perfil de cada cliente fica no dash;
  para mudar, fale com o Gabriel (não existe arquivo de perfil nesta pasta).
- Fica manual (etiqueta azul): o que o dash ainda não traz (produtos e estados da loja, páginas e
  buscas do Search Console por mês, SEO do GA4, ano anterior, visitas ao perfil e novos seguidores
  vindos do anúncio) e o que o cliente faz fora do dash.
- Textos do time (próximos passos, revisão do planejamento) vêm com um rascunho: o time revisa.
- Nunca mostra dado pessoal de lead: a API manda o CRM só em contagens.
- Atualizar a skill: `git pull` nesta pasta.
