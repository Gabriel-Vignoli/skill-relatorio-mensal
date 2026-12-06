# Skill `relatorio-mensal` (Claude Code)

Skill do Claude Code da OAK Agência que gera o relatório mensal de um cliente a partir do dash da OAK
e sobe no Google Drive como Google Slides, na pasta do cliente (`<ano>/Relatórios/<MM - Mês>`, criando as pastas que faltarem; a pasta do cliente é cadastrada no dash, em Configurar › Relatório mensal).

Este repositório tem só o código. Os dados, o perfil de cada cliente e o template ficam no dash, atrás
de uma chave pessoal: sem a chave, a skill não faz nada. O que entra no relatório de cada cliente
(slides, tabelas, funil, slides extras) se ajusta no dash, na tela Configurar do cliente.

## Instalar

O jeito fácil: no dash da OAK, página **Skills**, escolha Windows ou macOS e siga os 4 passos (preparar o computador,
gerar a chave, copiar a instrução para o Claude, pedir o relatório).

À mão:

```bash
git clone https://github.com/Gabriel-Vignoli/skill-relatorio-mensal ~/.claude/skills/relatorio-mensal
python -m pip install -r ~/.claude/skills/relatorio-mensal/requirements.txt
```

A chave vai em `~/.oak/report-key.txt` (o comando pronto aparece na página Skills quando a chave é
gerada). Reinicie o Claude Code e peça, por exemplo: `/relatorio-mensal <cliente> novembro`.

Precisa de: Claude Code (app para computador ou terminal), Python 3 e o conector do Google Drive.

## Atualizar

```bash
git -C ~/.claude/skills/relatorio-mensal pull
```
