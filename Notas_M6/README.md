# Notas M6

- `Historico_M6.xlsx`: export SAP das notas M6 abertas (104 notas em 01/12/2026).
- `Analise_Notas_M6.xlsx`: situação real de cada nota, cruzando os RDOs de vibração e os laudos de óleo.
  - Aba **Resumo**: contagem por situação e ativo.
  - Aba **Notas**: evidência de vibração, evidência de óleo, parecer e ação recomendada por nota.
  - Aba **RDO sem nota**: equipamentos em Alarme, Crítico ou Alerta no RDO sem nota M6 aberta.

## Como regerar

```bash
python3 -I scripts/cruzamento_m6.py . /tmp/cruz.json
python3 -I scripts/gerar_planilha_m6.py . /tmp/cruz.json
```

`scripts/pareceres_m6.py` guarda o parecer de engenharia de cada nota. Ele é escrito à mão e precisa ser revisado quando chegarem RDOs ou laudos novos.

## Dashboard

`Dashboard_Preditivas_M6.html` abre direto no navegador, sem internet. Clicar em um ativo, técnica ou nível de criticidade filtra todos os gráficos e a lista de prioridade. A coluna de comentários salva sozinha no navegador, e o botão "Salvar arquivo com comentários" baixa uma cópia do HTML com os comentários dentro.

Para regerar:

```bash
python3 -I scripts/cruzamento_m6.py . /tmp/cruz.json
python3 -I scripts/dados_dashboard_m6.py . /tmp/cruz.json /tmp/dash.json
python3 -I scripts/gerar_dashboard_m6.py . /tmp/dash.json
```

A regra do score e da urgência está em `scripts/dados_dashboard_m6.py` e no rodapé do dashboard.
