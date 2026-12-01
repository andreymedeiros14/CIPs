# Campo de Peregrino

Dados de manutenção preditiva do campo de Peregrino (FPSO Peregrino e plataformas WHP-A, WHP-B e WHP-C).

## RDO_Vibracao

RDOs de vibração exportados em CSV (separador `;`, UTF-8). Algumas observações têm quebra de linha dentro do campo, então leia com um parser de CSV e não linha a linha.

| Arquivo | Ativo | Mês | Equipamentos | Campanhas anteriores |
|---|---|---|---|---|
| RDO_FPSO_Peregrino_SET-26_Vibracao.csv | FPSO Peregrino | SET/26 | 313 | Fev/26, Jun/26 |
| RDO_WHP-A_SET-26_Vibracao.csv | WHP-A | SET/26 | 89 | Abr/26, Jul/26 |
| RDO_WHP-B_SET-26_Vibracao.csv | WHP-B | SET/26 | 127 | Mar/26, Jun/26 |
| RDO_WHP-C_SET-26_Vibracao.csv | WHP-C | SET/26 | 138 | Jun/26, Set/26 |

Colunas: Área, Loc. instalação, TAG, Descrição, Grupo, duas campanhas anteriores, Status, Data, Técnicas, Modo de falha, Obs.

Pontos de atenção nos dados de origem:

- WHP-B: os quatro itens do Sistema de Combate a Incêndio estão com data 01/09/2023, provável erro de digitação para 2026.
- WHP-B: 32 linhas do Sistema de Injeção de Água usam o local de instalação como TAG e não têm Grupo preenchido.
- WHP-C: a coluna Set/26 está vazia. O status atual fica só na coluna Status.
- WHP-C: alguns TAGs aparecem duas vezes (bomba e motor com o mesmo TAG, ex. WHPC-PS001A). Use a Descrição para separar.

## Laudos_Oleo

`Laudos_Oleo_Peregrino.xlsx`, aba única "Resultado das Amostras" com cerca de 490 amostras do programa Lubrax (coletas até out/26).
