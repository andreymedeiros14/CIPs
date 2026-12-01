# Contexto do repositório

Trabalho de engenharia de manutenção preditiva (vibração e análise de óleo) sobre as notas M6 do SAP.

## Dados

- `Notas_M6/Historico_M6.xlsx`: notas M6 abertas. É a base do trabalho.
- `Frota_Antiga/`: RDOs de vibração (Bravo, Forte, Frade, Polvo A) e laudos de óleo Sotreq.
- `Campo_Peregrino/`: RDOs de vibração (FPSO Peregrino, WHP-A, WHP-B, WHP-C) e laudos de óleo Lubrax.

## Chaves de ligação

- Prefixo do local de instalação da nota: BRAVO, FORTE, FRADE, POLVO, PERGA (WHP-A), PERGB (WHP-B), PERGC (WHP-C), PERGF e 1299 (FPSO Peregrino).
- Vibração: local de instalação da nota igual ao `Loc. instalação` do RDO; senão, TAG. Vínculos manuais em `RDO_MANUAL` no `scripts/cruzamento_m6.py`.
- Óleo Sotreq: título `AO_U330-xxxxx-xxxx_...` traz o número da amostra; histórico pela coluna `Série` + compartimento. Comentário do analista na coluna `Texto Interpretação`.
- Óleo Lubrax: título `PRED_OLEO - 26000xxxxx` traz o número da amostra; histórico pela `Tag / frota` normalizada (sem prefixo 1294/1298/1299/1349).
- RDOs têm quebra de linha dentro de campo: ler com parser de CSV, separador `;`.

## Estilo das respostas

Português, direto, sem travessão longo e sem jargão de marketing.
