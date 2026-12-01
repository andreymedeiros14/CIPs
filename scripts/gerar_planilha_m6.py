"""Gera Notas_M6/Analise_Notas_M6.xlsx a partir do cruzamento e dos pareceres.

Uso: python3 -I scripts/gerar_planilha_m6.py <raiz_do_repo> <cruz.json>
"""
import collections
import csv
import datetime as dt
import glob
import importlib.util
import json
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT, CRUZ = sys.argv[1], sys.argv[2]
HOJE = dt.date(2026, 12, 1)
spec = importlib.util.spec_from_file_location("p", f"{ROOT}/scripts/pareceres_m6.py")
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
P = mod.P
notas = json.load(open(CRUZ, encoding="utf-8"))

ORDEM = ["ESCALAR", "MANTER", "REVISAR", "SEM DADO", "ENCERRAR"]
COR = {"ESCALAR": "F4B6B6", "MANTER": "FCE4B6", "REVISAR": "D9D2F0", "SEM DADO": "E3E3E3", "ENCERRAR": "C9E8C9"}
HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="BFBFBF")
BORDA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def d(s):
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except ValueError:
        return None


def br(x):
    return x.strftime("%d/%m/%Y") if x else ""


def txt_vib(n):
    out = []
    for r in n["rdo"]:
        h = " > ".join(f"{k}: {v or '-'}" for k, v in r["hist"])
        s = f"{r['tag']}: {h} > Atual: {r['status']} ({r['data']})"
        if r["modo"]:
            s += f" | {r['modo']}"
        out.append(s)
    return "\n".join(out)


def txt_oleo(n):
    hs = n["oleo_hist"]
    if not hs:
        if n["oleo_id_nota"]:
            return f"Amostra {n['oleo_id_nota']} não encontrada no laudo"
        return ""
    seq = " > ".join(f"{h['coleta'][8:10]}/{h['coleta'][5:7]}/{h['coleta'][2:4]} {h['saude'] or '-'}" for h in hs[-6:])
    ult = next((h for h in reversed(hs) if h["saude"] not in ("", "-")), hs[-1])
    fonte = (n["oleo_fonte"] or "").split(" ")[0]
    aval = ult["avaliacao"][:400]
    return f"[{fonte}] {seq}\nÚltimo laudo ({ult['coleta'][8:10]}/{ult['coleta'][5:7]}/{ult['coleta'][:4]}): {aval}"


def cabecalho(ws, cols, larguras):
    for j, (c, w) in enumerate(zip(cols, larguras), start=1):
        cell = ws.cell(row=1, column=j, value=c)
        cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BORDA
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30


wb = Workbook()

# ---------- Notas ----------
ws = wb.active
ws.title = "Notas"
cols = ["Situação", "Nota", "Ativo", "Técnica", "Título da nota", "Equipamento", "Criada", "Concl. desejada",
        "Dias aberta", "Vencida", "Evidência vibração (RDO)", "Evidência óleo (laudos)", "Parecer", "Ação recomendada"]
cabecalho(ws, cols, [12, 11, 14, 22, 30, 34, 11, 12, 8, 8, 48, 60, 60, 50])
linhas = []
for n in notas:
    sit, parecer, acao = P[n["nota"]]
    criada, concl = d(n["criada"]), d(n["concl"])
    equip = " ".join(x for x in [n["tag"], n["desc_loc"]] if x) or n["loc"]
    linhas.append([sit, int(n["nota"]), n["ativo"], n["tipo"], n["titulo"], equip, criada, concl,
                   (HOJE - criada).days if criada else None, "Sim" if concl and concl < HOJE else "Não",
                   txt_vib(n), txt_oleo(n), parecer, acao])
linhas.sort(key=lambda l: (ORDEM.index(l[0]), l[2], l[7] or HOJE))
for i, l in enumerate(linhas, start=2):
    for j, v in enumerate(l, start=1):
        c = ws.cell(row=i, column=j, value=v)
        c.alignment, c.border = WRAP, BORDA
        if isinstance(v, dt.date):
            c.number_format = "DD/MM/YYYY"
    ws.cell(row=i, column=1).fill = PatternFill("solid", fgColor=COR[l[0]])
    ws.cell(row=i, column=1).font = Font(bold=True)
    if l[9] == "Sim":
        ws.cell(row=i, column=10).font = Font(bold=True, color="B00000")
ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(linhas) + 1}"

# ---------- Resumo ----------
rs = wb.create_sheet("Resumo", 0)
rs["A1"] = "Análise das notas M6 abertas"
rs["A1"].font = Font(bold=True, size=14)
rs["A2"] = f"Base: Historico_M6.xlsx ({len(notas)} notas), RDOs de vibração set a nov/26, laudos Sotreq e Lubrax. Revisão em {br(HOJE)}."
ativos = sorted({l[2] for l in linhas})
rs.append([])
rs.append(["Situação"] + ativos + ["Total", "Vencidas"])
hr = rs.max_row
for j in range(1, len(ativos) + 4):
    c = rs.cell(row=hr, column=j)
    c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, BORDA
cnt = collections.Counter((l[0], l[2]) for l in linhas)
venc = collections.Counter(l[0] for l in linhas if l[9] == "Sim")
for s in ORDEM:
    row = [s] + [cnt[(s, a)] or None for a in ativos] + [sum(cnt[(s, a)] for a in ativos), venc[s]]
    rs.append(row)
    rs.cell(row=rs.max_row, column=1).fill = PatternFill("solid", fgColor=COR[s])
tot = ["Total"] + [sum(cnt[(s, a)] for s in ORDEM) for a in ativos] + [len(linhas), sum(venc.values())]
rs.append(tot)
for c in rs[rs.max_row]:
    c.font = Font(bold=True)
rs.append([])
leg = [
    ("ESCALAR", "Anomalia ativa com agravamento, crítico recorrente sem ação, ou vibração e óleo apontando o mesmo problema."),
    ("MANTER", "Anomalia ativa confirmada pelo dado mais recente."),
    ("REVISAR", "Problema de cadastro: nota duplicada, objeto errado ou evidência contraditória."),
    ("SEM DADO", "Sem medição ou coleta posterior que permita julgar (indisponível, fora de rota, instrumentação)."),
    ("ENCERRAR", "Dado posterior à nota mostra condição normalizada."),
]
rs.append(["Legenda"])
rs.cell(row=rs.max_row, column=1).font = Font(bold=True)
for s, t in leg:
    rs.append([s, t])
    rs.cell(row=rs.max_row, column=1).fill = PatternFill("solid", fgColor=COR[s])
rs.column_dimensions["A"].width = 14
for j in range(2, len(ativos) + 4):
    rs.column_dimensions[get_column_letter(j)].width = 13
rs.cell(row=rs.max_row - 5, column=2).alignment = Alignment(wrap_text=False)

# ---------- RDO sem nota ----------
gs = wb.create_sheet("RDO sem nota")
cols = ["Arquivo RDO", "TAG", "Descrição", "Campanha -2", "Campanha -1", "Status atual", "Data", "Modo de falha", "Observação"]
cabecalho(gs, cols, [34, 22, 34, 12, 12, 12, 11, 18, 70])
cob = {(r["arquivo"], r["tag"], r["desc"]) for n in notas for r in n["rdo"]}
row = 2
for f in sorted(glob.glob(f"{ROOT}/*/RDO_Vibracao/*.csv")):
    rows = [r for r in csv.reader(open(f, encoding="utf-8-sig"), delimiter=";") if any(c.strip() for c in r)]
    head = rows[0]
    for r in rows[1:]:
        r = (r + [""] * 12)[:12]
        arq = f.split("/")[-1]
        if r[7] in ("Alarme", "Crítico", "Alerta") and (arq, r[2], r[3]) not in cob:
            vals = [arq, r[2], r[3], f"{head[5]}: {r[5] or '-'}", f"{head[6]}: {r[6] or '-'}", r[7], r[8], r[10], " ".join(r[11].split())]
            for j, v in enumerate(vals, start=1):
                c = gs.cell(row=row, column=j, value=v)
                c.alignment, c.border = WRAP, BORDA
            gs.cell(row=row, column=6).fill = PatternFill("solid", fgColor="F4B6B6" if r[7] != "Alerta" else "FCE4B6")
            row += 1

out = f"{ROOT}/Notas_M6/Analise_Notas_M6.xlsx"
wb.save(out)
print(out, len(linhas), "notas;", row - 2, "itens de RDO sem nota")
