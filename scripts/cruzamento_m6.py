"""Cruza as notas M6 com RDOs de vibração e laudos de óleo (Sotreq e Lubrax).

Uso: python3 -I scripts/cruzamento_m6.py <raiz_do_repo> <saida.json>
"""
import csv
import datetime as dt
import glob
import json
import re
import sys
import warnings

import openpyxl

warnings.filterwarnings("ignore")
ROOT = sys.argv[1]
OUT = sys.argv[2]
HOJE = dt.datetime(2026, 12, 1)

RDO_POR_PREFIXO = {
    "BRAVO": "Frota_Antiga/RDO_Vibracao/RDO_FPSO_Bravo_NOV-26_Vibracao.csv",
    "FORTE": "Frota_Antiga/RDO_Vibracao/RDO_FPSO_Forte_OUT-26_Vibracao.csv",
    "FRADE": "Frota_Antiga/RDO_Vibracao/RDO_FPSO_Frade_OUT-26_Vibracao.csv",
    "POLVO": "Frota_Antiga/RDO_Vibracao/RDO_Plataforma_Polvo_A_OUT-26_Vibracao.csv",
    "PERGA": "Campo_Peregrino/RDO_Vibracao/RDO_WHP-A_SET-26_Vibracao.csv",
    "PERGB": "Campo_Peregrino/RDO_Vibracao/RDO_WHP-B_SET-26_Vibracao.csv",
    "PERGC": "Campo_Peregrino/RDO_Vibracao/RDO_WHP-C_SET-26_Vibracao.csv",
    "PERGF": "Campo_Peregrino/RDO_Vibracao/RDO_FPSO_Peregrino_SET-26_Vibracao.csv",
    "1299": "Campo_Peregrino/RDO_Vibracao/RDO_FPSO_Peregrino_SET-26_Vibracao.csv",
}
ATIVO = {"BRAVO": "FPSO Bravo", "FORTE": "FPSO Forte", "FRADE": "FPSO Frade", "POLVO": "Polvo A",
         "PERGA": "WHP-A", "PERGB": "WHP-B", "PERGC": "WHP-C", "PERGF": "FPSO Peregrino", "1299": "FPSO Peregrino"}


def norm(s):
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def ddmmyyyy(s):
    try:
        return dt.datetime.strptime(str(s).strip()[:10], "%d/%m/%Y")
    except ValueError:
        return None


def fmt(d):
    return d.strftime("%d/%m/%Y") if isinstance(d, dt.datetime) else (d or "")


# ---------- RDOs ----------
rdos = {}
for pref, path in RDO_POR_PREFIXO.items():
    if path in rdos:
        continue
    rows = list(csv.reader(open(f"{ROOT}/{path}", encoding="utf-8-sig"), delimiter=";"))
    head = rows[0]
    itens = []
    for r in rows[1:]:
        if not any(c.strip() for c in r):
            continue
        r = (r + [""] * 12)[:12]
        itens.append({
            "area": r[0], "loc": r[1], "tag": r[2], "desc": r[3], "grupo": r[4],
            "hist": [(head[5], r[5]), (head[6], r[6])], "status": r[7], "data": r[8],
            "modo": r[10], "obs": " ".join(r[11].split()), "arquivo": path.split("/")[-1],
        })
    rdos[path] = itens


# Vínculos conferidos manualmente quando o local da nota não bate com o RDO
RDO_MANUAL = {
    "10430155": "PBE-3230-SUL",          # skid SUL de combate a incêndio, Polvo A
    "10485483": "FORTE-M-511101C",       # motor da bomba lift C, Forte
    "10498783": "FRADE - PBA-1230B",     # nota no motor 045-PM-1230B, RDO só tem a bomba
    "10534035": "WHPB-44-P-1500",        # thrust chamber da bomba WIP 44-P-1500, WHP-B
    "10334388": "FRADE-ZAN-8300",        # turbina TG4, Frade (System One)
    "10546367": "FRADE-CAE-1350",        # HP compressor trem 1, Frade
}


def achar_rdo(pref, loc, tag, desc, nota=None):
    path = RDO_POR_PREFIXO.get(pref)
    if not path:
        return []
    itens = rdos[path]
    if nota in RDO_MANUAL:
        return [i for i in itens if i["tag"] == RDO_MANUAL[nota]]
    achados = [i for i in itens if i["loc"] and norm(i["loc"]) == norm(loc)]
    if not achados and tag:
        t = norm(tag)
        achados = [i for i in itens if norm(i["tag"]) == t or norm(i["tag"]).endswith(t) or t.endswith(norm(i["tag"])) and len(norm(i["tag"])) > 5]
    if not achados and desc:
        # tenta o primeiro token da descrição do equipamento (ex.: 'PBB-4350-03 BOMBA ...')
        tok = norm(str(desc).split()[0])
        if len(tok) > 5:
            achados = [i for i in itens if norm(i["tag"]) == tok]
    return achados


# ---------- Sotreq ----------
sotreq = []
wb = openpyxl.load_workbook(f"{ROOT}/Frota_Antiga/Laudos_Oleo/Laudos_Oleo_Sotreq.xlsx", read_only=True)
for ws in wb.worksheets:
    for r in ws.iter_rows(min_row=5, values_only=True):
        if not r or not r[0]:
            continue
        sotreq.append({
            "fonte": "Sotreq/" + ws.title, "amostra": str(r[0]).strip(), "frota": r[1], "serie": str(r[2] or "").strip(),
            "jobsite": r[5], "comp": r[6], "coleta": r[11], "resultado": r[13], "saude": r[14],
            "oleo": f"{r[21] or ''} {r[22] or ''}".strip(),
            "fe": r[38], "cu": r[37], "si": r[33], "na": r[31], "agua": r[52], "v100": r[49], "iso": r[59], "tan": r[56],
            "v40": r[114] if len(r) > 114 else None, "h2o": r[105] if len(r) > 105 else None,
            "pqi": r[189] if len(r) > 189 else None,
            "avaliacao": " ".join(str(r[355] or "").split()) if len(r) > 355 else "",
        })
sotreq_por_amostra = {s["amostra"]: s for s in sotreq}

# ---------- Lubrax ----------
lubrax = []
ws = openpyxl.load_workbook(f"{ROOT}/Campo_Peregrino/Laudos_Oleo/Laudos_Oleo_Peregrino.xlsx", read_only=True).worksheets[0]
rows = list(ws.iter_rows(values_only=True))
H = rows[0]
idx = {}
for j, h in enumerate(H):
    idx.setdefault(h, j)
for r in rows[1:]:
    if not r or not r[2]:
        continue
    g = lambda nome: r[idx[nome]] if nome in idx and idx[nome] < len(r) else None
    lubrax.append({
        "fonte": "Lubrax", "amostra": str(g("Número da Amostra")).strip(), "tag": str(g("Tag / frota") or "").strip(),
        "serie": str(g("Serie / chassi") or "").strip(), "cod_eq": str(g("Código externo do equipamento") or "").strip(),
        "familia": g("Família do equipamento"), "comp": g("Nome do compartimento"), "obra": g("Obra / unidade"),
        "coleta": ddmmyyyy(g("Data de coleta")) or ddmmyyyy(g("Data de recebimento")),
        "liberacao": g("Data de liberação do resultado"), "saude": (g("Status da amostra") or "").strip(),
        "avaliacao": " ".join(str(g("Avaliação") or "").split()), "acoes": " ".join(str(g("Ações de inspeção") or "").split()),
        "fe": g("Ferro"), "cu": g("Cobre"), "si": g("Silício"), "pq": g("PQ Index"), "agua": g("KF Volumétrico"),
        "iso": g("Classe ISO"), "v40": g("Viscosidade 40°C"), "oxi": g("Oxidação-FTIR"),
    })
lubrax_por_amostra = {s["amostra"]: s for s in lubrax}


def chave_eq_sotreq(s):
    return (norm(s["serie"]), norm(s["comp"]))


def tag_lubrax(t):
    t = str(t or "").split(" - ")[0].strip().upper()
    t = re.sub(r"^(1294|1298|1299|1349)-", "", t)
    t = re.sub(r"^PA-", "", t)
    t = t.replace("71P1001", "71PI001")
    return norm(t)


def chave_eq_lubrax(s):
    # o ponto de coleta varia (dreno, vareta, bocal), então o histórico é por equipamento
    return tag_lubrax(s["tag"] or s["serie"])


def historico(base, chave_fn, chave):
    hs = [s for s in base if chave_fn(s) == chave and s["coleta"]]
    return sorted(hs, key=lambda s: s["coleta"])


def resumo_amostra(s):
    if s["fonte"] == "Lubrax":
        q = f"Fe {s['fe']}, Cu {s['cu']}, Si {s['si']}, PQ {s['pq']}, água KF {s['agua']} ppm, ISO {s['iso'] or '-'}"
    else:
        q = f"Fe {s['fe']}, Cu {s['cu']}, Si {s['si']}, Na {s['na']}, água {s['agua']}, V100 {s['v100']}, ISO {s['iso']}"
    return f"{fmt(s['coleta'])} {s['saude']} ({q})"


# ---------- Notas ----------
ws = openpyxl.load_workbook(f"{ROOT}/Notas_M6/Historico_M6.xlsx", read_only=True).worksheets[0]
linhas_notas = [r for r in list(ws.iter_rows(values_only=True))[1:] if r and r[3]]
LOC_LUBRAX = {}
for r in linhas_notas:
    m2 = re.search(r"\b(\d{10})\b", r[4] or "")
    if m2 and m2.group(1) in lubrax_por_amostra:
        LOC_LUBRAX.setdefault(r[11], chave_eq_lubrax(lubrax_por_amostra[m2.group(1)]))
# vínculos de local para equipamento Lubrax inferidos (amostra da nota fora do export)
LOC_LUBRAX.setdefault("PERGC-FSCI-MBB-01-13-01", "71PI001AX01")   # gearbox bomba incêndio A (par da 04-13-01 = B)
LOC_LUBRAX.setdefault("PERGA-PSAI-MBB-25-16-01-01", "44P1801")    # tanque de óleo da WIP 44-P-1801
notas = []
for r in linhas_notas:
    if not r or not r[3]:
        continue
    n = {
        "nota": str(r[3]), "cod": r[1], "tipo": r[2], "titulo": r[4], "concl": r[5], "ordem": r[6],
        "cent": r[7], "prio": r[8], "loc": r[11] or "", "desc_loc": r[12] or "", "equip": r[13] or "",
        "tag": r[14] or "", "criada": r[16], "inicio_avaria": r[20], "status_sis": r[25], "notif": r[27],
    }
    pref = n["loc"].split("-")[0]
    n["ativo"] = ATIVO.get(pref, pref)
    n["atrasada"] = bool(isinstance(n["concl"], dt.datetime) and n["concl"] < HOJE)
    n["dias_aberta"] = (HOJE - n["criada"]).days if isinstance(n["criada"], dt.datetime) else None

    # vibração (RDO)
    n["rdo"] = achar_rdo(pref, n["loc"], n["tag"], n["desc_loc"], n["nota"])

    # óleo
    amostra_nota, hist, fonte_oleo = None, [], None
    m = re.search(r"(U\d{3}-\d{5}-\d{4})", n["titulo"] or "")
    m2 = re.search(r"\b(\d{10})\b", n["titulo"] or "")
    if m and m.group(1) in sotreq_por_amostra:
        amostra_nota = sotreq_por_amostra[m.group(1)]
        hist = historico(sotreq, chave_eq_sotreq, chave_eq_sotreq(amostra_nota))
        fonte_oleo = "Sotreq"
    elif m2 and m2.group(1) in lubrax_por_amostra:
        amostra_nota = lubrax_por_amostra[m2.group(1)]
        hist = historico(lubrax, chave_eq_lubrax, chave_eq_lubrax(amostra_nota))
        fonte_oleo = "Lubrax"
    elif n["loc"] in LOC_LUBRAX:
        # amostra da nota fora do export, mas outra nota no mesmo local já mostrou o equipamento
        hist = [s for s in lubrax if chave_eq_lubrax(s) == LOC_LUBRAX[n["loc"]] and s["coleta"]]
        hist = sorted(hist, key=lambda s: s["coleta"])
        fonte_oleo = "Lubrax (vínculo pelo local)"
    elif "Óleo" in (n["tipo"] or "") or "oleo" in (n["titulo"] or "").lower() or "óleo" in (n["titulo"] or "").lower():
        # nota de óleo sem amostra no título: procura pelo TAG do equipamento
        t = norm(n["tag"])
        if t:
            cand = [s for s in sotreq if norm(s["serie"]) == t] or [s for s in lubrax if t in (norm(s["tag"]), norm(s["serie"]))]
            hist = sorted([s for s in cand if s["coleta"]], key=lambda s: s["coleta"])
            fonte_oleo = cand[0]["fonte"].split("/")[0] if cand else None
    n["oleo_amostra_nota"] = amostra_nota
    n["oleo_hist"] = hist
    n["oleo_fonte"] = fonte_oleo
    n["oleo_id_nota"] = (m.group(1) if m else (m2.group(1) if m2 else None))
    notas.append(n)


def default(o):
    if isinstance(o, dt.datetime):
        return o.strftime("%Y-%m-%d")
    return str(o)


json.dump(notas, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, default=default, indent=1)
print("notas", len(notas))
print("com RDO", sum(1 for n in notas if n["rdo"]))
print("óleo com amostra da nota", sum(1 for n in notas if n["oleo_amostra_nota"]))
print("óleo com histórico", sum(1 for n in notas if n["oleo_hist"]))
