"""Monta os dados do dashboard de notas M6 (score, urgência, ranking).

Uso: python3 -I scripts/dados_dashboard_m6.py <raiz> <cruz.json> <saida.json>
"""
import datetime as dt
import importlib.util
import json
import re
import sys

ROOT, CRUZ, OUT = sys.argv[1:4]
HOJE = dt.date(2026, 12, 1)

spec = importlib.util.spec_from_file_location("p", f"{ROOT}/scripts/pareceres_m6.py")
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
P = mod.P
spec2 = importlib.util.spec_from_file_location("a", f"{ROOT}/scripts/acoes_m6.py")
mod2 = importlib.util.module_from_spec(spec2)
spec2.loader.exec_module(mod2)
ACAO = mod2.A
notas = json.load(open(CRUZ, encoding="utf-8"))

ATIVO_NOME = {"FORTE": "FPSO Forte", "FRADE": "FPSO Frade", "BRAVO": "FPSO Bravo", "POLVO": "Polvo A",
              "PERGA": "WHP-A", "PERGB": "WHP-B", "PERGC": "WHP-C", "PERGF": "FPSO Peregrino"}
TEC = {"Análise de Óleo Lubrificante": "Óleo lubrificante", "Análise de Vibração (Offline)": "Vibração offline",
       "Análise de Vibração (Online)": "Vibração online", "Temperatura (Online)": "Lighthouse"}

# nível unificado: 4 crítico, 3 alarme/anormal, 2 alerta/monitorar, 1 normal, 0 sem dado
NIVEL_VIB = {"Crítico": 4, "Alarme": 3, "Alerta": 2, "Normal": 1}
NIVEL_OLEO = {"Crítico": 4, "Anormal": 3, "Monitorar": 2, "Atenção": 2, "Normal": 1}
NOME_NIVEL = {4: "Crítico", 3: "Alarme / Anormal", 2: "Alerta / Monitorar", 1: "Normal", 0: "Sem dado"}
PTS_VIB = {4: 6, 3: 3, 2: 1}
PTS_OLEO = {4: 3, 3: 2, 2: 1}
# causa do óleo alterado lida no texto do laudo (partícula sozinha não pontua)
CAUSAS = [("água", r"água"), ("viscosidade", r"viscosidade"), ("degradação/TAN", r"TAN|acidez|degrada|oxida"),
          ("limalhas", r"limalha"), ("desgaste", r"desgaste anormal|estanho|indica desgaste")]

# nota com o RDO no objeto errado: a evidência real está no motor do mesmo conjunto
RDO_EXTRA = {"10492996": "66PX001-M01"}
DUPLICADAS = {"10385771": "10398146", "10426834": "10497990", "10497991": "10497987", "10539666": "10497987",
              "10543383": "10546376", "10353223": "10513962"}
VALIDAR = {"10534034", "10534035", "10513962", "10546377"}
SEG = re.compile(r"INCEN|INCÊN|FIRE|JOCKEY|LASTRO|EMERG|GUINDAST|CRANE|BOTE|BALEEIRA|SDV|VENTIL|RADIAT", re.I)
MES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def num(x):
    try:
        return float(str(x).replace(",", "."))
    except (TypeError, ValueError):
        return None


def mes_txt(s):
    """'26/10/2026' ou '2026-10-26' -> 'out/26'"""
    s = str(s or "")
    m = re.match(r"(\d{2})/(\d{2})/(\d{4})", s) or None
    if m:
        return f"{MES[int(m.group(2)) - 1]}/{m.group(3)[2:]}"
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return f"{MES[int(m.group(2)) - 1]}/{m.group(1)[2:]}"
    return ""


# índice de todas as linhas de RDO para RDO_EXTRA
todas_rdo = {}
for n in notas:
    for r in n["rdo"]:
        todas_rdo[r["tag"]] = r
import csv, glob  # noqa: E402
for f in glob.glob(f"{ROOT}/*/RDO_Vibracao/*.csv"):
    rows = [r for r in csv.reader(open(f, encoding="utf-8-sig"), delimiter=";") if any(c.strip() for c in r)]
    head = rows[0]
    for r in rows[1:]:
        r = (r + [""] * 12)[:12]
        todas_rdo.setdefault(r[2], {"tag": r[2], "hist": [(head[5], r[5]), (head[6], r[6])], "status": r[7],
                                    "data": r[8], "modo": r[10], "obs": " ".join(r[11].split())})

saida = []
for n in notas:
    sit, parecer, acao = P[n["nota"]]
    pref = n["loc"].split("-")[0]
    ativo = "PERGF" if pref == "1299" else pref
    tec = TEC.get(n["tipo"])
    if not tec:
        tec = "Óleo lubrificante" if "óleo" in n["titulo"].lower() or "oleo" in n["titulo"].lower() else "Vibração offline"
    concl = dt.date.fromisoformat(n["concl"][:10]) if n["concl"] else None
    dias = (HOJE - concl).days if concl else None

    # vibração: pior status atual do conjunto
    rdo = list(n["rdo"])
    if n["nota"] in RDO_EXTRA and RDO_EXTRA[n["nota"]] in todas_rdo:
        rdo.append(todas_rdo[RDO_EXTRA[n["nota"]]])
    vib_niv, vib_prev, vib_txt = 0, 0, ""
    for r in rdo:
        lv = NIVEL_VIB.get(r["status"], 0)
        prev = NIVEL_VIB.get(r["hist"][1][1], 0) or NIVEL_VIB.get(r["hist"][0][1], 0)
        if lv > vib_niv or (lv == vib_niv and not vib_txt):
            vib_niv, vib_prev = lv, prev
            st = r["status"] or "sem status"
            vib_txt = f"Vib. {st} {mes_txt(r['data'])}".strip()
            if r["modo"] and lv >= 2:
                vib_txt += f" ({r['modo'].lower()})"
            if r["tag"] != (n["tag"] or "") and RDO_EXTRA.get(n["nota"]) == r["tag"]:
                vib_txt += f" no {r['tag']}"
    vib_recor = any(NIVEL_VIB.get(r["status"], 0) >= 2 and NIVEL_VIB.get(r["hist"][1][1], 0) >= 2 for r in rdo)

    # óleo: última amostra com laudo
    hs = [h for h in n["oleo_hist"] if h["saude"] not in ("", "-", None)]
    oleo_niv, oleo_prev, oleo_txt, metal = 0, 0, "", None
    if hs:
        u = hs[-1]
        oleo_niv = NIVEL_OLEO.get(u["saude"], 0)
        oleo_prev = NIVEL_OLEO.get(hs[-2]["saude"], 0) if len(hs) > 1 else 0
        fe, cu = num(u.get("fe")), num(u.get("cu"))
        metal = max([x for x in (fe, cu) if x is not None], default=None)
        det = []
        if fe:
            det.append(f"Fe {fe:g}")
        if cu and cu >= 10:
            det.append(f"Cu {cu:g}")
        iso = str(u.get("iso") or "")
        if re.match(r"\d+/\d+", iso):
            det.append(f"ISO {iso}")
        elif iso and iso not in ("None", "-"):
            det.append(iso.lower())
        oleo_txt = f"Óleo {u['saude']} {mes_txt(u['coleta'])}"
        if det and oleo_niv >= 2:
            oleo_txt += f" ({', '.join(det)})"
    oleo_recor = len(hs) >= 2 and all(NIVEL_OLEO.get(h["saude"], 0) >= 2 for h in hs[-2:])
    n_crit_seg = 0
    for h in reversed(hs):
        if h["saude"] == "Crítico":
            n_crit_seg += 1
        else:
            break
    if n_crit_seg >= 3:
        oleo_txt += f", {n_crit_seg} críticos seguidos"

    # criticidade da nota = condição que abriu a nota (laudo normal não abre nota)
    crit = 0
    if tec == "Óleo lubrificante":
        t = n["titulo"].upper().replace("Í", "I")
        if "CRITICO" in t:
            crit = 4
        elif "ANORMAL" in t or "ALARME" in t:
            crit = 3
        elif "MONITORAR" in t or "ATENCAO" in t or "ATENÇÃO" in t:
            crit = 2
        elif n["oleo_amostra_nota"]:
            crit = NIVEL_OLEO.get(n["oleo_amostra_nota"]["saude"], 0)
        elif hs and n["criada"]:
            # nota sem status no título: laudo vigente quando a nota foi criada
            antes = [h for h in hs if h["coleta"] <= n["criada"][:10]]
            if antes:
                crit = NIVEL_OLEO.get(antes[-1]["saude"], 0)
    elif tec in ("Vibração offline", "Vibração online"):
        # pior status registrado no RDO (campanhas anteriores e atual) do conjunto da nota
        crit = max([NIVEL_VIB.get(v, 0) for r in rdo for v in [r["status"], r["hist"][0][1], r["hist"][1][1]]], default=0)
    if crit == 1:
        crit = 0  # nota aberta sem achado alterado nos dados disponíveis

    # score
    score, motivos = 0, []
    if vib_niv in PTS_VIB:
        score += PTS_VIB[vib_niv]; motivos.append(f"vibração {NOME_NIVEL[vib_niv].lower()} +{PTS_VIB[vib_niv]}")
    if oleo_niv in PTS_OLEO:
        score += PTS_OLEO[oleo_niv]; motivos.append(f"óleo {NOME_NIVEL[oleo_niv].lower()} +{PTS_OLEO[oleo_niv]}")
        if metal and metal >= 100:
            score += 3; motivos.append(f"metal de desgaste {metal:g} ppm +3")
        elif metal and metal >= 50:
            score += 2; motivos.append(f"metal de desgaste {metal:g} ppm +2")
        if oleo_niv >= 2:
            causas = [c for c, rx in CAUSAS if re.search(rx, hs[-1]["avaliacao"] or "", re.I)]
            if causas:
                pts = min(2, len(causas))
                score += pts; motivos.append(f"laudo aponta {', '.join(causas)} +{pts}")
    if vib_niv >= 2 and oleo_niv >= 2:
        score += 3; motivos.append("vibração e óleo alterados no conjunto +3")
    if vib_recor or oleo_recor:
        score += 1; motivos.append("recorrente +1")
    if (vib_niv >= 2 and vib_niv > vib_prev > 0) or (oleo_niv >= 2 and oleo_niv > oleo_prev > 0):
        score += 1; motivos.append("piorou +1")
    if n_crit_seg >= 3:
        score += 1; motivos.append("crítico há 3+ coletas +1")
    texto_seg = " ".join([n["desc_loc"], n["titulo"]] + [r.get("area", "") + " " + r.get("desc", "") for r in n["rdo"]])
    seg = bool(SEG.search(texto_seg))
    if seg and score > 0:
        score += 1; motivos.append("função de segurança +1")

    urg = "Alta" if score >= 7 else ("Média" if score >= 4 else "Baixa")
    vencida = dias is not None and dias > 0
    if n["nota"] in DUPLICADAS:
        rec, grupo = "CONSOLIDAR", 5
    elif sit == "ENCERRAR":
        rec, grupo = "AVALIAR ENCERRAMENTO", 5
    elif n["nota"] in VALIDAR or score == 0:
        rec, grupo = "VALIDAR EVIDÊNCIA", 4
    elif urg == "Alta" or (urg == "Média" and vencida):
        rec, grupo = "PRIORIZAR JÁ", 1
    elif urg == "Média":
        rec, grupo = "PROGRAMAR NO CICLO", 2
    else:
        rec, grupo = "MANTER NO PRAZO", 3

    ev = " · ".join(x for x in [vib_txt if vib_niv else "", oleo_txt if oleo_niv else ""] if x)
    if not ev:
        ev = vib_txt or oleo_txt or ("Sem medição offline (instrumentação/online)" if tec in ("Lighthouse", "Vibração online") else "Sem dado posterior à nota")

    saida.append({
        "nota": n["nota"], "ordem": str(n["ordem"] or ""), "ativo": ativo, "ativo_nome": ATIVO_NOME.get(ativo, ativo),
        "tec": tec, "titulo": n["titulo"], "tag": n["tag"] or "", "equip": n["desc_loc"],
        "criada": n["criada"][:10] if n["criada"] else "", "concl": concl.isoformat() if concl else "",
        "dias": dias, "vencida": vencida, "crit": crit, "vib": vib_niv, "oleo": oleo_niv,
        "score": score, "motivos": motivos, "urg": urg, "rec": rec, "grupo": grupo, "seg": seg,
        "ev": ev, "sit": sit, "parecer": parecer, "acao": ACAO[n["nota"]],
    })

saida.sort(key=lambda x: (x["grupo"], -x["score"], -(x["dias"] or -999), int(x["nota"])))
for i, x in enumerate(saida, 1):
    x["rank"] = i
json.dump({"ref": HOJE.isoformat(), "notas": saida}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False)

import collections  # noqa: E402
print(collections.Counter(x["urg"] for x in saida), collections.Counter(x["rec"] for x in saida))
for x in saida[:30]:
    print(x["rank"], x["nota"], x["ativo"], x["score"], x["urg"], x["rec"], x["sit"], x["dias"], "|", x["ev"])
