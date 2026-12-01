"""Gera Notas_M6/Dashboard_Preditivas_M6.html.

Uso: python3 -I scripts/gerar_dashboard_m6.py <raiz> <dash.json>
"""
import sys

ROOT, DADOS = sys.argv[1], sys.argv[2]
tpl = open(f"{ROOT}/scripts/dashboard_template.html", encoding="utf-8").read()
dados = open(DADOS, encoding="utf-8").read().replace("</", "<\\/")
logo = open(f"{ROOT}/scripts/logo_prio.b64").read().strip()
out = tpl.replace("__DADOS__", dados).replace("__LOGO__", logo)
open(f"{ROOT}/Notas_M6/Dashboard_Preditivas_M6.html", "w", encoding="utf-8").write(out)
print("ok", len(out))
