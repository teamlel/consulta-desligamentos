"""
Consulta os desligamentos programados (manutenções) da CPFL para as cidades configuradas
e gera um relatório em Excel e HTML, organizado por Data / Cidade / Bairro.

Fonte: endpoint público do portal CPFL "Consulta de Desligamento Programado"
       https://spir.cpfl.com.br/Publico/ConsultaDesligamentoProgramado/Visualizar/4

Uso:
    python cpfl_desligamentos.py            # só o dia seguinte (padrão)
    python cpfl_desligamentos.py --dias 7   # os próximos 7 dias, a partir de amanhã
"""

import argparse
import html
import json
import os
import sys
import time
import urllib.parse
import urllib.request
import webbrowser
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

API = "https://spir.cpfl.com.br/api/ConsultaDesligamentoProgramado/Pesquisar"

# IDs de município no sistema da CPFL (lista do próprio formulário do portal)
CIDADES = {
    "Capela do Alto": 196,
    "Sorocaba": 238,
    "Iperó": 559,
    "Boituva": 442,
}

DIAS_SEMANA = ["seg", "ter", "qua", "qui", "sex", "sáb", "dom"]
PASTA_SAIDA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "relatorios")


def periodo_txt(inicio: date, fim: date, curto: bool = False) -> str:
    """'09/12/2026 (qua)' para um dia só; 'de 09/12/2026 a 15/12/2026' para um período."""
    fmt = "%d/%m" if curto else "%d/%m/%Y"
    if inicio == fim:
        return f"{inicio.strftime(fmt)} ({DIAS_SEMANA[inicio.weekday()]})"
    return f"de {inicio.strftime(fmt)} a {fim.strftime(fmt)}"


def consultar(id_municipio: int, inicio: date, fim: date, tentativas: int = 3) -> list:
    params = urllib.parse.urlencode({
        "PeriodoDesligamentoInicial": inicio.strftime("%d/%m/%Y"),
        "PeriodoDesligamentoFinal": fim.strftime("%d/%m/%Y"),
        "IdMunicipio": id_municipio,
    })
    req = urllib.request.Request(
        f"{API}?{params}",
        headers={"User-Agent": "Mozilla/5.0", "Accept": "application/json",
                 "X-Requested-With": "XMLHttpRequest"},
    )
    for i in range(tentativas):
        try:
            with urllib.request.urlopen(req, timeout=90) as r:
                return json.loads(r.read().decode("utf-8")).get("Data") or []
        except Exception as e:  # noqa: BLE001
            if i == tentativas - 1:
                raise
            print(f"   falha ({e}); tentando de novo...")
            time.sleep(3)
    return []


def dt(s: str) -> datetime:
    return datetime.fromisoformat(s)


def achatar(cidade: str, dados: list) -> list[dict]:
    """Transforma o JSON aninhado em uma linha por (janela de horário, bairro)."""
    linhas = []
    for mun in dados:
        for dia in mun.get("Datas", []):
            for doc in dia.get("Documentos", []):
                ini = dt(doc["PeriodoExecucaoInicial"])
                fim = dt(doc["PeriodoExecucaoPeriodoFinal"])
                pisca = bool(doc.get("MensagemPisca"))
                for b in doc.get("Bairros", []):
                    ruas = [r["NomeRua"] for r in b.get("Ruas", [])]
                    linhas.append({
                        "data": ini.date(),
                        "cidade": cidade,
                        "bairro": (b.get("NomeBairro") or "").strip().upper(),
                        "inicio": ini,
                        "fim": fim,
                        "tipo": "Pisca (< 3 min)" if pisca else "Desligamento",
                        "motivo": doc.get("NecessidadeDocumento") or "",
                        "estado": doc.get("Estado") or "",
                        "documento": doc.get("DescricaoDocumento") or "",
                        "ruas": ruas,
                    })
    # remove duplicados exatos e ordena por data / cidade / bairro / horário
    vistos, unicas = set(), []
    for l in linhas:
        k = (l["documento"], l["inicio"], l["fim"], l["bairro"], tuple(l["ruas"]))
        if k not in vistos:
            vistos.add(k)
            unicas.append(l)
    return unicas


def gerar_excel(linhas: list[dict], caminho: str, inicio: date, fim: date) -> None:
    wb = Workbook()

    # ---- Aba 1: Resumo por Data / Cidade / Bairro ------------------------------
    ws = wb.active
    ws.title = "Por bairro"
    titulo = f"CPFL - Desligamentos programados {periodo_txt(inicio, fim)}"
    ws["A1"] = titulo
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Gerado em {datetime.now():%d/%m/%Y %H:%M} | Fonte: spir.cpfl.com.br"
    ws["A2"].font = Font(italic=True, color="666666")

    cab = ["Data", "Dia", "Cidade", "Bairro", "Início", "Fim", "Tipo",
           "Motivo", "Situação", "Documento CPFL", "Qtd ruas", "Ruas afetadas"]
    ws.append([])
    ws.append(cab)
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    borda = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    for c in ws[4]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    pisca_fill = PatternFill("solid", fgColor="FFF2CC")
    desl_fill = PatternFill("solid", fgColor="F8CBAD")
    for l in linhas:
        ws.append([
            l["data"], DIAS_SEMANA[l["data"].weekday()], l["cidade"], l["bairro"],
            l["inicio"].strftime("%H:%M"), l["fim"].strftime("%H:%M"), l["tipo"],
            l["motivo"], l["estado"], l["documento"], len(l["ruas"]), "; ".join(l["ruas"]),
        ])
        row = ws.max_row
        ws.cell(row, 1).number_format = "DD/MM/YYYY"
        ws.cell(row, 7).fill = pisca_fill if l["tipo"].startswith("Pisca") else desl_fill
        for c in ws[row]:
            c.border = borda
            c.alignment = Alignment(vertical="top", wrap_text=(c.column == 12))

    larguras = [12, 6, 16, 30, 8, 8, 16, 14, 20, 16, 9, 90]
    for i, w in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"
    if linhas:
        ws.auto_filter.ref = f"A4:{get_column_letter(len(cab))}{ws.max_row}"

    # ---- Aba 2: Uma linha por rua (bom para cruzar com a base de clientes) ------
    ws2 = wb.create_sheet("Por rua")
    cab2 = ["Data", "Cidade", "Bairro", "Rua / numeração", "Início", "Fim", "Tipo", "Documento CPFL"]
    ws2.append(cab2)
    for c in ws2[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = hdr_fill
    for l in linhas:
        for rua in l["ruas"] or [""]:
            ws2.append([l["data"], l["cidade"], l["bairro"], rua,
                        l["inicio"].strftime("%H:%M"), l["fim"].strftime("%H:%M"),
                        l["tipo"], l["documento"]])
            ws2.cell(ws2.max_row, 1).number_format = "DD/MM/YYYY"
    for i, w in enumerate([12, 16, 30, 50, 8, 8, 16, 16], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"
    if ws2.max_row > 1:
        ws2.auto_filter.ref = f"A1:H{ws2.max_row}"

    # ---- Aba 3: Totais por cidade --------------------------------------------
    ws3 = wb.create_sheet("Totais")
    ws3.append(["Cidade", "Dias com manutenção", "Bairros afetados (únicos)", "Janelas de desligamento"])
    for c in ws3[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = hdr_fill
    for cidade in CIDADES:
        ls = [l for l in linhas if l["cidade"] == cidade]
        ws3.append([cidade, len({l["data"] for l in ls}), len({l["bairro"] for l in ls}),
                    len({(l["documento"], l["inicio"]) for l in ls})])
    for i, w in enumerate([18, 22, 26, 24], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    wb.save(caminho)


def gerar_html(linhas: list[dict], inicio: date, fim: date) -> str:
    """HTML do relatório, com as ruas recolhidas em cada bairro."""
    e = html.escape
    grupos: dict = defaultdict(lambda: defaultdict(list))
    for l in linhas:
        grupos[l["data"]][l["cidade"]].append(l)

    partes = [f"""<!DOCTYPE html><html lang="pt-br"><head><meta charset="utf-8">
<title>CPFL - Desligamentos programados</title>
<style>
body{{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222;background:#f6f7f9}}
h1{{margin:0 0 4px;font-size:22px}} .sub{{color:#666;margin-bottom:20px}}
.dia{{background:#fff;border-radius:8px;box-shadow:0 1px 3px #0002;margin-bottom:18px;padding:12px 18px}}
.dia h2{{margin:4px 0 8px;font-size:18px;color:#1F4E78}}
h3{{margin:12px 0 6px;font-size:15px}}
table{{border-collapse:collapse;width:100%;font-size:13px}}
th,td{{border-bottom:1px solid #e3e3e3;padding:6px 8px;text-align:left;vertical-align:top}}
th{{background:#eef2f7}}
.tag{{padding:2px 8px;border-radius:10px;font-size:12px;white-space:nowrap}}
.p{{background:#FFF2CC}} .d{{background:#F8CBAD}}
details summary{{cursor:pointer;color:#1F4E78}}
.vazio{{color:#888;font-style:italic}}
</style></head><body>
<h1>CPFL – Desligamentos programados</h1>
<div class="sub">{e(periodo_txt(inicio, fim))} · Cidades: {e(", ".join(CIDADES))} ·
gerado em {datetime.now():%d/%m/%Y %H:%M} · fonte: spir.cpfl.com.br</div>"""]

    if not linhas:
        partes.append('<p class="vazio">Nenhum desligamento programado no período.</p>')

    for d in sorted(grupos):
        partes.append(f'<div class="dia"><h2>{d:%d/%m/%Y} ({DIAS_SEMANA[d.weekday()]})</h2>')
        for cidade in sorted(grupos[d]):
            partes.append(f"<h3>{e(cidade)}</h3><table><tr><th>Bairro</th><th>Horário</th>"
                          "<th>Tipo</th><th>Motivo</th><th>Documento</th><th>Ruas</th></tr>")
            for l in sorted(grupos[d][cidade], key=lambda x: (x["bairro"], x["inicio"])):
                cls = "p" if l["tipo"].startswith("Pisca") else "d"
                ruas = "<br>".join(e(r) for r in l["ruas"])
                ruas_td = f"<details><summary>{len(l['ruas'])} rua(s)</summary>{ruas}</details>"
                partes.append(
                    f"<tr><td><b>{e(l['bairro'])}</b></td>"
                    f"<td>{l['inicio']:%H:%M}–{l['fim']:%H:%M}</td>"
                    f'<td><span class="tag {cls}">{e(l["tipo"])}</span></td>'
                    f"<td>{e(l['motivo'])}</td><td>{e(l['documento'])}</td>"
                    f"<td>{ruas_td}</td></tr>")
            partes.append("</table>")
        partes.append("</div>")
    partes.append("</body></html>")
    return "\n".join(partes)


def main() -> int:
    ap = argparse.ArgumentParser(description="Desligamentos programados CPFL")
    ap.add_argument("--dias", type=int, default=1,
                    help="quantos dias consultar a partir de amanhã (padrão 1 = só amanhã)")
    ap.add_argument("--mapa", action="store_true",
                    help="gera também o mapa das áreas afetadas (KMZ + prévia HTML)")
    ap.add_argument("--abrir", action="store_true",
                    help="abre o relatório no navegador ao terminar")
    args = ap.parse_args()

    # Rodando em segundo plano (pythonw / Agendador de Tarefas): grava a saída num log
    if sys.stdout is None:
        os.makedirs(PASTA_SAIDA, exist_ok=True)
        log = open(os.path.join(PASTA_SAIDA, "execucoes.log"), "a", encoding="utf-8")
        sys.stdout = sys.stderr = log
        print(f"\n===== {datetime.now():%d/%m/%Y %H:%M} =====")

    inicio = date.today() + timedelta(days=1)          # começa amanhã
    fim = inicio + timedelta(days=max(args.dias, 1) - 1)
    print(f"Consultando CPFL: {periodo_txt(inicio, fim)}...")

    linhas = []
    for cidade, idm in CIDADES.items():
        print(f" - {cidade} (id {idm})", end="", flush=True)
        try:
            ls = achatar(cidade, consultar(idm, inicio, fim))
        except Exception as ex:  # noqa: BLE001
            print(f"  ERRO: {ex}")
            continue
        print(f": {len({(l['documento'], l['inicio']) for l in ls})} janela(s), "
              f"{len({l['bairro'] for l in ls})} bairro(s)")
        linhas.extend(ls)

    linhas.sort(key=lambda l: (l["data"], l["cidade"], l["bairro"], l["inicio"]))

    os.makedirs(PASTA_SAIDA, exist_ok=True)
    base = os.path.join(PASTA_SAIDA, f"desligamentos_cpfl_{inicio:%Y-%m-%d}")
    gerar_excel(linhas, base + ".xlsx", inicio, fim)
    with open(base + ".html", "w", encoding="utf-8") as f:
        f.write(gerar_html(linhas, inicio, fim))
    if args.mapa:
        from mapa_desligamentos import gerar_mapa
        print("Gerando mapa das áreas afetadas...")
        try:
            kmz, previa = gerar_mapa(linhas, base, f"CPFL - Desligamentos {periodo_txt(inicio, fim)}", PASTA_SAIDA)
            print(f"  {kmz}\n  {previa}")
        except Exception as ex:  # noqa: BLE001  o mapa nunca impede o relatório
            print(f"ERRO ao gerar o mapa: {ex}")

    print(f"\nRelatórios gerados:\n  {base}.xlsx\n  {base}.html")
    if args.abrir:
        webbrowser.open(Path(base + ".html").as_uri())
    return 0


if __name__ == "__main__":
    sys.exit(main())
