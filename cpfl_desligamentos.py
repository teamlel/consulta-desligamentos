"""
Consulta os desligamentos programados (manutenções) da CPFL para as cidades atendidas
e gera um relatório em Excel e HTML, organizado por Data / Cidade / Bairro.

Fonte: API pública do portal CPFL "Consulta de Desligamento Programado"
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
from collections import defaultdict
from datetime import date, datetime, timedelta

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


def gerar_html(linhas: list[dict], inicio: date, fim: date, para_email: bool = False) -> str:
    """HTML do relatório. Para e-mail, as ruas viram só a contagem (a lista completa vai no Excel)."""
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
                if para_email:
                    ruas_td = f"{len(l['ruas'])}"
                else:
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
    if para_email:
        partes.append('<p class="sub">A lista completa de ruas está no Excel em anexo.</p>')
    partes.append("</body></html>")
    return "\n".join(partes)


# --------------------------------------------------------------------------- e-mail
CONFIG_EMAIL = os.path.join(os.path.dirname(os.path.abspath(__file__)), "email_config.json")


def ler_senha_windows(alvo: str) -> str:
    """Lê a senha guardada no Gerenciador de Credenciais do Windows (cmdkey /generic:<alvo>)."""
    import ctypes
    from ctypes import wintypes

    class CREDENTIAL(ctypes.Structure):
        _fields_ = [("Flags", wintypes.DWORD), ("Type", wintypes.DWORD),
                    ("TargetName", wintypes.LPWSTR), ("Comment", wintypes.LPWSTR),
                    ("LastWritten", wintypes.FILETIME), ("CredentialBlobSize", wintypes.DWORD),
                    ("CredentialBlob", ctypes.POINTER(ctypes.c_char)), ("Persist", wintypes.DWORD),
                    ("AttributeCount", wintypes.DWORD), ("Attributes", ctypes.c_void_p),
                    ("TargetAlias", wintypes.LPWSTR), ("UserName", wintypes.LPWSTR)]

    advapi = ctypes.WinDLL("advapi32", use_last_error=True)
    pcred = ctypes.POINTER(CREDENTIAL)()
    if not advapi.CredReadW(alvo, 1, 0, ctypes.byref(pcred)):  # 1 = CRED_TYPE_GENERIC
        raise RuntimeError(f"Credencial '{alvo}' não encontrada no Gerenciador de Credenciais do Windows. "
                           f"Cadastre com: cmdkey /generic:{alvo} /user:SEU_EMAIL /pass")
    try:
        c = pcred.contents
        return ctypes.string_at(c.CredentialBlob, c.CredentialBlobSize).decode("utf-16-le")
    finally:
        advapi.CredFree(pcred)


def assunto_email(linhas: list[dict], inicio: date, fim: date) -> str:
    n_cid = len({l["cidade"] for l in linhas})
    n_bai = len({(l["cidade"], l["bairro"]) for l in linhas})
    if not linhas:
        return f"CPFL - Nenhum desligamento programado {periodo_txt(inicio, fim, True)}"
    return (f"CPFL - Desligamentos programados {periodo_txt(inicio, fim, True)} "
            f"({n_bai} bairro(s) em {n_cid} cidade(s))")


def corpo_texto(linhas: list[dict], inicio: date, fim: date, limite_url: int = 7000) -> str:
    """Corpo do e-mail em texto simples (vai direto no link do Gmail): bairro, horários,
    tipo de serviço e ruas. O link do Gmail tem limite de tamanho: se não couber tudo,
    os últimos bairros saem sem as ruas e, em último caso, a lista é cortada (tudo está no Excel)."""
    def tam(linhas_txt):  # tamanho que o texto ocupa dentro do link
        return len(urllib.parse.quote_plus("\n".join(linhas_txt)))

    rodape = ["", "Lista completa também no Excel em anexo.", "Fonte: CPFL (spir.cpfl.com.br)"]
    out = ["Bom dia,", "",
           f"Segue a relação de desligamentos programados da CPFL para {periodo_txt(inicio, fim)}:", ""]
    if not linhas:
        out.append("Nenhum desligamento programado nas cidades atendidas.")
    grupos: dict = defaultdict(lambda: defaultdict(list))
    for l in linhas:
        grupos[(l["data"], l["cidade"])][l["bairro"]].append(l)
    cortado = sem_ruas = False
    for (d, cidade) in sorted(grupos):
        if cortado:
            break
        cab = cidade.upper() if inicio == fim else f"{cidade.upper()} - {d:%d/%m} ({DIAS_SEMANA[d.weekday()]})"
        if out[-1] != "":
            out.append("")
        out.append(cab)
        for bairro in sorted(grupos[(d, cidade)]):
            janelas = sorted({(x["inicio"], x["fim"], x["tipo"], x["motivo"])
                              for x in grupos[(d, cidade)][bairro]})
            servico = lambda m: f" ({m})" if m else ""  # noqa: E731  tipo de serviço: Obra, Manutenção...
            desl = [f"{a:%H:%M} às {b:%H:%M}{servico(m)}" for a, b, t, m in janelas if not t.startswith("Pisca")]
            pisca = [f"{a:%H:%M}{servico(m)}" for a, b, t, m in janelas if t.startswith("Pisca")]
            partes = []
            if desl:
                partes.append("desligamento " + ", ".join(desl))
            if pisca:
                partes.append("pisca (< 3 min) às " + ", ".join(pisca))
            linha = f"  • {bairro.title()}: {'; '.join(partes)}"
            ruas = sorted({r for x in grupos[(d, cidade)][bairro] for r in x["ruas"]})
            bloco = [linha] + [f"      - {r}" for r in ruas]
            if tam(out + bloco + rodape) <= limite_url:
                out += bloco
            elif tam(out + [linha + " (ruas no Excel)"] + rodape) <= limite_url:
                out.append(linha + " (ruas no Excel)")
                sem_ruas = True
            else:
                out += ["", "(... a lista continua no Excel em anexo)"]
                cortado = True
                break
    if sem_ruas and not cortado:
        rodape[1] = "Alguns bairros saíram sem as ruas por falta de espaço: veja o Excel em anexo."
    return "\n".join(out + rodape)


def gerar_pagina_envio_manual(linhas: list[dict], inicio: date, fim: date,
                              anexos: list[str], destinatarios: list[str], conta: str = "") -> str:
    """Página com o e-mail pronto: botões para copiar assunto/corpo e abrir o Gmail já preenchido.
    `conta` escolhe qual Gmail abrir quando há várias contas logadas no navegador."""
    e = html.escape
    assunto = assunto_email(linhas, inicio, fim)
    # vários arquivos: entre aspas e separados por espaço, como o campo "Nome" do Windows aceita
    anexo = anexos[0] if len(anexos) == 1 else " ".join(f'"{a}"' for a in anexos)
    nomes = " + ".join("Excel" if a.endswith(".xlsx") else "mapa KMZ" if a.endswith(".kmz") else
                       os.path.basename(a) for a in anexos)
    params = {"view": "cm", "fs": "1", "to": ",".join(destinatarios), "su": assunto,
              "body": corpo_texto(linhas, inicio, fim)}
    if conta:
        params = {"authuser": conta, **params}
    gmail = "https://mail.google.com/mail/?" + urllib.parse.urlencode(params)
    aviso_conta = (f"Será aberto na conta: <b>{e(conta)}</b><br>" if conta else
                   "⚠ Conta do Gmail não definida (campo \"remetente\" do email_config.json): "
                   "o Gmail vai abrir na conta padrão do navegador.<br>")
    barra = f"""<div id="barra" style="position:sticky;top:0;z-index:9;background:#1F4E78;color:#fff;
padding:14px 18px;border-radius:8px;margin-bottom:18px;font-size:14px;box-shadow:0 2px 6px #0003">
<div style="font-size:16px;font-weight:bold;margin-bottom:8px">Enviar este relatório por e-mail</div>
<ol style="margin:0 0 10px 18px;padding:0;line-height:1.8">
<li><button onclick="abrirGmail()">1. Abrir o Gmail</button> já com destinatário, assunto e
  texto do e-mail preenchidos</li>
<li><button onclick="copiar('anexo')">2. Copiar o caminho dos anexos ({e(nomes)})</button> → no Gmail clique no clipe
  📎, cole o caminho no campo "Nome" da janela e aperte Enter</li>
<li>Clique em <b>Enviar</b> no Gmail.</li></ol>
<div style="font-size:12px;opacity:.85;margin-bottom:6px">Prefere o relatório com tabelas coloridas?
  <button onclick="copiarCorpo()">Copiar tabelas</button> e cole no lugar do texto (Ctrl+V).</div>
<div style="font-size:12px;opacity:.85">{aviso_conta}Para: {e(", ".join(destinatarios)) or "(preencher no Gmail)"}<br>Assunto: <span id="assunto">{e(assunto)}</span><br>
Anexos: <span id="anexo">{e(anexo)}</span></div>
<div id="aviso" style="margin-top:8px;font-weight:bold;color:#FFE699"></div></div>
<div id="conteudo">"""
    script = f"""</div><script>
function avisar(t){{var a=document.getElementById('aviso');a.textContent=t;setTimeout(function(){{a.textContent=''}},4000)}}
function abrirGmail(){{window.open({json.dumps(gmail)},'_blank')}}
function copiar(id){{navigator.clipboard.writeText(document.getElementById(id).textContent)
 .then(function(){{avisar('Copiado!')}},function(){{avisar('Não consegui copiar: selecione o texto e use Ctrl+C')}})}}
function copiarCorpo(){{var r=document.createRange();r.selectNodeContents(document.getElementById('conteudo'));
 var s=window.getSelection();s.removeAllRanges();s.addRange(r);
 var ok=false;try{{ok=document.execCommand('copy')}}catch(x){{}}s.removeAllRanges();
 avisar(ok?'Relatório copiado! Agora cole no corpo do e-mail (Ctrl+V).':'Não consegui copiar: selecione o relatório e use Ctrl+C')}}
</script>"""
    pagina = gerar_html(linhas, inicio, fim, para_email=True)
    pagina = pagina.replace("<body>", "<body>" + barra, 1)
    return pagina.replace("</body>", script + "</body>", 1)


TIPOS_ANEXO = {".xlsx": ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
               ".kmz": ("application", "vnd.google-earth.kmz")}


def montar_email(cfg: dict, linhas: list[dict], inicio: date, fim: date, anexos: list[str]):
    from email.message import EmailMessage

    msg = EmailMessage()
    msg["Subject"] = assunto_email(linhas, inicio, fim)
    msg["From"] = cfg.get("remetente") or cfg["usuario"]
    msg["To"] = ", ".join(cfg["destinatarios"])
    if cfg.get("copia"):
        msg["Cc"] = ", ".join(cfg["copia"])
    msg.set_content("Relatório de desligamentos programados da CPFL. "
                    "Abra este e-mail em modo HTML ou veja o Excel em anexo.")
    msg.add_alternative(gerar_html(linhas, inicio, fim, para_email=True), subtype="html")
    for anexo in anexos:
        maintype, subtype = TIPOS_ANEXO.get(os.path.splitext(anexo)[1].lower(),
                                            ("application", "octet-stream"))
        with open(anexo, "rb") as f:
            msg.add_attachment(f.read(), maintype=maintype, subtype=subtype,
                               filename=os.path.basename(anexo))
    return msg


def enviar_email(cfg: dict, msg) -> None:
    import smtplib
    import ssl

    senha = ler_senha_windows(cfg.get("credencial_windows", "CPFL-SMTP"))
    seg = cfg.get("seguranca", "starttls").lower()
    ctx = ssl.create_default_context()
    if seg == "ssl":
        smtp = smtplib.SMTP_SSL(cfg["servidor"], int(cfg["porta"]), context=ctx, timeout=60)
    else:
        smtp = smtplib.SMTP(cfg["servidor"], int(cfg["porta"]), timeout=60)
        if seg == "starttls":
            smtp.starttls(context=ctx)
    with smtp:
        smtp.login(cfg["usuario"], senha)
        smtp.send_message(msg)


def main() -> int:
    ap = argparse.ArgumentParser(description="Desligamentos programados CPFL")
    ap.add_argument("--dias", type=int, default=1,
                    help="quantos dias consultar a partir de amanhã (padrão 1 = só amanhã)")
    ap.add_argument("--sem-email", action="store_true", help="não envia e-mail nesta execução")
    ap.add_argument("--previa-email", action="store_true",
                    help="monta o e-mail e salva como .eml para conferir, sem enviar")
    ap.add_argument("--mapa", action="store_true",
                    help="gera também o mapa das áreas afetadas (KMZ + prévia HTML)")
    ap.add_argument("--abrir", action="store_true",
                    help="abre no navegador a página pronta para enviar o e-mail manualmente")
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
    anexos = [base + ".xlsx"]
    if args.mapa:
        from mapa_desligamentos import gerar_mapa
        print("Gerando mapa das áreas afetadas...")
        try:
            kmz, previa = gerar_mapa(linhas, base, f"CPFL - Desligamentos {periodo_txt(inicio, fim)}", PASTA_SAIDA)
            anexos.append(kmz)
            print(f"  {kmz}\n  {previa}")
        except Exception as ex:  # noqa: BLE001  o mapa nunca impede o relatório
            print(f"ERRO ao gerar o mapa: {ex}")

    cfg = {}
    if os.path.exists(CONFIG_EMAIL):
        with open(CONFIG_EMAIL, encoding="utf-8-sig") as f:  # aceita arquivo salvo com BOM
            texto = f.read()
        try:
            # tolera vírgula sobrando antes de ] ou } (erro comum ao editar à mão)
            import re
            cfg = json.loads(re.sub(r",(\s*[\]}])", r"\1", texto))
        except json.JSONDecodeError as ex:
            print(f"ERRO no email_config.json (linha {ex.lineno}): {ex.msg}. Usando sem configuração.")
            cfg = {}

    # ---- página para envio manual (sempre gerada)
    destinatarios = [d for d in cfg.get("destinatarios", []) if "suaempresa" not in d]
    with open(base + "_enviar_email.html", "w", encoding="utf-8") as f:
        conta = cfg.get("remetente") or cfg.get("usuario") or ""
        conta = "" if "suaempresa" in conta else conta
        f.write(gerar_pagina_envio_manual(linhas, inicio, fim, anexos, destinatarios, conta))
    print(f"\nRelatórios gerados:\n  {base}.xlsx\n  {base}.html\n"
          f"  {base}_enviar_email.html   <- abra este para enviar o e-mail manualmente")
    if args.abrir:
        os.startfile(base + "_enviar_email.html")

    # ---- envio automático (só se email_config.json estiver com "ativo": true)
    if args.sem_email or not cfg:
        return 0
    if not cfg.get("ativo"):
        print('E-mail desativado ("ativo": false em email_config.json).')
        return 0
    if not linhas and not cfg.get("enviar_mesmo_sem_desligamentos", False):
        print("Nenhum desligamento no período: e-mail não enviado.")
        return 0
    try:
        msg = montar_email(cfg, linhas, inicio, fim, anexos)
        if args.previa_email:
            caminho = base + "_previa_email.eml"
            with open(caminho, "wb") as f:
                f.write(bytes(msg))
            print(f"Prévia do e-mail salva (não enviada): {caminho}")
            return 0
        enviar_email(cfg, msg)
        print(f"E-mail enviado para: {', '.join(cfg['destinatarios'])}")
    except Exception as ex:  # noqa: BLE001
        print(f"ERRO ao enviar e-mail: {ex}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
