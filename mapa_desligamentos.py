"""
Desenha as ruas e áreas afetadas pelos desligamentos da CPFL num mapa (KMZ + prévia HTML).

As ruas são localizadas no OpenStreetMap (Nominatim). O serviço gratuito permite 1 busca por
segundo, então as respostas ficam guardadas em relatorios/cache_ruas.json e não são buscadas de novo.

Limitações: desenha a rua inteira (o mapa aberto não tem a posição de cada número) e algumas ruas
(estradas rurais, loteamentos novos, nomes genéricos) não são encontradas; elas vão listadas no mapa.
"""

import html
import json
import math
import os
import re
import time
import unicodedata
import urllib.parse
import urllib.request
import zipfile
from collections import defaultdict

NOMINATIM = "https://nominatim.openstreetmap.org/search"
USER_AGENT = "cpfl-desligamentos-script/1.0"

PREFIXOS = {
    "R": "Rua", "AV": "Avenida", "EST MUN": "Estrada Municipal", "EST": "Estrada", "TR": "Travessa",
    "AL": "Alameda", "PCA": "Praça", "PC": "Praça", "ROD": "Rodovia", "VL": "Viela", "VIA": "Via",
    "LGO": "Largo", "PQ": "Parque", "BC": "Beco",
}
TITULOS = {"PROF": "Professor", "PROFA": "Professora", "PRFA": "Professora", "DR": "Doutor",
           "DRA": "Doutora", "STA": "Santa", "STO": "Santo", "ENG": "Engenheiro", "CEL": "Coronel",
           "GAL": "General", "MAL": "Marechal", "PE": "Padre", "VER": "Vereador", "CAP": "Capitão",
           "TEN": "Tenente", "SGT": "Sargento", "DEP": "Deputado", "PRES": "Presidente",
           "AP": "Aparecida", "N SRA": "Nossa Senhora"}
NUMERAIS = {"UM", "DOIS", "TRES", "QUATRO", "CINCO", "SEIS", "SETE", "OITO", "NOVE", "DEZ", "ONZE",
            "DOZE", "TREZE", "QUATORZE", "QUINZE", "DEZESSEIS", "DEZESSETE", "DEZOITO", "DEZENOVE",
            "VINTE", "A", "B", "C", "D", "E", "F", "PROJETADA"}


def sem_acento(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn").upper()


def nome_rua(cpfl: str) -> tuple[str, bool]:
    """'R PROF JOSE LUIZ 1 ao 25' -> ('Rua Professor Jose Luiz', generica?)."""
    s = re.sub(r"\s+\(SEM N.*\)$", "", cpfl.strip(), flags=re.I)
    s = re.sub(r"\s+\d+[A-Z]?(\s+ao\s+\d+[A-Z]?)?$", "", s, flags=re.I).strip()
    palavras = s.split()
    prefixo = ""
    for p in sorted(PREFIXOS, key=len, reverse=True):
        n = len(p.split())
        if " ".join(palavras[:n]).upper() == p:
            prefixo, palavras = PREFIXOS[p], palavras[n:]
            break
    resto = " ".join(palavras)
    for abrev, completo in sorted(TITULOS.items(), key=lambda x: -len(x[0])):
        resto = re.sub(rf"\b{abrev}\b", completo, resto, flags=re.I)
    generica = all(w.upper() in NUMERAIS for w in palavras) if palavras else True
    return f"{prefixo} {resto.title()}".strip(), generica


def _bairro_chave(b: str) -> str:
    b = sem_acento(b)
    b = re.sub(r"^(JD|JARDIM|VL|VILA|PQ|PARQUE|RES|RESIDENCIAL|CPO|LOT|LOTEAMENTO|COND|DT|CJ|CH|"
               r"CHACARA|SITIO|FAZ|BAIRRO|DO|DA|DE)\s+", "", b)
    return b.split()[0] if b else ""


class Geocodificador:
    def __init__(self, caminho_cache: str):
        self.caminho = caminho_cache
        self.cache = {}
        if os.path.exists(caminho_cache):
            with open(caminho_cache, encoding="utf-8") as f:
                self.cache = json.load(f)
        self._ultima = 0.0

    def salvar(self):
        with open(self.caminho, "w", encoding="utf-8") as f:
            json.dump(self.cache, f, ensure_ascii=False)

    def buscar(self, rua: str, cidade: str) -> list:
        """Busca estruturada; se não achar, tenta busca livre e sem 'de/da/do'."""
        res = self._buscar(rua, cidade, livre=False)
        if not res:
            res = self._buscar(rua, cidade, livre=True)
        sem_prep = re.sub(r"\s+(De|Da|Do|Dos|Das)\s+", " ", rua)
        if not res and sem_prep != rua:
            res = self._buscar(sem_prep, cidade, livre=True)
        return res

    def _buscar(self, rua: str, cidade: str, livre: bool) -> list:
        chave = f"{cidade}|{rua}" + ("|livre" if livre else "")
        if chave in self.cache:
            return self.cache[chave]
        espera = 1.1 - (time.time() - self._ultima)
        if espera > 0:
            time.sleep(espera)
        consulta = ({"q": f"{rua}, {cidade}, São Paulo, Brasil"} if livre else
                    {"street": rua, "city": cidade, "state": "São Paulo", "country": "Brasil"})
        url = NOMINATIM + "?" + urllib.parse.urlencode({
            **consulta, "format": "jsonv2", "polygon_geojson": 1, "limit": 8})
        try:
            req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            dados = json.loads(urllib.request.urlopen(req, timeout=60).read())
        except Exception as ex:  # noqa: BLE001  falha de rede: não guarda no cache
            print(f"   mapa: falha ao buscar '{rua}' ({ex})")
            self._ultima = time.time()
            return []
        self._ultima = time.time()
        res = []
        for x in dados:
            g = x.get("geojson") or {}
            if g.get("type") == "LineString":
                linhas = [g["coordinates"]]
            elif g.get("type") == "MultiLineString":
                linhas = g["coordinates"]
            else:
                continue
            if sem_acento(cidade) not in sem_acento(x.get("display_name", "")):
                continue
            res.append({"nome": x.get("display_name", ""), "linhas": linhas})
        self.cache[chave] = res
        return res


def localizar(geo: Geocodificador, rua_cpfl: str, cidade: str, bairro: str):
    """Devolve lista de linhas [(lon,lat),...] ou None se não achou / ambíguo."""
    nome, generica = nome_rua(rua_cpfl)
    res = geo.buscar(nome, cidade)
    if not res:
        return None, "não encontrada no mapa"
    chave_b = _bairro_chave(bairro)
    no_bairro = [r for r in res if chave_b and chave_b in sem_acento(r["nome"])]
    if no_bairro:
        res = no_bairro
    elif generica or len({r["nome"] for r in res}) > 2:
        return None, "nome repetido em vários bairros"
    return [l for r in res for l in r["linhas"]], ""


def _casco(pontos):
    """Casco convexo (monotone chain)."""
    pts = sorted(set(pontos))
    if len(pts) < 3:
        return pts

    def cruz(o, a, b):
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])
    inf, sup = [], []
    for p in pts:
        while len(inf) >= 2 and cruz(inf[-2], inf[-1], p) <= 0:
            inf.pop()
        inf.append(p)
    for p in reversed(pts):
        while len(sup) >= 2 and cruz(sup[-2], sup[-1], p) <= 0:
            sup.pop()
        sup.append(p)
    return inf[:-1] + sup[:-1]


def area_em_volta(linhas, margem_m=60):
    """Contorno em volta das ruas, com uma margem de ~60 m."""
    pts = []
    for l in linhas:
        for lon, lat in l:
            dlat = margem_m / 111_320
            dlon = margem_m / (111_320 * math.cos(math.radians(lat)))
            for k in range(8):
                a = k * math.pi / 4
                pts.append((lon + dlon * math.cos(a), lat + dlat * math.sin(a)))
    h = _casco(pts)
    return h + h[:1] if h else []


def montar_feicoes(linhas_relatorio: list[dict], geo: Geocodificador) -> tuple[list, list]:
    """Agrupa por (data, cidade, bairro) e localiza as ruas. Retorna (grupos, nao_localizadas)."""
    grupos = defaultdict(list)
    for l in linhas_relatorio:
        grupos[(l["data"], l["cidade"], l["bairro"])].append(l)
    saida, faltando = [], []
    total = sum(len({r for x in g for r in x["ruas"]}) for g in grupos.values())
    feitas = 0
    for (d, cidade, bairro), itens in sorted(grupos.items()):
        janelas = sorted({(x["inicio"], x["fim"], x["tipo"], x["motivo"], x["documento"]) for x in itens})
        so_pisca = all(j[2].startswith("Pisca") for j in janelas)
        ruas_geo, todas = [], []
        for rua in sorted({r for x in itens for r in x["ruas"]}):
            feitas += 1
            linhas, motivo = localizar(geo, rua, cidade, bairro)
            if linhas:
                ruas_geo.append((rua, linhas))
            else:
                faltando.append((d, cidade, bairro, rua, motivo))
            todas.append(rua)
            if feitas % 20 == 0:
                print(f"   mapa: {feitas}/{total} ruas")
                geo.salvar()
        saida.append({"data": d, "cidade": cidade, "bairro": bairro, "janelas": janelas,
                      "so_pisca": so_pisca, "ruas_geo": ruas_geo, "ruas": todas})
    geo.salvar()
    return saida, faltando


# --------------------------------------------------------------------------- KML / KMZ
def _desc(g) -> str:
    e = html.escape
    jan = "<br>".join(f"{a:%H:%M}–{b:%H:%M} · {e(t)} · {e(m)} · {e(doc)}" for a, b, t, m, doc in g["janelas"])
    return (f"<b>{e(g['cidade'])} – {e(g['bairro'])}</b><br>{g['data']:%d/%m/%Y}<br><br>{jan}"
            f"<br><br><b>Ruas ({len(g['ruas'])}):</b><br>" + "<br>".join(e(r) for r in g["ruas"]))


def gerar_kmz(grupos: list, faltando: list, caminho: str, titulo: str) -> None:
    e = html.escape
    k = ['<?xml version="1.0" encoding="UTF-8"?>',
         '<kml xmlns="http://www.opengis.net/kml/2.2"><Document>',
         f"<name>{e(titulo)}</name>",
         # cores KML são aabbggrr
         '<Style id="desl"><LineStyle><color>ff1c1ce0</color><width>4</width></LineStyle>'
         '<PolyStyle><color>401c1ce0</color></PolyStyle></Style>',
         '<Style id="pisca"><LineStyle><color>ff00c8ff</color><width>3</width></LineStyle>'
         '<PolyStyle><color>4000c8ff</color></PolyStyle></Style>']
    por_cidade = defaultdict(list)
    for g in grupos:
        por_cidade[g["cidade"]].append(g)
    for cidade in sorted(por_cidade):
        k.append(f"<Folder><name>{e(cidade)}</name>")
        for g in por_cidade[cidade]:
            if not g["ruas_geo"]:
                continue
            est = "pisca" if g["so_pisca"] else "desl"
            todas_linhas = [l for _, ls in g["ruas_geo"] for l in ls]
            nome = f"{g['bairro'].title()} ({g['data']:%d/%m})"
            k.append(f"<Folder><name>{e(nome)}</name>")
            area = area_em_volta(todas_linhas)
            if area:
                coords = " ".join(f"{lon:.6f},{lat:.6f}" for lon, lat in area)
                k.append(f"<Placemark><name>Área – {e(nome)}</name><styleUrl>#{est}</styleUrl>"
                         f"<description><![CDATA[{_desc(g)}]]></description>"
                         f"<Polygon><outerBoundaryIs><LinearRing><coordinates>{coords}</coordinates>"
                         f"</LinearRing></outerBoundaryIs></Polygon></Placemark>")
            for rua, ls in g["ruas_geo"]:
                geoms = "".join("<LineString><coordinates>" +
                                " ".join(f"{lon:.6f},{lat:.6f}" for lon, lat in l) +
                                "</coordinates></LineString>" for l in ls)
                k.append(f"<Placemark><name>{e(rua)}</name><styleUrl>#{est}</styleUrl>"
                         f"<description><![CDATA[{_desc(g)}]]></description>"
                         f"<MultiGeometry>{geoms}</MultiGeometry></Placemark>")
            k.append("</Folder>")
        k.append("</Folder>")
    if faltando:
        lista = "<br>".join(f"{d:%d/%m} · {e(c)} · {e(b)} · {e(r)} ({e(m)})" for d, c, b, r, m in faltando)
        k.append(f"<Folder><name>Ruas não localizadas ({len(faltando)})</name><description><![CDATA["
                 f"Estas ruas não puderam ser desenhadas:<br>{lista}]]></description></Folder>")
    k.append("</Document></kml>")
    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("doc.kml", "\n".join(k))


# --------------------------------------------------------------------------- prévia HTML
def gerar_previa_html(grupos: list, faltando: list, caminho: str, titulo: str) -> None:
    feats = []
    for g in grupos:
        if not g["ruas_geo"]:
            continue
        cor = "#f5b800" if g["so_pisca"] else "#e01c1c"
        todas = [l for _, ls in g["ruas_geo"] for l in ls]
        props = {"cor": cor, "desc": _desc(g)}
        area = area_em_volta(todas)
        if area:
            feats.append({"type": "Feature", "properties": {**props, "area": True},
                          "geometry": {"type": "Polygon", "coordinates": [area]}})
        for rua, ls in g["ruas_geo"]:
            feats.append({"type": "Feature", "properties": {**props, "rua": rua},
                          "geometry": {"type": "MultiLineString", "coordinates": ls}})
    e = html.escape
    falt = "".join(f"<li>{d:%d/%m} · {e(c)} · {e(b)} · {e(r)} <i>({e(m)})</i></li>" for d, c, b, r, m in faltando)
    pagina = f"""<!DOCTYPE html><html lang="pt-br"><head><meta charset="utf-8"><title>{e(titulo)}</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>html,body{{margin:0;height:100%;font-family:Segoe UI,Arial,sans-serif}}
#mapa{{position:absolute;top:0;bottom:0;left:0;right:320px}}
#lado{{position:absolute;top:0;bottom:0;right:0;width:320px;overflow:auto;padding:12px;box-sizing:border-box;
background:#f6f7f9;font-size:13px}} h1{{font-size:16px;margin:0 0 8px}}
.leg span{{display:inline-block;width:14px;height:4px;margin-right:6px;vertical-align:middle}}</style></head>
<body><div id="mapa"></div><div id="lado"><h1>{e(titulo)}</h1>
<div class="leg"><span style="background:#e01c1c"></span>Desligamento<br>
<span style="background:#f5b800"></span>Somente pisca (&lt; 3 min)</div>
<p>Clique numa rua ou área para ver horários, tipo de serviço e ruas.</p>
<p><b>Não localizadas ({len(faltando)}):</b></p><ul style="padding-left:16px">{falt or "<li>nenhuma</li>"}</ul>
<p style="color:#888">Mapa aproximado montado a partir dos nomes de rua da CPFL (dados © OpenStreetMap).
A rua aparece inteira, mesmo quando só parte dela é afetada.</p></div>
<script>
var dados = {json.dumps({"type": "FeatureCollection", "features": feats}, ensure_ascii=False)};
var mapa = L.map('mapa');
L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png',
  {{maxZoom: 19, attribution: '© OpenStreetMap'}}).addTo(mapa);
var camada = L.geoJSON(dados, {{
  style: function(f) {{ return f.properties.area
      ? {{color: f.properties.cor, weight: 1, fillOpacity: 0.15, dashArray: '4'}}
      : {{color: f.properties.cor, weight: 5}}; }},
  onEachFeature: function(f, l) {{ l.bindPopup((f.properties.rua ? '<b>' + f.properties.rua + '</b><br><br>' : '')
      + f.properties.desc, {{maxHeight: 300}}); }}
}}).addTo(mapa);
if (dados.features.length) mapa.fitBounds(camada.getBounds(), {{padding: [20, 20]}});
else mapa.setView([-23.5, -47.6], 10);
</script></body></html>"""
    with open(caminho, "w", encoding="utf-8") as f:
        f.write(pagina)


def gerar_mapa(linhas_relatorio: list[dict], base: str, titulo: str, pasta_cache: str) -> tuple[str, str]:
    geo = Geocodificador(os.path.join(pasta_cache, "cache_ruas.json"))
    grupos, faltando = montar_feicoes(linhas_relatorio, geo)
    gerar_kmz(grupos, faltando, base + ".kmz", titulo)
    gerar_previa_html(grupos, faltando, base + "_mapa.html", titulo)
    achadas = sum(len(g["ruas_geo"]) for g in grupos)
    print(f"   mapa: {achadas} rua(s) desenhada(s), {len(faltando)} não localizada(s)")
    return base + ".kmz", base + "_mapa.html"
