"""Testes sem rede: usam uma resposta fictícia no mesmo formato da API da CPFL."""

import os
import sys
import tempfile
import unittest
import urllib.parse
import zipfile
import xml.etree.ElementTree as ET
from datetime import date

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import cpfl_desligamentos as cpfl  # noqa: E402
import mapa_desligamentos as mapa  # noqa: E402

DIA = date(2026, 12, 9)


def documento(numero, inicio, fim, bairros, pisca=None):
    return {
        "DescricaoDocumento": numero, "Estado": "Aguardando Execução",
        "NecessidadeDocumento": "Manutenção",
        "PeriodoExecucaoInicial": f"2026-12-09T{inicio}:00",
        "PeriodoExecucaoPeriodoFinal": f"2026-12-09T{fim}:00",
        "MensagemPisca": pisca,
        "Bairros": [{"NomeBairro": b, "Ruas": [{"NomeRua": r} for r in ruas]}
                    for b, ruas in bairros.items()],
    }


def resposta(*documentos):
    return [{"NomeMunicipio": "SOROCABA",
             "Datas": [{"Data": "2026-12-09T00:00:00", "Documentos": list(documentos)}]}]


DOC = documento("TES 1", "09:00", "12:30", {"JD TESTE": ["R DAS FLORES 10 ao 90", "AV CENTRAL 5"]})
PISCA = documento("TES 2", "04:00", "04:30", {"CENTRO": ["R UM 1"]}, pisca="Interrupção momentânea")


class GeocodificadorFalso:
    def __init__(self, respostas):
        self.respostas = respostas

    def buscar(self, rua, cidade):
        return self.respostas.get(rua, [])

    def salvar(self):
        pass


class Achatar(unittest.TestCase):
    def test_uma_linha_por_bairro_e_janela(self):
        linhas = cpfl.achatar("Sorocaba", resposta(DOC, PISCA))
        self.assertEqual([(l["bairro"], l["tipo"]) for l in linhas],
                         [("JD TESTE", "Desligamento"), ("CENTRO", "Pisca (< 3 min)")])

    def test_remove_duplicados(self):
        self.assertEqual(len(cpfl.achatar("Sorocaba", resposta(DOC, DOC))), 1)

    def test_resposta_vazia(self):
        self.assertEqual(cpfl.achatar("Sorocaba", []), [])


class CorpoDoEmail(unittest.TestCase):
    def test_traz_horario_servico_e_ruas(self):
        texto = cpfl.corpo_texto(cpfl.achatar("Sorocaba", resposta(DOC)), DIA, DIA)
        self.assertIn("desligamento 09:00 às 12:30 (Manutenção)", texto)
        self.assertIn("R DAS FLORES 10 ao 90", texto)

    def test_dia_sem_desligamentos(self):
        self.assertIn("Nenhum desligamento programado", cpfl.corpo_texto([], DIA, DIA))

    def test_lista_longa_respeita_limite_do_link(self):
        bairros = {f"BAIRRO {i}": [f"R NUMERO {j} DO BAIRRO {i}" for j in range(30)] for i in range(80)}
        linhas = cpfl.achatar("Sorocaba", resposta(documento("TES 3", "09:00", "12:00", bairros)))
        texto = cpfl.corpo_texto(linhas, DIA, DIA, limite_url=7000)
        # folga para o aviso de corte, acrescentado depois da última checagem
        self.assertLess(len(urllib.parse.quote_plus(texto)), 7200)
        self.assertIn("a lista continua no Excel", texto)


class Excel(unittest.TestCase):
    def test_abas_e_linhas(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho = os.path.join(pasta, "r.xlsx")
            cpfl.gerar_excel(cpfl.achatar("Sorocaba", resposta(DOC, PISCA)), caminho, DIA, DIA)
            wb = load_workbook(caminho)
            self.assertEqual(wb.sheetnames, ["Por bairro", "Por rua", "Totais"])
            self.assertEqual(wb["Por rua"].max_row, 1 + 3)  # cabeçalho + 3 ruas


class NomeDeRua(unittest.TestCase):
    def test_expande_abreviacoes_e_tira_numeracao(self):
        self.assertEqual(mapa.nome_rua("R PROF JOSE LUIZ 1 ao 25"), ("Rua Professor Jose Luiz", False))
        self.assertEqual(mapa.nome_rua("EST MUN DE BACAETAVA 620")[0], "Estrada Municipal De Bacaetava")

    def test_marca_nome_generico(self):
        self.assertTrue(mapa.nome_rua("R DEZESSEIS (SEM Nº)")[1])


class Mapa(unittest.TestCase):
    def test_nome_generico_fora_do_bairro_nao_e_desenhado(self):
        geo = GeocodificadorFalso({"Rua Doze": [{"nome": "Rua Doze, Outro Bairro", "linhas": [[[0, 0], [1, 1]]]}]})
        self.assertIsNone(mapa.localizar(geo, "R DOZE 5", "Sorocaba", "JD TESTE")[0])

    def test_kmz_valido_com_area_e_rua(self):
        geo = GeocodificadorFalso({"Rua Das Flores": [
            {"nome": "Rua das Flores, Jardim Teste, Sorocaba", "linhas": [[[-47.45, -23.50], [-47.44, -23.51]]]}]})
        grupos, faltando = mapa.montar_feicoes(cpfl.achatar("Sorocaba", resposta(DOC)), geo)
        self.assertEqual([f[3] for f in faltando], ["AV CENTRAL 5"])
        with tempfile.TemporaryDirectory() as pasta:
            caminho = os.path.join(pasta, "m.kmz")
            mapa.gerar_kmz(grupos, faltando, caminho, "Teste")
            with zipfile.ZipFile(caminho) as z:
                raiz = ET.fromstring(z.read("doc.kml"))
        ns = "{http://www.opengis.net/kml/2.2}"
        self.assertEqual(len(list(raiz.iter(ns + "Polygon"))), 1)
        self.assertEqual(len(list(raiz.iter(ns + "LineString"))), 1)


if __name__ == "__main__":
    unittest.main()
