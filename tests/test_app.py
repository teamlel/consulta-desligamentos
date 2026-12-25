import os
import sys
import unittest
from datetime import date
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import app  # noqa: E402

DIA = date(2026, 12, 9)


class Busca(unittest.TestCase):
    def test_falha_de_uma_cidade_nao_derruba_as_outras(self):
        def consultar(id_municipio, *_args, **_kwargs):
            if id_municipio == app.CIDADES["Sorocaba"]:
                raise OSError("sem resposta")
            return []

        with mock.patch.object(app, "consultar", consultar):
            self.assertEqual(app.buscar_tudo(DIA, DIA), ([], ["Sorocaba"]))

    def test_status_avisa_cidade_sem_resposta(self):
        self.assertIn("sem resposta para Sorocaba", app.texto_status([], ["Sorocaba"], "amanhã"))

    def test_status_quando_tudo_falha(self):
        self.assertIn("Não foi possível", app.texto_status([], list(app.CIDADES), "amanhã"))


if __name__ == "__main__":
    unittest.main()
