# Consulta de desligamentos programados da CPFL

[![testes](https://github.com/teamlel/consulta-desligamentos/actions/workflows/testes.yml/badge.svg)](https://github.com/teamlel/consulta-desligamentos/actions/workflows/testes.yml)

Programa em Python que consulta os desligamentos de energia programados pela CPFL e gera um relatório em Excel, uma página HTML e um mapa KMZ das ruas afetadas.

![Mapa das ruas e áreas afetadas](docs/mapa.png)

## Baixar e usar (Windows)

**[Baixar o ConsultaDesligamentosCPFL.exe](https://github.com/teamlel/consulta-desligamentos/releases/latest/download/ConsultaDesligamentosCPFL.exe)**

Clique duas vezes e o programa consulta as cidades e mostra as manutenções programadas. Não precisa instalar nada. Dá para filtrar por cidade, ver as ruas afetadas e salvar em Excel.

![Programa com a lista de desligamentos](docs/app.png)

O arquivo não tem assinatura digital, então o Windows pode mostrar um aviso na primeira vez. Ele é gerado pelo [GitHub Actions](.github/workflows/release.yml) a partir deste código. Se preferir, rode `python app.py`.

## O problema

Para um provedor de internet, falta de energia programada significa equipamento fora do ar e cliente ligando. A CPFL publica esses avisos, mas a consulta no portal é manual e feita uma cidade por vez.

Este projeto faz a consulta sozinho e entrega o resultado organizado por data, cidade e bairro. As cidades configuradas são Capela do Alto, Sorocaba, Iperó e Boituva (SP).

## O que ele gera

| Saída | Conteúdo |
|---|---|
| **Excel** | Três abas: por bairro, por rua (para cruzar com outras bases) e totais por cidade |
| **HTML** | Relatório para leitura, com as ruas recolhidas em cada bairro |
| **Mapa KMZ** | Ruas e área aproximada de cada bairro, para Google Earth e similares, com prévia interativa em Leaflet |

<details>
<summary>Ver o relatório em HTML</summary>

![Relatório em HTML](docs/relatorio.png)

</details>

## Como funciona

```mermaid
flowchart LR
    B[Consulta à CPFL] --> C[Normalização dos dados]
    C --> P[Programa com janela]
    C --> D[Excel e HTML]
    C --> E[Busca das ruas no OpenStreetMap]
    E --> F[Mapa KMZ]
```

## Decisões técnicas

- **De Selenium para HTTP direto.** A primeira versão abria o Chrome e preenchia o formulário. Analisando o JavaScript da página, encontrei o endpoint JSON que ela usa. A versão atual consulta esse endpoint e dispensa navegador, driver e esperas fixas.
- **Uma única dependência.** Só o `openpyxl` é externo. Janela, requisições, KMZ e testes usam a biblioteca padrão.
- **Ruas com nome ambíguo não são desenhadas.** A CPFL abrevia os nomes (`R PROF JOSE...`) e há várias "Rua Doze" na mesma cidade. O script expande as abreviações, confere o bairro e, na dúvida, lista a rua como não localizada em vez de marcar o lugar errado.
- **Uso responsável do mapa.** As buscas no Nominatim respeitam o limite de uma por segundo e ficam em cache local.
- **Falhas visíveis.** Se uma cidade não responde, o programa mostra as outras e avisa qual faltou, para ninguém confundir erro com "sem manutenção".

## Relatórios e mapa pela linha de comando

Requer Python 3.10 ou superior.

```bash
git clone https://github.com/teamlel/consulta-desligamentos.git
cd consulta-desligamentos
pip install -r requirements.txt
python cpfl_desligamentos.py --mapa
```

Os arquivos são gravados na pasta `relatorios/`.

| Opção | Efeito |
|---|---|
| `--dias 7` | Consulta os próximos 7 dias, a partir de amanhã (o padrão é só amanhã) |
| `--mapa` | Gera também o KMZ e a prévia do mapa |
| `--abrir` | Abre o relatório no navegador ao terminar |

**Outras cidades:** edite o dicionário `CIDADES` em `cpfl_desligamentos.py`. O número de cada município está no campo de seleção do [portal da CPFL](https://spir.cpfl.com.br/Publico/ConsultaDesligamentoProgramado/Visualizar/4).

**Execução diária:** no Agendador de Tarefas do Windows, crie uma tarefa que rode `pythonw cpfl_desligamentos.py --mapa`. O resultado de cada execução fica em `relatorios/execucoes.log`.

## Testes

```bash
python -m unittest discover -s tests
```

Os testes usam uma resposta fictícia no formato da API e não acessam a rede.

## Limitações

- O endpoint da CPFL é público, mas não documentado, e pode mudar sem aviso.
- O mapa é aproximado: desenha a rua inteira, mesmo quando só um trecho é afetado, e parte das ruas não existe no OpenStreetMap.

## Autor

Leonardo Oliveira · [@teamlel](https://github.com/teamlel)

Projeto independente, sem vínculo com a CPFL. Dados de mapa © colaboradores do [OpenStreetMap](https://www.openstreetmap.org/copyright).
