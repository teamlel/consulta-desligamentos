"""
Janela para consultar os desligamentos programados da CPFL.

Ao abrir, consulta as cidades de `cpfl_desligamentos.CIDADES` e mostra as manutenções numa
tabela, com filtro por cidade, detalhe das ruas e exportação para Excel.

Uso: python app.py  (ou o .exe publicado nas Releases)
"""

import queue
import threading
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from datetime import date, timedelta
from tkinter import filedialog, messagebox, ttk

from cpfl_desligamentos import CIDADES, DIAS_SEMANA, achatar, consultar, gerar_excel, periodo_txt

PERIODOS = {"Amanhã": 1, "Próximos 7 dias": 7, "Próximos 15 dias": 15, "Próximos 30 dias": 30}
TODAS = "Todas as cidades"
COLUNAS = [("data", "Data", 110), ("cidade", "Cidade", 120), ("bairro", "Bairro", 230),
           ("horario", "Horário", 110), ("tipo", "Tipo", 110), ("servico", "Serviço", 110),
           ("ruas", "Ruas", 60)]


def buscar_tudo(inicio: date, fim: date) -> tuple[list[dict], list[str]]:
    """Consulta todas as cidades. Devolve (linhas ordenadas, cidades que falharam)."""
    def uma(item):
        cidade, id_municipio = item
        try:
            return cidade, achatar(cidade, consultar(id_municipio, inicio, fim, tentativas=2))
        except Exception:  # noqa: BLE001  a falha de uma cidade não derruba as outras
            return cidade, None

    linhas, falhas = [], []
    with ThreadPoolExecutor(max_workers=2) as executor:
        for cidade, resultado in executor.map(uma, CIDADES.items()):
            if resultado is None:
                falhas.append(cidade)
            else:
                linhas += resultado
    linhas.sort(key=lambda l: (l["data"], l["cidade"], l["bairro"], l["inicio"]))
    return linhas, falhas


def texto_status(linhas: list[dict], falhas: list[str], periodo: str) -> str:
    if len(falhas) == len(CIDADES):
        return "Não foi possível consultar a CPFL. Verifique a internet e tente de novo."
    if linhas:
        bairros = len({(l["cidade"], l["bairro"]) for l in linhas})
        texto = f"{len(linhas)} registro(s) em {bairros} bairro(s), {periodo}."
    else:
        texto = f"Nenhum desligamento programado, {periodo}."
    if falhas:
        texto += f" ATENÇÃO: sem resposta para {', '.join(falhas)}."
    return texto


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Desligamentos programados CPFL")
        self.geometry("960x600")
        self.minsize(760, 440)
        self.linhas: list[dict] = []
        self.visiveis: dict[str, dict] = {}
        self.intervalo = (date.today(), date.today())
        self.fila: queue.Queue = queue.Queue()
        self._montar()
        self.atualizar()

    def _montar(self):
        ttk.Style(self).configure("Treeview", rowheight=24)
        topo = ttk.Frame(self, padding=12)
        topo.pack(fill="x")
        self.periodo = ttk.Combobox(topo, values=list(PERIODOS), state="readonly", width=18)
        self.periodo.set("Próximos 7 dias")
        self.periodo.bind("<<ComboboxSelected>>", lambda _: self.atualizar())
        self.cidade = ttk.Combobox(topo, values=[TODAS, *CIDADES], state="readonly", width=20)
        self.cidade.set(TODAS)
        self.cidade.bind("<<ComboboxSelected>>", lambda _: self.mostrar())
        self.bt_atualizar = ttk.Button(topo, text="Atualizar", command=self.atualizar)
        self.bt_excel = ttk.Button(topo, text="Salvar em Excel", command=self.salvar)
        for w in (self.periodo, self.cidade, self.bt_atualizar):
            w.pack(side="left", padx=(0, 8))
        self.bt_excel.pack(side="right")

        self.status = ttk.Label(self, padding=(12, 0, 12, 8))
        self.status.pack(fill="x")

        # o detalhe é posicionado antes da tabela para não sumir em janelas pequenas
        self.detalhe = tk.Text(self, height=7, wrap="word", state="disabled", relief="flat",
                               padx=10, pady=8, font=("Segoe UI", 9))
        self.detalhe.pack(side="bottom", fill="x", padx=12, pady=12)

        meio = ttk.Frame(self, padding=(12, 0))
        meio.pack(fill="both", expand=True)
        self.tabela = ttk.Treeview(meio, columns=[c[0] for c in COLUNAS], show="headings",
                                   selectmode="browse")
        for chave, titulo, largura in COLUNAS:
            self.tabela.heading(chave, text=titulo, anchor="w")
            self.tabela.column(chave, width=largura, stretch=chave == "bairro")
        self.tabela.tag_configure("desligamento", background="#FBE3D6", foreground="#222")
        self.tabela.tag_configure("pisca", background="#FFF6DA", foreground="#222")
        self.tabela.bind("<<TreeviewSelect>>", lambda _: self.detalhar())
        barra = ttk.Scrollbar(meio, command=self.tabela.yview)
        self.tabela.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y")
        self.tabela.pack(fill="both", expand=True)

    def atualizar(self):
        inicio = date.today() + timedelta(days=1)
        fim = inicio + timedelta(days=PERIODOS[self.periodo.get()] - 1)
        self.intervalo = (inicio, fim)
        for w in (self.bt_atualizar, self.bt_excel, self.periodo):
            w.configure(state="disabled")
        self.status.configure(text="Consultando a CPFL...")
        threading.Thread(target=lambda: self.fila.put(buscar_tudo(inicio, fim)), daemon=True).start()
        self.after(100, self._aguardar)

    def _aguardar(self):
        try:
            self.linhas, falhas = self.fila.get_nowait()
        except queue.Empty:
            self.after(100, self._aguardar)
            return
        self.bt_atualizar.configure(state="normal")
        self.bt_excel.configure(state="normal" if self.linhas else "disabled")
        self.periodo.configure(state="readonly")
        self.status.configure(text=texto_status(self.linhas, falhas, periodo_txt(*self.intervalo)))
        self.mostrar()

    def mostrar(self):
        self.tabela.delete(*self.tabela.get_children())
        self.visiveis.clear()
        for l in self.linhas:
            if self.cidade.get() not in (TODAS, l["cidade"]):
                continue
            pisca = l["tipo"].startswith("Pisca")
            item = self.tabela.insert("", "end", tags=("pisca" if pisca else "desligamento",), values=(
                f"{l['data']:%d/%m/%Y} ({DIAS_SEMANA[l['data'].weekday()]})", l["cidade"], l["bairro"],
                f"{l['inicio']:%H:%M} às {l['fim']:%H:%M}", l["tipo"], l["motivo"], len(l["ruas"])))
            self.visiveis[item] = l
        self._escrever("Clique em uma linha para ver as ruas afetadas." if self.visiveis else "")

    def detalhar(self):
        selecao = self.tabela.selection()
        if selecao:
            l = self.visiveis[selecao[0]]
            self._escrever(f"{l['bairro']}, {l['cidade']} | {l['documento']} | {l['estado']}\n\n"
                           + "\n".join(l["ruas"]))

    def _escrever(self, texto: str):
        self.detalhe.configure(state="normal")
        self.detalhe.delete("1.0", "end")
        self.detalhe.insert("1.0", texto)
        self.detalhe.configure(state="disabled")

    def salvar(self):
        inicio, fim = self.intervalo
        caminho = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"desligamentos_cpfl_{inicio:%Y-%m-%d}.xlsx")
        if not caminho:
            return
        try:
            gerar_excel(self.linhas, caminho, inicio, fim)
        except OSError as ex:
            messagebox.showerror("Não foi possível salvar", f"Feche o arquivo se ele estiver aberto.\n\n{ex}")
        else:
            messagebox.showinfo("Pronto", f"Relatório salvo em:\n{caminho}")


if __name__ == "__main__":
    App().mainloop()
