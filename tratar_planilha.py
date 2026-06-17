import sys
import shutil
import threading
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# ---------------------------------------------------------------------------
# Constantes – Parte 1
# ---------------------------------------------------------------------------
COLUNAS_MANTER = [
    "Matricula",
    "Nome",
    "Centro Custo",
    "Descr.CCusto",
    "Data Admis.",
    "Sit. Folha",
    "Desc.Funcao",
    "Salario",
    "Desc. Depto",
    "Estado",
    "Municipio",
]

NOME_EXCECAO_SEDE = "MURILO GERMANO EVANGELISTA"

# ---------------------------------------------------------------------------
# Constantes – Parte 2 / 3
# ---------------------------------------------------------------------------
COLUNAS_DETALHE = [
    ("Matricula",    "Matricula"),
    ("Nome",         "Nome"),
    ("Descr.CCusto", "Descr.CCusto"),
    ("Data Admis.",  "Data Admis."),
    ("cliente",      "Centro Custo"),
    ("Desc.Funcao",  "Desc.Funcao"),
    ("Salario",      "Salario"),
    ("Total",        None),
    ("com encargos", None),
    ("Estado",       "Estado"),
    ("Nom Municip",  "Municipio"),
]

COR_CABECALHO = "4472C4"
COR_TOTAL     = "1F3864"
FMT_MOEDA     = '"R$ "#,##0.00'
FMT_DATA      = "DD/MM/YYYY"
FMT_NUMERO    = "#,##0.00"


# ---------------------------------------------------------------------------
# Utilitário de recurso (compatível com PyInstaller --onefile)
# ---------------------------------------------------------------------------
def resource_path(relative: str) -> Path:
    try:
        base = Path(sys._MEIPASS)
    except AttributeError:
        base = Path(__file__).parent
    return base / relative


# ---------------------------------------------------------------------------
# Parte 1 – tratamento do arquivo Protheus
# ---------------------------------------------------------------------------
def tratar_planilha(caminho_entrada: str) -> pd.DataFrame:
    print("  Lendo arquivo do Protheus...")
    df = pd.read_excel(caminho_entrada, header=1)

    colunas_ausentes = [c for c in COLUNAS_MANTER if c not in df.columns]
    if colunas_ausentes:
        raise ValueError(f"Colunas não encontradas na planilha: {colunas_ausentes}")

    df = df[COLUNAS_MANTER].copy()
    print(f"  Total inicial: {len(df)} funcionários")

    antes = len(df)
    df = df[df["Sit. Folha"].astype(str).str.strip() != "A"]
    print(f"  Removidos (afastados): {antes - len(df)}")

    antes = len(df)
    mask_sede    = df["Centro Custo"].astype(str).str.strip() == "100 SEDE"
    mask_excecao = df["Nome"].astype(str).str.strip() == NOME_EXCECAO_SEDE
    df = df[~mask_sede | mask_excecao].reset_index(drop=True)
    print(f"  Removidos (100 SEDE):  {antes - len(df)}")
    print(f"  Total final: {len(df)} funcionários")

    return df


# ---------------------------------------------------------------------------
# Helpers de estilo
# ---------------------------------------------------------------------------
def _estilo_cabecalho(cell):
    cell.font      = Font(bold=True, color="FFFFFF")
    cell.fill      = PatternFill("solid", fgColor=COR_CABECALHO)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _estilo_total(cell):
    cell.font      = Font(bold=True, color="FFFFFF")
    cell.fill      = PatternFill("solid", fgColor=COR_TOTAL)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _patch_pivot_cache():
    from openpyxl.reader import workbook as _mod
    _orig = _mod.WorkbookParser.pivot_caches.fget

    def _safe(self):
        try:
            return _orig(self)
        except Exception:
            return {}

    _mod.WorkbookParser.pivot_caches = property(_safe)


# ---------------------------------------------------------------------------
# Parte 3 – cálculo e escrita do resumo
# ---------------------------------------------------------------------------
def _calcular_resumo(df: pd.DataFrame) -> pd.DataFrame:
    d = df.copy()
    sal = pd.to_numeric(d["Salario"], errors="coerce").fillna(0)
    total = sal.where(sal > 100, sal * 220)
    d["_com_encargos"] = 2.11 * total

    resumo = (
        d[d["Centro Custo"].astype(str).str.strip() != "cliente"]
        .groupby("Centro Custo", sort=False)
        .agg(
            contagem=("Desc.Funcao", "count"),
            soma=("_com_encargos", "sum"),
            media=("_com_encargos", "mean"),
        )
        .sort_values("media", ascending=False)
        .reset_index()
    )
    return resumo


def _escrever_resumo(ws, resumo: pd.DataFrame, linha_inicio: int) -> int:
    headers = [
        "Rótulos de Linha",
        "Contagem de Desc.Funcao",
        "Soma de com encargos",
        "Média de com encargos",
    ]

    for col, h in enumerate(headers, start=1):
        _estilo_cabecalho(ws.cell(row=linha_inicio, column=col, value=h))

    linha_dados_inicio = linha_inicio + 1

    for offset, (_, row) in enumerate(resumo.iterrows()):
        l = linha_dados_inicio + offset
        ws.cell(row=l, column=1, value=row["Centro Custo"])
        ws.cell(row=l, column=2, value=int(row["contagem"]))

        cell_soma = ws.cell(row=l, column=3, value=round(row["soma"], 2))
        cell_soma.number_format = FMT_NUMERO

        cell_media = ws.cell(row=l, column=4, value=round(row["media"], 2))
        cell_media.number_format = FMT_NUMERO

    linha_dados_fim = linha_dados_inicio + len(resumo) - 1

    linha_total = linha_dados_fim + 1
    total_contagem = int(resumo["contagem"].sum())
    total_soma     = round(resumo["soma"].sum(), 2)
    total_media    = round(total_soma / total_contagem, 2) if total_contagem else 0

    _estilo_total(ws.cell(row=linha_total, column=1, value="Total Geral"))
    _estilo_total(ws.cell(row=linha_total, column=2, value=total_contagem))

    cell_t_soma = ws.cell(row=linha_total, column=3, value=total_soma)
    cell_t_soma.number_format = FMT_NUMERO
    _estilo_total(cell_t_soma)

    cell_t_media = ws.cell(row=linha_total, column=4, value=total_media)
    cell_t_media.number_format = FMT_NUMERO
    _estilo_total(cell_t_media)

    col_media = get_column_letter(4)
    intervalo = f"{col_media}{linha_dados_inicio}:{col_media}{linha_dados_fim}"
    ws.conditional_formatting.add(
        intervalo,
        ColorScaleRule(
            start_type="min",      start_color="63BE7B",
            mid_type="percentile", mid_value=50, mid_color="FFEB84",
            end_type="max",        end_color="F8696B",
        ),
    )

    return linha_total + 2


# ---------------------------------------------------------------------------
# Parte 2 – tabelas empilhadas por cliente
# ---------------------------------------------------------------------------
def _escrever_tabelas(ws, df: pd.DataFrame, linha_inicio: int) -> int:
    grupos = sorted(df.groupby("Centro Custo"), key=lambda x: str(x[0]).strip().upper())
    total_grupos = len(grupos)
    linha_atual = linha_inicio

    for i, (nome_grupo, grupo) in enumerate(grupos, start=1):
        n = len(grupo)
        print(f"  [{i:2d}/{total_grupos}] {nome_grupo} ({n} funcionário(s))")

        for col_idx, (header, _) in enumerate(COLUNAS_DETALHE, start=1):
            _estilo_cabecalho(ws.cell(row=linha_atual, column=col_idx, value=header))
        linha_atual += 1

        for _, registro in grupo.iterrows():
            for col_idx, (header, origem) in enumerate(COLUNAS_DETALHE, start=1):
                if header == "Total":
                    sal = f"G{linha_atual}"
                    cell = ws.cell(row=linha_atual, column=col_idx,
                                   value=f"=IF({sal}>100,{sal},{sal}*220)")
                    cell.number_format = FMT_MOEDA
                elif header == "com encargos":
                    cell = ws.cell(row=linha_atual, column=col_idx,
                                   value=f"=2.11*H{linha_atual}")
                    cell.number_format = FMT_NUMERO
                elif header == "Salario":
                    cell = ws.cell(row=linha_atual, column=col_idx, value=registro[origem])
                    cell.number_format = FMT_MOEDA
                elif header == "Data Admis.":
                    cell = ws.cell(row=linha_atual, column=col_idx, value=registro[origem])
                    cell.number_format = FMT_DATA
                else:
                    ws.cell(row=linha_atual, column=col_idx, value=registro[origem])
            linha_atual += 1

    return linha_atual


# ---------------------------------------------------------------------------
# Orquestrador principal
# ---------------------------------------------------------------------------
def criar_aba_detalhes(df: pd.DataFrame, nome_aba: str, caminho_resumo: Path) -> tuple[int, int]:
    if not caminho_resumo.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho_resumo}")

    _patch_pivot_cache()

    print("\n[1/5] Fazendo backup e abrindo arquivo Resumo...")
    backup = caminho_resumo.with_stem(caminho_resumo.stem + "_backup")
    shutil.copy2(caminho_resumo, backup)

    wb = openpyxl.load_workbook(str(caminho_resumo))

    if nome_aba in wb.sheetnames:
        backup.unlink()
        raise ValueError(f"A aba '{nome_aba}' já existe no arquivo.")

    ws = wb.create_sheet(nome_aba)
    print(f"      Aba '{nome_aba}' criada.")

    print("\n[2/5] Calculando resumo (equivalente à tabela dinâmica)...")
    resumo = _calcular_resumo(df)
    print(f"      {len(resumo)} clientes / centros de custo encontrados.")

    print("\n[3/5] Escrevendo resumo no topo da aba...")
    proxima_linha = _escrever_resumo(ws, resumo, linha_inicio=1)
    print(f"      Resumo ocupa as linhas 1 a {proxima_linha - 1}.")

    print(f"\n[4/5] Escrevendo {df['Descr.CCusto'].nunique()} tabelas empilhadas...")
    proxima_linha = _escrever_tabelas(ws, df, linha_inicio=proxima_linha)
    print(f"      Tabelas concluídas. Última linha: {proxima_linha - 1}.")

    print("\n[5/5] Salvando arquivo...")
    wb.save(str(caminho_resumo))
    backup.unlink()
    print(f"      Arquivo salvo. Total de linhas na aba: {proxima_linha - 1}.")

    return len(df), df["Descr.CCusto"].nunique()


# ---------------------------------------------------------------------------
# Redirecionador de stdout para o widget de log (thread-safe)
# ---------------------------------------------------------------------------
class _TextRedirector:
    def __init__(self, widget: tk.Text):
        self._widget = widget

    def write(self, text: str):
        self._widget.after(0, self._append, text)

    def _append(self, text: str):
        self._widget.config(state=tk.NORMAL)
        self._widget.insert(tk.END, text)
        self._widget.see(tk.END)
        self._widget.config(state=tk.DISABLED)

    def flush(self):
        pass


# ---------------------------------------------------------------------------
# Interface gráfica
# ---------------------------------------------------------------------------
class App(tk.Tk):
    PAD = 12

    def __init__(self):
        super().__init__()
        self.title("Balanço de Efetivos — GTEL")
        self.resizable(False, False)

        icon = resource_path("iconegtel.ico")
        if icon.exists():
            self.iconbitmap(str(icon))

        self._build_ui()
        self._redirect_stdout()
        self._center()

    # ------------------------------------------------------------------
    def _build_ui(self):
        P = self.PAD
        main = ttk.Frame(self, padding=P)
        main.pack(fill=tk.BOTH, expand=True)

        # Cabeçalho
        ttk.Label(main, text="Balanço de Efetivos",
                  font=("Segoe UI", 13, "bold")).pack(anchor="w")
        ttk.Label(main, text="Gerência de Telecomunicações — GTEL",
                  font=("Segoe UI", 9), foreground="#666666").pack(anchor="w")
        ttk.Separator(main).pack(fill="x", pady=(P, P))

        # Planilha origem
        ttk.Label(main, text="Planilha de origem  (exportação Protheus):",
                  font=("Segoe UI", 9, "bold")).pack(anchor="w")
        frm = ttk.Frame(main)
        frm.pack(fill="x", pady=(3, P))
        self._var_origem = tk.StringVar()
        ttk.Entry(frm, textvariable=self._var_origem, width=58).pack(side="left", fill="x", expand=True)
        ttk.Button(frm, text="Selecionar…", command=self._sel_origem).pack(side="left", padx=(6, 0))

        # Planilha análise
        ttk.Label(main, text="Planilha de análise  (arquivo Resumo):",
                  font=("Segoe UI", 9, "bold")).pack(anchor="w")
        frm2 = ttk.Frame(main)
        frm2.pack(fill="x", pady=(3, P))
        self._var_resumo = tk.StringVar()
        ttk.Entry(frm2, textvariable=self._var_resumo, width=58).pack(side="left", fill="x", expand=True)
        ttk.Button(frm2, text="Selecionar…", command=self._sel_resumo).pack(side="left", padx=(6, 0))

        # Nome da aba
        ttk.Label(main, text="Nome da nova aba:",
                  font=("Segoe UI", 9, "bold")).pack(anchor="w")
        frm3 = ttk.Frame(main)
        frm3.pack(fill="x", pady=(3, P))
        self._var_nome_aba = tk.StringVar(value=date.today().strftime("%d %m %Y"))
        ttk.Entry(frm3, textvariable=self._var_nome_aba, width=22).pack(side="left")

        # Botão processar
        self._btn = ttk.Button(main, text="  Processar  ", command=self._processar)
        self._btn.pack(anchor="e", pady=(0, P))

        ttk.Separator(main).pack(fill="x")

        # Log
        ttk.Label(main, text="Log de execução:", font=("Segoe UI", 8),
                  foreground="#555555").pack(anchor="w", pady=(6, 2))

        frm_log = ttk.Frame(main)
        frm_log.pack(fill="both", expand=True)
        self._log = tk.Text(
            frm_log, height=10, width=75,
            font=("Consolas", 8),
            bg="#1e1e1e", fg="#d4d4d4",
            insertbackground="#d4d4d4",
            state=tk.DISABLED, relief="flat", bd=0,
        )
        vsb = ttk.Scrollbar(frm_log, orient="vertical", command=self._log.yview)
        self._log.configure(yscrollcommand=vsb.set)
        self._log.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        # Barra de status
        self._status = tk.StringVar(value="Pronto.")
        ttk.Label(main, textvariable=self._status,
                  font=("Segoe UI", 8), foreground="#555555").pack(anchor="w", pady=(6, 0))

    def _redirect_stdout(self):
        sys.stdout = _TextRedirector(self._log)

    def _center(self):
        self.update_idletasks()
        w = self.winfo_reqwidth()
        h = self.winfo_reqheight()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ------------------------------------------------------------------
    def _sel_origem(self):
        p = filedialog.askopenfilename(
            title="Selecione a planilha exportada do Protheus",
            filetypes=[("Planilhas Excel", "*.xlsx *.xls")],
        )
        if p:
            self._var_origem.set(p)

    def _sel_resumo(self):
        p = filedialog.askopenfilename(
            title="Selecione a planilha de análise (Resumo)",
            filetypes=[("Planilhas Excel", "*.xlsx")],
        )
        if p:
            self._var_resumo.set(p)

    # ------------------------------------------------------------------
    def _processar(self):
        origem   = self._var_origem.get().strip()
        resumo   = self._var_resumo.get().strip()
        nome_aba = self._var_nome_aba.get().strip()

        if not origem:
            messagebox.showwarning("Campo obrigatório", "Selecione a planilha de origem.")
            return
        if not resumo:
            messagebox.showwarning("Campo obrigatório", "Selecione a planilha de análise.")
            return
        if not nome_aba:
            messagebox.showwarning("Campo obrigatório", "Informe o nome da nova aba.")
            return

        self._btn.config(state=tk.DISABLED)
        self._status.set("Processando…")

        self._log.config(state=tk.NORMAL)
        self._log.delete("1.0", tk.END)
        self._log.config(state=tk.DISABLED)

        def _run():
            try:
                print("=" * 55)
                print(f"Iniciando processamento — aba: {nome_aba}")
                print("=" * 55)

                print("\n>>> Parte 1: Tratamento dos dados do Protheus")
                df = tratar_planilha(origem)

                print("\n>>> Parte 2+3: Criação da aba no arquivo Resumo")
                n_func, n_grupos = criar_aba_detalhes(df, nome_aba, Path(resumo))

                print("\n" + "=" * 55)
                print("Processamento concluído com sucesso!")
                print("=" * 55)

                self.after(0, self._on_sucesso, nome_aba, resumo, n_func, n_grupos)
            except Exception as exc:
                import traceback
                traceback.print_exc()
                self.after(0, self._on_erro, str(exc))

        threading.Thread(target=_run, daemon=True).start()

    def _on_sucesso(self, nome_aba: str, resumo: str, n_func: int, n_grupos: int):
        self._btn.config(state=tk.NORMAL)
        self._status.set(f"Concluído — aba '{nome_aba}' criada com sucesso.")
        messagebox.showinfo(
            "Concluído",
            f"Aba '{nome_aba}' criada com sucesso em:\n{resumo}\n\n"
            f"Funcionários inseridos: {n_func}\n"
            f"Grupos (Descr.CCusto): {n_grupos}",
        )

    def _on_erro(self, msg: str):
        self._btn.config(state=tk.NORMAL)
        self._status.set("Erro durante o processamento.")
        messagebox.showerror("Erro", f"{msg}\n\nVeja o log de execução para detalhes.")


# ---------------------------------------------------------------------------
def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
