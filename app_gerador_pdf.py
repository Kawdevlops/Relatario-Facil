# ============================================================
# IMPORTAÇÕES E CONFIGURAÇÕES INICIAIS
# ============================================================
import re 
import os
import threading
import subprocess
import time
from datetime import datetime
from pathlib import Path
import warnings
import io

import pandas as pd

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.drawing.image import Image as ExcelImage

import tkinter as tk
from tkinter import filedialog, messagebox

import matplotlib.pyplot as plt

try:
    import win32com.client
    import pythoncom
    WIN32_DISPONIVEL = True
except ImportError:
    WIN32_DISPONIVEL = False

warnings.filterwarnings("ignore")

# ============================================================
# CONFIGURAÇÕES FIXAS (SUBPREFEITURAS + EMPRESAS)
# ============================================================

SUBPREFS = [
    "ARICANDUVA/FORMOSA/CARRAO", "BUTANTA", "CAMPO LIMPO", "CAPELA DO SOCORRO",
    "CASA VERDE/CACHOEIRINHA", "CIDADE ADEMAR", "CIDADE TIRADENTES", "DZU",
    "ERMELINO MATARAZZO", "FREGUESIA/BRASILANDIA", "GUAIANASES", "IPIRANGA",
    "ITAIM PAULISTA", "ITAQUERA", "JABAQUARA", "JACANA/TREMEMBE", "LAPA",
    "M BOI MIRIM", "MOOCA", "PARELHEIROS", "PENHA", "PERUS", "PINHEIROS",
    "PIRITUBA", "SANTANA/TUCURUVI", "SANTO AMARO", "SAO MATEUS", "SAO MIGUEL",
    "SAPOPEMBA", "SE", "VILA MARIA/VILA GUILHERME", "VILA MARIANA", "VILA PRUDENTE",
]

EMPRESAS_FIXAS = [
    "TONANNI", "TRAJETO", "TRAJETO", "ERA TÉCNICA", "CORPOTEC", "ERA TÉCNICA",
    "FBF", "-", "TRAJETO", "CORPOTEC", "FBF", "TONANNI", "TRAJETO", "TONANNI",
    "ERA TÉCNICA", "CORPOTEC", "FBF", "ERA TÉCNICA", "CORPOTEC", "ERA TÉCNICA",
    "TRAJETO", "FBF", "TRAJETO", "FBF", "CORPOTEC", "ERA TÉCNICA", "TONANNI",
    "TRAJETO", "TONANNI", "TRAJETO", "CORPOTEC", "TRAJETO", "TONANNI",
]

SUBS_NORM = [s.strip().upper() for s in SUBPREFS]

# ============================================================
# FUNÇÕES DE ESTILIZAÇÃO
# ============================================================

def _get_styles():
    thin = Side(style="thin", color="444444")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    color_azul = "366092"
    color_cinza = "D9D9D9"

    return {
        "border": border,
        "fill_header": PatternFill("solid", fgColor=color_azul),
        "fill_cinza": PatternFill("solid", fgColor=color_cinza),
        "font_title": Font(name="Calibri", size=18, bold=True, color=color_azul),
        "font_header_white": Font(name="Calibri", size=9, bold=True, color="FFFFFF"),
        "font_subpref": Font(name="Calibri", size=9, bold=True, color=color_azul),
        "font_header_black": Font(name="Calibri", size=9, bold=True),
        "font_body": Font(name="Calibri", size=9),
        "center": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "left": Alignment(horizontal="left", vertical="center", wrap_text=True),
    }

# ============================================================
# LEITURA / DETECÇÃO DE CABEÇALHO
# ============================================================

def achar_header_row(xlsx_path, sheet_name):
    wb = load_workbook(xlsx_path, data_only=True)

    if sheet_name not in wb.sheetnames:
        sheet_name = wb.sheetnames[0]

    ws = wb[sheet_name]

    for r in range(1, 80):
        vals = [ws.cell(row=r, column=c).value for c in range(1, 30)]
        joined = " | ".join("" if v is None else str(v) for v in vals).upper()

        if "QTDE SS" in joined and "QTDE OS" in joined:
            return r - 1, sheet_name

    raise ValueError("Cabeçalho não encontrado.")

# ============================================================
# DETECTOR DE SUFIXO / COLUNAS
# ============================================================

def _suffix(col, prefix):
    col = str(col)
    return col[len(prefix):] if col.startswith(prefix) else None

def _detectar_colunas_subpref(df, qtde_ss_cols, qtde_os_cols,
                             total_ss_col, total_os_col,
                             emp_ss_col, emp_os_col):
    ss_prefix = "Qtde SS"
    os_prefix = "Qtde OS"

    ss_map = {}
    for c in qtde_ss_cols:
        suf = _suffix(c, ss_prefix)
        if suf is not None:
            ss_map[suf] = c

    os_map = {}
    for c in qtde_os_cols:
        suf = _suffix(c, os_prefix)
        if suf is not None:
            os_map[suf] = c

    candidatos = []
    for suf, ss_c in ss_map.items():
        os_c = os_map.get(suf)
        if not os_c:
            continue

        if ss_c in (total_ss_col, emp_ss_col) or os_c in (total_os_col, emp_os_col):
            continue

        candidatos.append((ss_c, os_c))

    if not candidatos:
        return None, None

    best = None
    best_score = -1

    for ss_c, os_c in candidatos:
        ss_sum = pd.to_numeric(df[ss_c], errors="coerce").fillna(0).sum()
        os_sum = pd.to_numeric(df[os_c], errors="coerce").fillna(0).sum()
        score = ss_sum + os_sum

        if score > best_score:
            best_score = score
            best = (ss_c, os_c)

    return best

# ============================================================
# NOVO: PEGA O SERVIÇO DA COLUNA B (PRIMEIRA LINHA NÃO VAZIA)
# ============================================================

def obter_nome_servico(xlsx_path, sheet_name):
    """
    Pega o nome do serviço da COLUNA B do bruto, depois do cabeçalho.

    No seu arquivo:
      - Cabeçalho está na linha onde aparece "Qtde SS" e "Qtde OS"
      - O serviço (ex: AREAS AJARDINADAS) aparece na coluna B nas linhas logo abaixo

    Regra:
      1) acha header0 (pandas base-0) e converte pra linha do Excel (base-1)
      2) varre a coluna B a partir da linha logo após o cabeçalho
      3) pega o PRIMEIRO texto com letra (não número)
      4) se não achar, pega o primeiro não vazio
      5) se não achar nada, usa o nome do arquivo
    """
    header0, actual_sheet = achar_header_row(xlsx_path, sheet_name)

    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb[actual_sheet]

    header_excel_row = header0 + 1  # pandas (0) -> excel (1)

    primeiro_nao_vazio = None
    nome_servico = None

    # começa DEPOIS do cabeçalho (header+1) e varre um bloco razoável
    for r in range(header_excel_row + 1, min(ws.max_row, header_excel_row + 200) + 1):
        v = ws.cell(row=r, column=2).value  # coluna B
        if v is None:
            continue

        txt = str(v).strip()
        if not txt:
            continue

        if primeiro_nao_vazio is None:
            primeiro_nao_vazio = txt

        # se tem letra, é nome (ex: AREAS AJARDINADAS)
        if re.search(r"[A-Za-zÀ-ÖØ-öø-ÿ]", txt):
            nome_servico = txt
            break

    if not nome_servico:
        nome_servico = primeiro_nao_vazio

    if not nome_servico:
        nome_servico = Path(xlsx_path).stem

    return nome_servico, actual_sheet, header0


# ============================================================
# LEITURA PRINCIPAL: DEVOLVE (DF_AGREGADO, NOME_SERVICO)
# ============================================================

def ler_bruto_mapear(xlsx_path, sheet_name, subs_norm=SUBS_NORM):
    """
    Lê Excel bruto e devolve:
      1) DataFrame agregado por subprefeitura
      2) nome_servico (puxado da coluna B, primeira linha não vazia acima do cabeçalho)

    OBS importante: você disse que a subprefeitura no bruto está na coluna C.
    Então a coluna esperada no pandas vira geralmente 'Unnamed: 2' (3ª coluna).
    """
    nome_servico, actual_sheet, header0 = obter_nome_servico(xlsx_path, sheet_name)

    df = pd.read_excel(xlsx_path, sheet_name=actual_sheet, header=header0)

    cols = list(df.columns)

    # ✅ SUBPREF NA COLUNA C -> pandas tende a chamar 'Unnamed: 2'
    # fallback: cols[2] (terceira coluna)
    if "Unnamed: 2" in cols:
        sub_col = "Unnamed: 2"
    else:
        sub_col = cols[2] if len(cols) > 2 else cols[1]

    # Mantém exatamente suas definições
    total_ss_col, total_os_col = "Qtde SS", "Qtde OS"
    emp_ss_col, emp_os_col = "Qtde SS.1", "Qtde OS.1"

    qtde_ss_cols = [c for c in cols if str(c).startswith("Qtde SS")]
    qtde_os_cols = [c for c in cols if str(c).startswith("Qtde OS")]

    sub_ss_col, sub_os_col = _detectar_colunas_subpref(
        df=df,
        qtde_ss_cols=qtde_ss_cols,
        qtde_os_cols=qtde_os_cols,
        total_ss_col=total_ss_col,
        total_os_col=total_os_col,
        emp_ss_col=emp_ss_col,
        emp_os_col=emp_os_col
    )

    if not sub_ss_col:
        raise ValueError(
            "Colunas de SUBPREF não detectadas.\n"
            f"Arquivo: {Path(xlsx_path).name}\n"
            f"Aba: {actual_sheet}\n"
            f"Colunas SS encontradas: {qtde_ss_cols}\n"
            f"Colunas OS encontradas: {qtde_os_cols}"
        )

    # ✅ coluna A será ignorada porque a gente só usa sub_col (C) e as de Qtde
    df2 = df[[sub_col, total_ss_col, total_os_col, emp_ss_col, emp_os_col, sub_ss_col, sub_os_col]].copy()

    df2.columns = [
        "subprefeitura",
        "ss_total_pend",
        "os_pendentes",
        "ss_empresa",
        "os_empresa",
        "ss_subprefeitura",
        "os_subprefeitura"
    ]

    df2["subprefeitura_norm"] = df2["subprefeitura"].astype(str).str.upper().str.strip()
    df2 = df2[df2["subprefeitura_norm"].isin(subs_norm)].copy()

    cols_to_sum = [
        "ss_total_pend",
        "os_pendentes",
        "ss_empresa",
        "os_empresa",
        "ss_subprefeitura",
        "os_subprefeitura"
    ]

    for c in cols_to_sum:
        df2[c] = pd.to_numeric(df2[c], errors="coerce").fillna(0).astype(int)

    df_ag = df2.groupby("subprefeitura_norm", as_index=False)[cols_to_sum].sum()
    return df_ag, nome_servico

# ============================================================
# GRÁFICO
# ============================================================

def gerar_imagem_grafico(df_plot):
    df_plot = df_plot.iloc[::-1]
    plt.figure(figsize=(8.5, 3.8))
    y = range(len(df_plot))

    plt.barh([i + 0.2 for i in y], df_plot.iloc[:, 3], height=0.4,
             label='% DE SOLICITAÇÕES PENDENTES', color='#CD6600')

    plt.barh([i - 0.2 for i in y], df_plot.iloc[:, 4], height=0.4,
             label='% DE OS PENDENTES', color='#48D1CC')

    plt.yticks(list(y), df_plot.iloc[:, 0], fontsize=7)
    plt.title('% de Pendências', fontsize=10, fontweight='bold', color='#366092')
    plt.legend(fontsize=6, loc='lower right')
    plt.tight_layout()

    img_data = io.BytesIO()
    plt.savefig(img_data, format='png', dpi=150)
    plt.close()
    img_data.seek(0)
    return img_data

# ============================================================
# RELATÓRIO EXCEL (COM SERVIÇO ACIMA DO TOTAL)
# ============================================================

def montar_saida_excel(df_sub, saida_path, nome_servico):
    s = _get_styles()

    wb = Workbook()
    ws = wb.active
    ws.title = datetime.now().strftime("%d.%m.%Y")

    # ===== CONFIGURAÇÕES DE PÁGINA =====
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToHeight = 1
    ws.page_setup.fitToWidth = 1
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    # ===== TÍTULO =====
    ws.merge_cells("A1:H1")
    ws.row_dimensions[1].height = 35
    ws["A1"].value = " RELATÓRIO DE ACOMPANHAMENTO " + datetime.now().strftime("%d/%m/%Y")
    ws["A1"].font = s["font_title"]
    ws["A1"].alignment = s["center"]

    # ===== CABEÇALHO TABELA PRINCIPAL =====
    headers = [
        "SUBPREFEITURA",
        "EMPRESA",
        "OS EMPRESA",
        "SOLICITAÇÕES EMPRESA",
        "TOTAL DE SOLICITAÇÕES SP156 PENDENTES 01/09/25 EM DIANTE",
        "OS SUBPREFEITURA",
        "SOLIC. SUBPREFEITURA",
        "OS PENDENTES (EQUIVALENTES ÀS SOLICITAÇÕES ABERTAS)"
    ]

    for col, text in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col)
        cell.value = text
        cell.font = s["font_header_white"]
        cell.fill = s["fill_header"]
        cell.alignment = s["center"]
        cell.border = s["border"]

    col_widths = [30, 15, 12, 18, 28, 15, 18, 28]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w

    # ===== PREPARAÇÃO DOS DADOS =====
    sub_map = {r["subprefeitura_norm"]: r for _, r in df_sub.iterrows()}

    acc = {c: 0 for c in ["os_empresa", "ss_empresa", "ss_total_pend",
                          "os_subprefeitura", "ss_subprefeitura", "os_pendentes"]}

    # ===== LINHA 3 COM O SERVIÇO (ACIMA DO TOTAL) =====
    ws.merge_cells("A3:H3")
    ws.row_dimensions[3].height = 18
    ws["A3"].value = f"SERVIÇO: {nome_servico}"
    ws["A3"].font = s["font_header_black"]
    ws["A3"].fill = s["fill_cinza"]
    ws["A3"].border = s["border"]
    ws["A3"].alignment = s["left"]

    # ===== LINHA 4: TOTAL GERAL =====
    totals_row = 4
    ws["A4"].value = "TOTAL GERAL"
    ws["A4"].font = s["font_header_black"]
    ws["A4"].fill = s["fill_cinza"]
    ws["A4"].border = s["border"]
    ws["A4"].alignment = s["left"]

    ws["B4"].value = ""
    ws["B4"].fill = s["fill_cinza"]
    ws["B4"].border = s["border"]

    # ===== DADOS COMEÇAM NA LINHA 5 =====
    start_row = 5

    for i, (sub, emp) in enumerate(zip(SUBPREFS, EMPRESAS_FIXAS)):
        row = start_row + i
        rec = sub_map.get(sub.upper())

        vals = [
            sub,
            emp,
            int(rec["os_empresa"]) if rec is not None else 0,
            int(rec["ss_empresa"]) if rec is not None else 0,
            int(rec["ss_total_pend"]) if rec is not None else 0,
            int(rec["os_subprefeitura"]) if rec is not None else 0,
            int(rec["ss_subprefeitura"]) if rec is not None else 0,
            int(rec["os_pendentes"]) if rec is not None else 0
        ]

        for col, val in enumerate(vals, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = val
            cell.border = s["border"]

            if col == 1:
                cell.font = s["font_subpref"]
                cell.alignment = s["left"]
            elif col == 2:
                cell.font = s["font_body"]
                cell.alignment = s["left"]
            else:
                cell.font = s["font_body"]
                cell.alignment = s["center"]

            if col in [5, 8]:
                cell.fill = s["fill_cinza"]

        acc["os_empresa"] += vals[2]
        acc["ss_empresa"] += vals[3]
        acc["ss_total_pend"] += vals[4]
        acc["os_subprefeitura"] += vals[5]
        acc["ss_subprefeitura"] += vals[6]
        acc["os_pendentes"] += vals[7]

    # Preenche totais na linha 4 (depois de acumular)
    total_vals = ["", "", acc["os_empresa"], acc["ss_empresa"], acc["ss_total_pend"],
                  acc["os_subprefeitura"], acc["ss_subprefeitura"], acc["os_pendentes"]]

    for col, val in enumerate(total_vals, 1):
        if col > 2:
            cell = ws.cell(row=totals_row, column=col)
            cell.value = val
            cell.font = s["font_header_black"]
            cell.fill = s["fill_cinza"]
            cell.border = s["border"]
            cell.alignment = s["center"]

    # ===== TABELA 2: AGREGAÇÃO POR EMPRESA (DINÂMICO) =====
    end_row_t1 = start_row + len(SUBPREFS) - 1
    start_row_t2 = end_row_t1 + 4

    t2_headers = ["EMPRESA", "TOTAL SOLICITAÇÕES", "TOTAL OS",
                  "% SOLIC. PENDENTES", "% OS PENDENTES"]

    for col, text in enumerate(t2_headers, 1):
        cell = ws.cell(row=start_row_t2, column=col)
        cell.value = text
        cell.font = s["font_header_white"]
        cell.fill = s["fill_header"]
        cell.border = s["border"]
        cell.alignment = s["center"]

    linhas_emp = []
    for r in range(start_row, start_row + len(SUBPREFS)):
        emp = str(ws.cell(row=r, column=2).value).strip().upper()
        if emp and emp != "-":
            linhas_emp.append((
                emp,
                int(ws.cell(row=r, column=5).value or 0),
                int(ws.cell(row=r, column=8).value or 0)
            ))

    df_emp = (
        pd.DataFrame(linhas_emp, columns=["empresa", "total_solic", "total_os"])
        .groupby("empresa", as_index=False).sum()
        .sort_values("total_solic", ascending=False)
    )

    dados_plot = []
    r_out = start_row_t2 + 1

    for _, row in df_emp.iterrows():
        perc_s = (row["total_solic"] / acc["ss_total_pend"]) if acc["ss_total_pend"] else 0
        perc_o = (row["total_os"] / acc["os_pendentes"]) if acc["os_pendentes"] else 0

        ws.cell(row=r_out, column=1).value = row["empresa"]
        ws.cell(row=r_out, column=2).value = row["total_solic"]
        ws.cell(row=r_out, column=3).value = row["total_os"]
        ws.cell(row=r_out, column=4).value = perc_s
        ws.cell(row=r_out, column=5).value = perc_o

        ws.cell(row=r_out, column=4).number_format = "0.00%"
        ws.cell(row=r_out, column=5).number_format = "0.00%"

        for c in range(1, 6):
            cell = ws.cell(row=r_out, column=c)
            cell.font = s["font_body"]
            cell.border = s["border"]
            cell.alignment = s["left"] if c == 1 else s["center"]

        dados_plot.append([row["empresa"], row["total_solic"], row["total_os"], perc_s, perc_o])
        r_out += 1

    # ===== GRÁFICO AO LADO DA TABELA 2 =====
    try:
        df_plot = pd.DataFrame(dados_plot, columns=t2_headers)
        img_data = gerar_imagem_grafico(df_plot)
        img = ExcelImage(img_data)
        img.width, img.height = 480, 210

        anchor_row = max(1, start_row_t2 - 2)
        ws.add_image(img, f"F{anchor_row}")
    except:
        pass

    # ===== SALVAMENTO =====
    try:
        wb.save(saida_path)
    except PermissionError:
        ts = datetime.now().strftime("%H%M%S")
        saida_path = saida_path.parent / (saida_path.stem + "_" + ts + ".xlsx")
        wb.save(saida_path)

    return saida_path

# ============================================================
# CONVERSÃO PARA PDF (WINDOWS)
# ============================================================

def converter_excel_para_pdf(excel_path):
    if not WIN32_DISPONIVEL:
        return None

    excel = None
    try:
        pythoncom.CoInitialize()
        excel_path = os.path.abspath(str(excel_path))
        pdf_path = excel_path.replace(".xlsx", ".pdf")
        time.sleep(1.5)

        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(excel_path)

        for ws in wb.Worksheets:
            ws.PageSetup.CenterHorizontally = True
            ws.PageSetup.CenterVertically = True
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = 1

        wb.ExportAsFixedFormat(0, pdf_path)
        wb.Close(False)
        return pdf_path

    except Exception as e:
        print(f"Erro na conversão para PDF: {e}")
        return None
    finally:
        if excel:
            try:
                excel.Quit()
            except:
                pass
        pythoncom.CoUninitialize()

# ============================================================
# INTERFACE GRÁFICA (TKINTER)
# ============================================================

class ModernApp:
    def __init__(self, root):
        self.root = root
        self.root.title("COPLAN - Kauany Violin ")
        self.root.geometry("1000x750")
        self.root.configure(bg="#1e1e2e")

        self.arquivos_selecionados = []
        self.pasta_saida = tk.StringVar(value=str(Path.home() / "Downloads"))
        self.nome_aba = tk.StringVar(value="Sheet2")

        self._setup_styles()
        self._build_ui()

    def _setup_styles(self):
        self.colors = {
            "bg": "#1e1e2e",
            "card": "#2b2b3b",
            "text": "#cdd6f4",
            "accent": "#89b4fa",
            "success": "#a6e3a1",
            "warning": "#fab387",
            "danger": "#f38ba8",
            "input_bg": "#313244",
            "sidebar": "#181825"
        }

        self.fonts = {
            "title": ("Segoe UI", 24, "bold"),
            "subtitle": ("Segoe UI", 11),
            "button": ("Segoe UI", 12, "bold"),
            "input": ("Segoe UI", 11),
            "status": ("Segoe UI", 10)
        }

    def _build_ui(self):
        sidebar = tk.Frame(self.root, bg=self.colors["sidebar"], width=80)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)

        main_area = tk.Frame(self.root, bg=self.colors["bg"], padx=40, pady=40)
        main_area.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tk.Label(
            main_area,
            text="Relatório Fácil",
            font=self.fonts["title"],
            bg=self.colors["bg"],
            fg="white"
        ).pack(anchor=tk.W)

        tk.Label(
            main_area,
            text="Transforme dados em Excel e PDF com um clique.",
            font=self.fonts["subtitle"],
            bg=self.colors["bg"],
            fg="#a6adc8"
        ).pack(anchor=tk.W, pady=(0, 30))

        top_row = tk.Frame(main_area, bg=self.colors["bg"])
        top_row.pack(fill=tk.X, pady=10)

        card_input = tk.Frame(top_row, bg=self.colors["card"], padx=25, pady=25)
        card_input.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 15))

        tk.Button(
            card_input,
            text="+ Selecionar Excels",
            bg=self.colors["accent"],
            fg="#1e1e2e",
            font=self.fonts["button"],
            borderwidth=0,
            padx=20,
            pady=15,
            command=self._selecionar_arquivos
        ).pack(pady=10, fill=tk.X)

        card_config = tk.Frame(top_row, bg=self.colors["card"], padx=25, pady=25)
        card_config.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(15, 0))

        tk.Entry(
            card_config,
            textvariable=self.pasta_saida,
            bg=self.colors["input_bg"],
            fg="white",
            borderwidth=0,
            font=self.fonts["input"]
        ).pack(fill=tk.X, pady=10, ipady=8)

        tk.Button(
            card_config,
            text="Escolher Pasta de Destino",
            bg=self.colors["input_bg"],
            fg="white",
            font=self.fonts["button"],
            borderwidth=0,
            pady=12,
            command=self._escolher_pasta
        ).pack(fill=tk.X)

        mid_row = tk.Frame(main_area, bg=self.colors["bg"])
        mid_row.pack(fill=tk.BOTH, expand=True, pady=30)

        self.listbox = tk.Listbox(
            mid_row,
            bg=self.colors["input_bg"],
            fg=self.colors["text"],
            borderwidth=0,
            font=self.fonts["input"],
            selectbackground=self.colors["accent"]
        )
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 15))

        actions_frame = tk.Frame(mid_row, bg=self.colors["card"], padx=25, pady=25, width=300)
        actions_frame.pack(side=tk.RIGHT, fill=tk.Y)

        self.btn_run = self._modern_btn(actions_frame, "EXECUTAR AGORA", self.colors["success"], self._executar)
        self.btn_open_folder = self._modern_btn(actions_frame, "ABRIR PASTA", "#45475a", self._abrir_pasta, state=tk.DISABLED)
        self.btn_clear = self._modern_btn(actions_frame, "Limpar Fila", self.colors["warning"], self._limpar_lista)

        self.status_var = tk.StringVar(value="Sistema pronto.")
        tk.Label(
            self.root,
            textvariable=self.status_var,
            bg="#11111b",
            fg="#a6adc8",
            font=self.fonts["status"],
            pady=10,
            padx=25,
            anchor=tk.W
        ).pack(side=tk.BOTTOM, fill=tk.X)

    def _modern_btn(self, parent, text, color, command, state=tk.NORMAL):
        btn = tk.Button(
            parent,
            text=text,
            bg=color,
            fg="#1e1e2e",
            font=self.fonts["button"],
            borderwidth=0,
            pady=18,
            command=command,
            state=state
        )
        btn.pack(fill=tk.X, pady=12)
        return btn

    def _selecionar_arquivos(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx")])
        for f in files:
            if f not in self.arquivos_selecionados:
                self.arquivos_selecionados.append(f)
                self.listbox.insert(tk.END, " 📄 " + os.path.basename(f))

    def _escolher_pasta(self):
        path = filedialog.askdirectory()
        if path:
            self.pasta_saida.set(path)

    def _limpar_lista(self):
        self.arquivos_selecionados = []
        self.listbox.delete(0, tk.END)
        self.btn_open_folder.config(state=tk.DISABLED, bg="#45475a")

    def _abrir_pasta(self):
        p_saida = self.pasta_saida.get()
        if os.path.exists(p_saida):
            if os.name == 'nt':
                os.startfile(p_saida)
            else:
                subprocess.run(['xdg-open', p_saida])

    def _executar(self):
        if not self.arquivos_selecionados:
            messagebox.showwarning("Aviso", "Selecione arquivos primeiro.")
            return

        if not WIN32_DISPONIVEL:
            messagebox.showerror("Erro", "A biblioteca 'pywin32' não foi encontrada.")
            return

        self.btn_run.config(state=tk.DISABLED, text="PROCESSANDO...")
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        try:
            p_saida = Path(self.pasta_saida.get())
            p_saida.mkdir(parents=True, exist_ok=True)

            for f in self.arquivos_selecionados:
                self.status_var.set(f"Processando: {os.path.basename(f)}...")

                df, nome_servico = ler_bruto_mapear(f, self.nome_aba.get())

                out_path_xlsx = p_saida / f"RELATORIO_FINAL_{Path(f).stem}.xlsx"
                excel_final = montar_saida_excel(df, out_path_xlsx, nome_servico)

                self.status_var.set("Convertendo para PDF...")
                converter_excel_para_pdf(excel_final)

            self.status_var.set("Processamento concluído!")
            self.root.after(0, self._finalizar_sucesso)

        except Exception as e:
            self.status_var.set("Erro no processamento.")
            msg = str(e)
            self.root.after(0, lambda m=msg: messagebox.showerror("Erro", m))

        finally:
            self.root.after(0, lambda: self.btn_run.config(state=tk.NORMAL, text="EXECUTAR AGORA"))

    def _finalizar_sucesso(self):
        self.btn_open_folder.config(state=tk.NORMAL, bg=self.colors["accent"])
        messagebox.showinfo("Sucesso", "Relatórios gerados com sucesso!")

# ============================================================
# ENTRYPOINT
# ============================================================

if __name__ == "__main__":
    root = tk.Tk()
    ModernApp(root)
    root.mainloop()


