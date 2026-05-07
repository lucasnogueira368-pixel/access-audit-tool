"""
Access Audit Tool
Cruza acessos de um relatório PDF com um cadastro de usuários (Excel)
para identificar acessos indevidos (IDs inativos/vencidos que acessaram).
"""

import sys
import os
import threading
from pathlib import Path
from datetime import datetime
from collections import defaultdict

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# =============================================================================
# USER CONFIGURATION
# =============================================================================
# Ajuste estas constantes para o seu cenário. Defaults funcionam para o caso
# simples (1 PDF + 1 Excel na pasta, primeira aba do Excel, sem filtros).
# =============================================================================

# Quando houver múltiplos PDFs na pasta, usa o que começa com este prefixo.
# Vazio = usa o primeiro PDF encontrado.
PDF_NAME_HINT_PREFIX = ""

# Quando houver múltiplos Excels na pasta, usa o primeiro cujo nome (lowercase)
# contenha QUALQUER um destes termos. Vazio = primeiro Excel não-output.
EXCEL_NAME_HINTS = []

# Aba do Excel a ser usada. A primeira aba cujo nome (lowercase) contenha
# TODOS estes termos é selecionada. Vazio = primeira aba do arquivo.
SHEET_NAME_HINTS = []

# Valores de Status ou OBS que devem ser IGNORADOS na auditoria (case-insensitive).
# Útil para excluir categorias específicas. Vazio = sem filtro.
# Exemplo: IGNORE_STATUS_VALUES = ["excecao", "isento"]
IGNORE_STATUS_VALUES = []

# =============================================================================


def get_app_dir():
    """Retorna a pasta onde o .exe (ou .py) está localizado."""
    if getattr(sys, 'frozen', False):
        # Executável compilado com PyInstaller
        return Path(sys.executable).parent
    else:
        # Rodando como script .py
        return Path(__file__).parent


def find_default_files():
    """Localiza os arquivos PDF e Excel na pasta do executável.

    Lógica:
    1. Se houver apenas 1 .pdf na pasta, usa ele
    2. Se houver apenas 1 .xlsx (ignorando ~$ e outputs), usa ele
    3. Se houver múltiplos, desempata pelas hints configuradas
    """
    app_dir = get_app_dir()
    pdf_path = None
    excel_path = None

    pdfs = [f for f in app_dir.iterdir() if f.suffix.lower() == ".pdf" and not f.name.startswith("~$")]
    xlsxs = [f for f in app_dir.iterdir() if f.suffix.lower() == ".xlsx" and not f.name.startswith("~$")]

    # PDF: se só tem 1, usa direto; senão desempata por prefixo configurado
    if len(pdfs) == 1:
        pdf_path = pdfs[0]
    elif pdfs:
        if PDF_NAME_HINT_PREFIX:
            for f in pdfs:
                if f.name.startswith(PDF_NAME_HINT_PREFIX):
                    pdf_path = f
                    break
        if not pdf_path:
            pdf_path = pdfs[0]  # fallback: primeiro PDF

    # Excel: se só tem 1 (e não é output), usa direto; senão desempata por hints
    candidates = [f for f in xlsxs if not f.name.startswith("Auditoria_")]
    if len(candidates) == 1:
        excel_path = candidates[0]
    elif candidates:
        if EXCEL_NAME_HINTS:
            for f in candidates:
                lname = f.name.lower()
                if any(hint.lower() in lname for hint in EXCEL_NAME_HINTS):
                    excel_path = f
                    break
        if not excel_path:
            excel_path = candidates[0]  # fallback: primeiro Excel não-output

    return pdf_path, excel_path


def extract_pdf_accesses(pdf_path):
    """Extrai todos os acessos (Data, ID) das páginas 2+ do PDF."""
    accesses = []
    with pdfplumber.open(pdf_path) as pdf:
        # Página 1 é o relatório sintético, pular
        for page in pdf.pages[1:]:
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    if not row or len(row) < 2:
                        continue
                    date_str, id_val = row[0], row[1]
                    # Pular header
                    if date_str == "Data" or id_val == "ID":
                        continue
                    if date_str and id_val:
                        try:
                            access_date = datetime.strptime(date_str.strip(), "%d/%m/%Y")
                            accesses.append({
                                "date": access_date,
                                "date_str": date_str.strip(),
                                "id": id_val.strip().upper(),
                            })
                        except ValueError:
                            continue
    return accesses


def normalize_id(raw_value):
    """Normaliza ID removendo .0 de números e fazendo upper/strip."""
    if raw_value is None:
        return ""
    s = str(raw_value).strip()
    # Remove .0 de IDs numéricos armazenados como float no Excel
    if s.endswith(".0"):
        s = s[:-2]
    return s.upper()


def _select_sheet_name(wb):
    """Seleciona a aba do Excel conforme SHEET_NAME_HINTS."""
    if not SHEET_NAME_HINTS:
        return wb.sheetnames[0]

    hints_lower = [h.lower() for h in SHEET_NAME_HINTS]
    for name in wb.sheetnames:
        lname = name.lower()
        if all(hint in lname for hint in hints_lower):
            return name

    raise ValueError(
        f"Nenhuma aba contendo todos os termos {SHEET_NAME_HINTS} foi encontrada."
    )


def load_excel_registry(excel_path):
    """Carrega o cadastro da aba selecionada (ver SHEET_NAME_HINTS)."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    sheet_name = _select_sheet_name(wb)
    ws = wb[sheet_name]
    registry = {}

    for row in range(2, ws.max_row + 1):
        id_val = ws.cell(row, 3).value  # C: ID
        if not id_val:
            continue

        id_clean = normalize_id(id_val)
        status = str(ws.cell(row, 4).value or "").strip()
        nome = str(ws.cell(row, 1).value or "").strip()
        email = str(ws.cell(row, 2).value or "").strip()
        data_inicio = ws.cell(row, 7).value  # G: Data Início
        data_termino = ws.cell(row, 8).value  # H: Data Término
        obs = str(ws.cell(row, 9).value or "").strip()

        registry[id_clean] = {
            "nome": nome,
            "email": email,
            "status": status,
            "data_inicio": data_inicio,
            "data_termino": data_termino,
            "obs": obs,
            "row": row,
        }

    wb.close()
    return registry


def search_all_sheets(excel_path, missing_ids):
    """Busca IDs não encontrados em TODAS as abas da planilha (exceto a principal)."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    main_sheet = _select_sheet_name(wb)
    found_elsewhere = {}

    for sheet_name in wb.sheetnames:
        if sheet_name == main_sheet:
            continue

        ws = wb[sheet_name]
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell_val = ws.cell(row, col).value
                if cell_val is None:
                    continue
                cell_normalized = normalize_id(cell_val)
                if cell_normalized in missing_ids:
                    col_letter = chr(64 + col) if col <= 26 else f"{chr(64 + (col-1)//26)}{chr(65 + (col-1)%26)}"
                    if cell_normalized not in found_elsewhere:
                        found_elsewhere[cell_normalized] = []
                    found_elsewhere[cell_normalized].append({
                        "sheet": sheet_name,
                        "row": row,
                        "col": col_letter,
                    })

    wb.close()
    return found_elsewhere


def _is_ignored(reg):
    """Retorna True se o registro deve ser ignorado conforme IGNORE_STATUS_VALUES."""
    if not IGNORE_STATUS_VALUES:
        return False
    ignored_lower = [v.lower() for v in IGNORE_STATUS_VALUES]
    return reg["status"].lower() in ignored_lower or reg["obs"].lower() in ignored_lower


def run_audit(pdf_path, excel_path):
    """Executa a auditoria e retorna os resultados."""
    accesses = extract_pdf_accesses(pdf_path)
    registry = load_excel_registry(excel_path)

    # Agrupar acessos por ID (um ID pode ter acessado em vários dias)
    access_by_id = defaultdict(list)
    for acc in accesses:
        access_by_id[acc["id"]].append(acc)

    # IDs únicos que acessaram
    unique_ids = set(access_by_id.keys())

    results = {
        "irregular": [],       # Acessos indevidos
        "not_found": [],       # IDs no PDF sem cadastro na planilha
        "regular": [],         # Acessos regulares (ativos, em dia)
        "summary": {},
    }

    for id_val in sorted(unique_ids):
        access_dates = access_by_id[id_val]

        if id_val not in registry:
            results["not_found"].append({
                "id": id_val,
                "access_dates": [a["date_str"] for a in access_dates],
                "access_count": len(access_dates),
            })
            continue

        reg = registry[id_val]

        # Aplica filtro de valores ignorados (configurável)
        if _is_ignored(reg):
            continue

        # Se está Ativo e em dia, é acesso regular
        if reg["status"].lower() == "ativo":
            results["regular"].append({
                "id": id_val,
                "nome": reg["nome"],
                "status": reg["status"],
                "obs": reg["obs"],
                "access_count": len(access_dates),
            })
            continue

        # Status Inativo — verificar se acessou fora do prazo
        data_termino = reg["data_termino"]
        irregular_dates = []

        for acc in access_dates:
            if data_termino is None:
                # Sem data término definida, considerar irregular
                irregular_dates.append(acc["date_str"])
            elif isinstance(data_termino, datetime):
                if acc["date"] > data_termino:
                    irregular_dates.append(acc["date_str"])
            else:
                # Tenta converter se for string
                try:
                    dt = datetime.strptime(str(data_termino), "%d/%m/%Y")
                    if acc["date"] > dt:
                        irregular_dates.append(acc["date_str"])
                except (ValueError, TypeError):
                    irregular_dates.append(acc["date_str"])

        if irregular_dates:
            results["irregular"].append({
                "id": id_val,
                "nome": reg["nome"],
                "email": reg["email"],
                "status": reg["status"],
                "obs": reg["obs"],
                "data_termino": data_termino.strftime("%d/%m/%Y") if isinstance(data_termino, datetime) else str(data_termino or "N/A"),
                "access_dates": irregular_dates,
                "access_count": len(irregular_dates),
                "total_accesses": len(access_dates),
            })

    # Busca global para IDs não encontrados na aba principal
    if results["not_found"]:
        missing_ids_set = {item["id"] for item in results["not_found"]}
        found_elsewhere = search_all_sheets(excel_path, missing_ids_set)
        for item in results["not_found"]:
            if item["id"] in found_elsewhere:
                item["found_in"] = found_elsewhere[item["id"]]

    results["summary"] = {
        "total_acessos_pdf": len(accesses),
        "ids_unicos_pdf": len(unique_ids),
        "acessos_regulares": len(results["regular"]),
        "acessos_irregulares": len(results["irregular"]),
        "ids_nao_encontrados": len(results["not_found"]),
    }

    return results


def export_report(results, output_path):
    """Gera relatório Excel com os resultados."""
    wb = openpyxl.Workbook()

    # Estilos
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    irregular_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    not_found_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    regular_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    def style_header(ws, cols):
        for col_idx, title in enumerate(cols, 1):
            cell = ws.cell(1, col_idx, title)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border

    # === Aba Resumo ===
    ws_resumo = wb.active
    ws_resumo.title = "Resumo"
    s = results["summary"]

    ws_resumo.cell(1, 1, "Auditoria de Acessos").font = Font(bold=True, size=14)
    ws_resumo.cell(2, 1, f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    ws_resumo.cell(4, 1, "Métrica").font = Font(bold=True)
    ws_resumo.cell(4, 2, "Valor").font = Font(bold=True)

    metrics = [
        ("Total de acessos no PDF", s["total_acessos_pdf"]),
        ("IDs únicos no PDF", s["ids_unicos_pdf"]),
        ("Acessos regulares (Ativos)", s["acessos_regulares"]),
        ("Acessos IRREGULARES (Inativos)", s["acessos_irregulares"]),
        ("IDs não encontrados na planilha", s["ids_nao_encontrados"]),
    ]
    for i, (label, val) in enumerate(metrics, 5):
        ws_resumo.cell(i, 1, label)
        cell = ws_resumo.cell(i, 2, val)
        if "IRREGULAR" in label:
            cell.fill = irregular_fill
            cell.font = Font(bold=True, color="9C0006")

    ws_resumo.column_dimensions["A"].width = 40
    ws_resumo.column_dimensions["B"].width = 15

    # === Aba Acessos Irregulares ===
    ws_irreg = wb.create_sheet("Acessos Irregulares")
    cols_irreg = ["ID", "Nome", "E-mail", "Status", "OBS", "Data Término", "Datas de Acesso Irregular", "Qtd Acessos Irregulares"]
    style_header(ws_irreg, cols_irreg)

    for i, item in enumerate(results["irregular"], 2):
        ws_irreg.cell(i, 1, item["id"]).border = thin_border
        ws_irreg.cell(i, 2, item["nome"]).border = thin_border
        ws_irreg.cell(i, 3, item["email"]).border = thin_border
        ws_irreg.cell(i, 4, item["status"]).border = thin_border
        ws_irreg.cell(i, 5, item["obs"]).border = thin_border
        ws_irreg.cell(i, 6, item["data_termino"]).border = thin_border
        ws_irreg.cell(i, 7, ", ".join(item["access_dates"])).border = thin_border
        ws_irreg.cell(i, 8, item["access_count"]).border = thin_border
        for col in range(1, 9):
            ws_irreg.cell(i, col).fill = irregular_fill

    for col_letter, width in [("A", 14), ("B", 35), ("C", 35), ("D", 10), ("E", 15), ("F", 14), ("G", 50), ("H", 12)]:
        ws_irreg.column_dimensions[col_letter].width = width

    # === Aba IDs Não Encontrados na Aba Principal ===
    ws_nf = wb.create_sheet("IDs Não Encontrados")
    cols_nf = ["ID", "Datas de Acesso", "Qtd Acessos", "Localizado em (outras abas)"]
    style_header(ws_nf, cols_nf)

    for i, item in enumerate(results["not_found"], 2):
        ws_nf.cell(i, 1, item["id"]).border = thin_border
        ws_nf.cell(i, 2, ", ".join(item["access_dates"])).border = thin_border
        ws_nf.cell(i, 3, item["access_count"]).border = thin_border
        # Mostra onde foi encontrado em outras abas
        locations = item.get("found_in", [])
        if locations:
            loc_strs = [f"aba '{loc['sheet']}', linha {loc['row']} coluna {loc['col']}" for loc in locations]
            ws_nf.cell(i, 4, "; ".join(loc_strs)).border = thin_border
        else:
            ws_nf.cell(i, 4, "Não localizado em nenhuma aba").border = thin_border
        for col in range(1, 5):
            ws_nf.cell(i, col).fill = not_found_fill

    ws_nf.column_dimensions["A"].width = 14
    ws_nf.column_dimensions["B"].width = 60
    ws_nf.column_dimensions["C"].width = 12
    ws_nf.column_dimensions["D"].width = 60

    # === Aba Acessos Regulares ===
    ws_reg = wb.create_sheet("Acessos Regulares")
    cols_reg = ["ID", "Nome", "Status", "OBS", "Qtd Acessos"]
    style_header(ws_reg, cols_reg)

    for i, item in enumerate(results["regular"], 2):
        ws_reg.cell(i, 1, item["id"]).border = thin_border
        ws_reg.cell(i, 2, item["nome"]).border = thin_border
        ws_reg.cell(i, 3, item["status"]).border = thin_border
        ws_reg.cell(i, 4, item["obs"]).border = thin_border
        ws_reg.cell(i, 5, item["access_count"]).border = thin_border
        for col in range(1, 6):
            ws_reg.cell(i, col).fill = regular_fill

    for col_letter, width in [("A", 14), ("B", 35), ("C", 10), ("D", 15), ("E", 12)]:
        ws_reg.column_dimensions[col_letter].width = width

    wb.save(output_path)
    wb.close()


class AuditApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Access Audit Tool")
        self.root.geometry("700x520")
        self.root.resizable(False, False)

        # Variáveis
        self.pdf_path = tk.StringVar()
        self.excel_path = tk.StringVar()

        # Auto-detectar arquivos
        pdf_default, excel_default = find_default_files()
        if pdf_default:
            self.pdf_path.set(str(pdf_default))
        if excel_default:
            self.excel_path.set(str(excel_default))

        self._build_ui()

    def _build_ui(self):
        # Título
        title_frame = tk.Frame(self.root, bg="#2F5496", height=60)
        title_frame.pack(fill="x")
        title_frame.pack_propagate(False)
        tk.Label(
            title_frame, text="Access Audit Tool",
            font=("Segoe UI", 16, "bold"), fg="white", bg="#2F5496"
        ).pack(expand=True)

        # Frame principal
        main = tk.Frame(self.root, padx=20, pady=15)
        main.pack(fill="both", expand=True)

        # PDF
        tk.Label(main, text="Relatório PDF:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        pdf_frame = tk.Frame(main)
        pdf_frame.pack(fill="x", pady=(2, 10))
        tk.Entry(pdf_frame, textvariable=self.pdf_path, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(pdf_frame, text="Procurar", command=self._browse_pdf, width=10).pack(side="right", padx=(5, 0))

        # Excel
        tk.Label(main, text="Planilha de Cadastro:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        excel_frame = tk.Frame(main)
        excel_frame.pack(fill="x", pady=(2, 10))
        tk.Entry(excel_frame, textvariable=self.excel_path, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        tk.Button(excel_frame, text="Procurar", command=self._browse_excel, width=10).pack(side="right", padx=(5, 0))

        # Separador
        ttk.Separator(main).pack(fill="x", pady=10)

        # Botão processar
        self.btn_process = tk.Button(
            main, text="Processar Auditoria", font=("Segoe UI", 12, "bold"),
            bg="#2F5496", fg="white", height=2, command=self._process,
            activebackground="#1B3A6B", activeforeground="white",
        )
        self.btn_process.pack(fill="x", pady=5)

        # Progresso
        self.progress = ttk.Progressbar(main, mode="indeterminate")
        self.progress.pack(fill="x", pady=5)

        # Status
        self.status_var = tk.StringVar(value="Selecione os arquivos e clique em Processar.")
        tk.Label(main, textvariable=self.status_var, font=("Segoe UI", 9), fg="#555").pack(anchor="w", pady=5)

        # Resultado
        self.result_text = tk.Text(main, height=10, font=("Consolas", 9), state="disabled", bg="#F5F5F5")
        self.result_text.pack(fill="both", expand=True)

    def _browse_pdf(self):
        path = filedialog.askopenfilename(
            initialdir=str(get_app_dir()), title="Selecione o relatório PDF",
            filetypes=[("PDF", "*.pdf")],
        )
        if path:
            self.pdf_path.set(path)

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            initialdir=str(get_app_dir()), title="Selecione a planilha de cadastro",
            filetypes=[("Excel", "*.xlsx")],
        )
        if path:
            self.excel_path.set(path)

    def _process(self):
        pdf = self.pdf_path.get().strip()
        excel = self.excel_path.get().strip()

        if not pdf or not os.path.exists(pdf):
            messagebox.showerror("Erro", "Arquivo PDF não encontrado.")
            return
        if not excel or not os.path.exists(excel):
            messagebox.showerror("Erro", "Arquivo Excel não encontrado.")
            return

        self.btn_process.config(state="disabled")
        self.progress.start(10)
        self.status_var.set("Processando...")

        thread = threading.Thread(target=self._run_audit, args=(pdf, excel), daemon=True)
        thread.start()

    def _run_audit(self, pdf_path, excel_path):
        try:
            results = run_audit(pdf_path, excel_path)

            # Gerar nome do relatório baseado no PDF
            pdf_name = Path(pdf_path).stem
            output_name = f"Auditoria_{pdf_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            output_path = get_app_dir() / output_name
            export_report(results, str(output_path))

            self.root.after(0, self._show_results, results, str(output_path))
        except Exception as e:
            self.root.after(0, self._show_error, str(e))

    def _show_results(self, results, output_path):
        self.progress.stop()
        self.btn_process.config(state="normal")

        s = results["summary"]
        self.status_var.set(f"Concluído! Relatório salvo em: {Path(output_path).name}")

        self.result_text.config(state="normal")
        self.result_text.delete("1.0", "end")

        lines = [
            f"{'='*55}",
            f"  RESULTADO DA AUDITORIA",
            f"{'='*55}",
            f"",
            f"  Total de acessos no PDF:        {s['total_acessos_pdf']}",
            f"  IDs únicos:                     {s['ids_unicos_pdf']}",
            f"  Acessos regulares:              {s['acessos_regulares']}",
            f"  ACESSOS IRREGULARES:            {s['acessos_irregulares']}",
            f"  IDs não encontrados:            {s['ids_nao_encontrados']}",
            f"",
        ]

        if results["irregular"]:
            lines.append(f"  --- IDs com Acesso Irregular ---")
            for item in results["irregular"]:
                lines.append(f"  {item['id']} | {item['nome'][:30]}")
                lines.append(f"    Término: {item['data_termino']} | OBS: {item['obs']}")
                lines.append(f"    Acessou em: {', '.join(item['access_dates'][:5])}")
                if len(item["access_dates"]) > 5:
                    lines.append(f"    ... e mais {len(item['access_dates'])-5} dias")
                lines.append("")

        if results["not_found"]:
            lines.append(f"  --- IDs Não Encontrados na Aba Principal ---")
            for item in results["not_found"]:
                locations = item.get("found_in", [])
                if locations:
                    loc_strs = [f"aba '{loc['sheet']}', linha {loc['row']} col {loc['col']}" for loc in locations]
                    lines.append(f"  {item['id']} ({item['access_count']} acessos)")
                    lines.append(f"    Localizado em: {'; '.join(loc_strs)}")
                else:
                    lines.append(f"  {item['id']} ({item['access_count']} acessos)")
                    lines.append(f"    Não localizado em nenhuma aba")

        lines.append(f"\n  Relatório completo salvo em:")
        lines.append(f"  {output_path}")

        self.result_text.insert("1.0", "\n".join(lines))
        self.result_text.config(state="disabled")

        # Abrir pasta do relatório
        os.startfile(output_path)

    def _show_error(self, error_msg):
        self.progress.stop()
        self.btn_process.config(state="normal")
        self.status_var.set("Erro ao processar.")
        messagebox.showerror("Erro", f"Falha ao processar:\n{error_msg}")


def main():
    root = tk.Tk()
    app = AuditApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
