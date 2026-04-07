import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import mysql.connector
import pandas as pd
import re
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# Configurações do Banco de Dados
DB_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '123456',
    'database': 'automatic_bom',
    'port': 3306
}

class BomAutomationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AGL BOM Automation System")
        self.root.geometry("850x650")

        # Configurando as Abas
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill='both', expand=True)

        self.tab_operation = ttk.Frame(self.notebook)
        self.tab_add = ttk.Frame(self.notebook)
        self.tab_view = ttk.Frame(self.notebook)

        self.notebook.add(self.tab_operation, text="1. Operação (Gerar BOM)")
        self.notebook.add(self.tab_add, text="2. Cadastrar Componente")
        self.notebook.add(self.tab_view, text="3. Banco de Dados")

        self.setup_operation_tab()
        self.setup_add_tab()
        self.setup_view_tab()

    def get_db_connection(self):
        try:
            return mysql.connector.connect(**DB_CONFIG)
        except mysql.connector.Error as err:
            messagebox.showerror("Erro de Conexão", f"Não foi possível conectar ao banco:\n{err}")
            return None

    # ==========================================
    # ABA 1: OPERAÇÃO (GERAR BOM FORMATADA)
    # ==========================================
    def setup_operation_tab(self):
        frame = ttk.LabelFrame(self.tab_operation, text=" Importar Pré-BOM e Gerar BOM Oficial ", padding=20)
        frame.pack(pady=20, padx=40, fill="both", expand=True)

        # 1. Selecionar Pré-BOM
        ttk.Label(frame, text="1. Selecione o arquivo da Pré-BOM (CSV ou Excel):").pack(pady=(10, 0))
        self.filepath_var = tk.StringVar()
        file_entry = ttk.Entry(frame, textvariable=self.filepath_var, width=60, state='readonly')
        file_entry.pack(pady=5)
        ttk.Button(frame, text="Procurar Pré-BOM", command=self.browse_pre_bom).pack(pady=5)

        # 2. Selecionar Template Oficial
        ttk.Label(frame, text="2. Selecione o Template Oficial (Excel):").pack(pady=(20, 0))
        self.templatepath_var = tk.StringVar()
        template_entry = ttk.Entry(frame, textvariable=self.templatepath_var, width=60, state='readonly')
        template_entry.pack(pady=5)
        ttk.Button(frame, text="Procurar Template", command=self.browse_template).pack(pady=5)

        # Botão Gerar
        btn_generate = ttk.Button(frame, text="Gerar BOM Formatada", command=self.generate_bom)
        btn_generate.pack(pady=30)

    def browse_pre_bom(self):
        filepath = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx"), ("CSV Files", "*.csv")])
        if filepath:
            self.filepath_var.set(filepath)

    def browse_template(self):
        filepath = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
        if filepath:
            self.templatepath_var.set(filepath)

    def process_ref_des(self, raw_string):
        """Limpa e padroniza a string de designators separando por vírgula e espaço"""
        if pd.isna(raw_string): return ""
        parts = re.split(r'[,:; ]+', str(raw_string))
        return ", ".join(filter(None, parts))

    def generate_bom(self):
        pre_bom_path = self.filepath_var.get()
        template_path = self.templatepath_var.get()

        if not pre_bom_path or not template_path:
            messagebox.showwarning("Aviso", "Por favor, selecione os arquivos da Pré-BOM e do Template.")
            return

        conn = self.get_db_connection()
        if not conn: return

        try:
            # Lendo a pré-BOM com Pandas
            if pre_bom_path.endswith('.csv'):
                pre_bom = pd.read_csv(pre_bom_path, header=None, names=['AGL_PN', 'Designator'])
            else:
                pre_bom = pd.read_excel(pre_bom_path, header=None, names=['AGL_PN', 'Designator'])

            cursor = conn.cursor(dictionary=True)
            
            # Carregando o Template Oficial (Excel) com openpyxl
            wb = load_workbook(template_path)
            ws = wb.active # Pega a planilha ativa do template

            # Configurando os alinhamentos
            center_align = Alignment(horizontal='center', vertical='center')
            left_align = Alignment(horizontal='left', vertical='center')
            wrap_center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

            # Agora os dados começam na linha 15
            start_row = 15 
            row_offset = 0 # Contador para garantir numeração sequencial dos itens

            for index, row in pre_bom.iterrows():
                raw_pn = row['AGL_PN']
                raw_designator = row['Designator']

                # Pular apenas se a linha do CSV estiver completamente vazia
                if pd.isna(raw_pn) and pd.isna(raw_designator):
                    continue

                clean_designator = self.process_ref_des(raw_designator)
                
                pn_display = ""
                db_comp = None

                # Verifica se há algum PN preenchido na linha
                if pd.notna(raw_pn) and str(raw_pn).strip() != "":
                    try:
                        pn_int = int(float(str(raw_pn).strip()))
                        pn_display = pn_int
                        
                        # Busca no banco apenas se for um número válido
                        cursor.execute("SELECT * FROM components WHERE agl_pn = %s", (pn_int,))
                        db_comp = cursor.fetchone()
                    except ValueError:
                        # Se não for número (ex: texto solto), exibe como estava, mas não busca no banco
                        pn_display = str(raw_pn).strip()

                current_row = start_row + row_offset

                # Fórmula em inglês que será traduzida automaticamente pelo Excel para o português.
                excel_formula = f'=IF(LEN(J{current_row}), (SUM(LEN(J{current_row})-LEN(SUBSTITUTE(J{current_row}," ",""))+1)), "")'

                # Estrutura a linha que será injetada
                row_data = {
                    2: row_offset + 1,          # Coluna B - # Item (agora é sequencial e não falha)
                    3: pn_display,              # Coluna C - AGL P/N (Preservado, mesmo se não existir no BD)
                    4: db_comp['description'] if db_comp else '',  # Coluna D - Description
                    5: '',                      # Coluna E - Manufacturer
                    6: '',                      # Coluna F - Manufacturer P/N
                    7: '',                      # Coluna G - Alternative Manufacturer
                    8: '',                      # Coluna H - Alternative Manufacturer P/N
                    9: excel_formula,           # Coluna I - Quantity (Fórmula Dinâmica)
                    10: clean_designator,       # Coluna J - Designator (Sempre preservado!)
                    11: db_comp['package'] if db_comp else '',     # Coluna K - Package
                    12: db_comp['lead_number'] if db_comp else '', # Coluna L - Lead Number
                    13: '',                     # Coluna M - Side
                    14: db_comp['comp_type'] if db_comp else '',   # Coluna N - Type
                    15: db_comp['marking'] if db_comp else '',     # Coluna O - Marking
                    16: db_comp['packaging'] if db_comp else '',   # Coluna P - Packaging
                    17: '',                     # Coluna Q - Check Box
                    19: ''                      # Coluna S - Note
                }

                # Preenche a célula e aplica o alinhamento
                for col_idx, value in row_data.items():
                    cell = ws.cell(row=current_row, column=col_idx)
                    cell.value = value
                    
                    # Aplicação condicional de alinhamento
                    if col_idx == 4:
                        cell.alignment = left_align
                    elif col_idx == 10:
                        cell.alignment = wrap_center_align
                    else:
                        cell.alignment = center_align
                
                # Incrementa o contador de linhas preenchidas
                row_offset += 1 

            # Padrão de nomenclatura: AGL-BOM-DDMMYYYY-XXXXXX-001-A.xlsx
            today_str = datetime.now().strftime("%d%m%Y")
            default_filename = f"AGL-BOM-{today_str}-XXXXXX-001-A.xlsx"
            
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                initialfile=default_filename,
                filetypes=[("Excel Files", "*.xlsx")]
            )

            if save_path:
                wb.save(save_path)
                messagebox.showinfo("Sucesso", "BOM formatada gerada com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro de Processamento", f"Ocorreu um erro ao gerar a BOM:\n{e}")
        finally:
            if conn.is_connected():
                cursor.close()
                conn.close()
                         
    # ==========================================
    # ABA 2: CADASTRAR COMPONENTE
    # ==========================================
    def setup_add_tab(self):
        frame = ttk.Frame(self.tab_add, padding=20)
        frame.pack(fill="both", expand=True)

        fields = [
            ("Código (AGL P/N):", "agl_pn"),
            ("Descrição:", "description"),
            ("Package:", "package"),
            ("Lead Number:", "lead_number"),
            ("Marking:", "marking")
        ]

        self.entries = {}
        for i, (label_text, key) in enumerate(fields):
            ttk.Label(frame, text=label_text).grid(row=i, column=0, sticky=tk.W, pady=5, padx=5)
            entry = ttk.Entry(frame, width=40)
            entry.grid(row=i, column=1, pady=5, padx=5)
            self.entries[key] = entry

        # Type Dropdown
        ttk.Label(frame, text="Type:").grid(row=5, column=0, sticky=tk.W, pady=5, padx=5)
        self.type_combo = ttk.Combobox(frame, values=["SMD", "THT"], width=37, state="readonly")
        self.type_combo.grid(row=5, column=1, pady=5, padx=5)

        # Packaging Dropdown
        ttk.Label(frame, text="Packaging:").grid(row=6, column=0, sticky=tk.W, pady=5, padx=5)
        pack_options = ["TAPE", "TRAY", "STICK", "AMMO BOX", "BULK", "TAPE/TRAY", "TAPE/STICK", "TRAY/STICK"]
        self.pack_combo = ttk.Combobox(frame, values=pack_options, width=37, state="readonly")
        self.pack_combo.grid(row=6, column=1, pady=5, padx=5)

        btn_save = ttk.Button(frame, text="Salvar Componente", command=self.save_component)
        btn_save.grid(row=7, column=1, sticky=tk.E, pady=20)

    def save_component(self):
        data = {k: v.get() for k, v in self.entries.items()}
        data['comp_type'] = self.type_combo.get()
        data['packaging'] = self.pack_combo.get()

        if not data['agl_pn'] or not data['agl_pn'].isdigit():
            messagebox.showerror("Erro", "O Código (AGL P/N) deve conter apenas números inteiros.")
            return

        conn = self.get_db_connection()
        if not conn: return

        try:
            cursor = conn.cursor()
            sql = """INSERT INTO components (agl_pn, description, package, lead_number, comp_type, marking, packaging)
                     VALUES (%s, %s, %s, %s, %s, %s, %s)
                     ON DUPLICATE KEY UPDATE 
                     description=VALUES(description), package=VALUES(package), lead_number=VALUES(lead_number),
                     comp_type=VALUES(comp_type), marking=VALUES(marking), packaging=VALUES(packaging)"""
            
            val = (data['agl_pn'], data['description'], data['package'], 
                   data['lead_number'] or None, data['comp_type'], data['marking'], data['packaging'])
            
            cursor.execute(sql, val)
            conn.commit()
            messagebox.showinfo("Sucesso", "Componente salvo/atualizado com sucesso!")
            
            for entry in self.entries.values(): entry.delete(0, tk.END)
            self.type_combo.set('')
            self.pack_combo.set('')
            self.refresh_treeview()
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar: {e}")
        finally:
            if conn.is_connected():
                cursor.close()
                conn.close()

    # ==========================================
    # ABA 3: VISUALIZAR E EDITAR BANCO DE DADOS
    # ==========================================
    def setup_view_tab(self):
        frame = ttk.Frame(self.tab_view, padding=10)
        frame.pack(fill="both", expand=True)

        columns = ("agl_pn", "description", "package", "lead_number", "comp_type", "marking", "packaging")
        self.tree = ttk.Treeview(frame, columns=columns, show="headings")
        
        headers = ["Código", "Descrição", "Package", "Lead Num", "Type", "Marking", "Packaging"]
        for col, head in zip(columns, headers):
            self.tree.heading(col, text=head)
            self.tree.column(col, width=100)
        
        self.tree.column("description", width=200)

        scrollbar = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        btn_frame = ttk.Frame(self.tab_view)
        btn_frame.pack(fill="x", padx=10, pady=10)

        btn_refresh = ttk.Button(btn_frame, text="Atualizar Lista", command=self.refresh_treeview)
        btn_refresh.pack(side=tk.LEFT, padx=5)

        btn_delete = ttk.Button(btn_frame, text="Excluir Selecionado", command=self.delete_component)
        btn_delete.pack(side=tk.RIGHT, padx=5)

        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_change)

    def on_tab_change(self, event):
        selected_tab = event.widget.select()
        tab_text = event.widget.tab(selected_tab, "text")
        if "Banco de Dados" in tab_text:
            self.refresh_treeview()

    def refresh_treeview(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        conn = self.get_db_connection()
        if not conn: return

        try:
            cursor = conn.cursor(dictionary=True)
            cursor.execute("SELECT * FROM components")
            for row in cursor.fetchall():
                self.tree.insert("", tk.END, values=(
                    row['agl_pn'], row['description'], row['package'], 
                    row['lead_number'], row['comp_type'], row['marking'], row['packaging']
                ))
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao buscar dados: {e}")
        finally:
            if conn.is_connected():
                cursor.close()
                conn.close()

    def delete_component(self):
        selected = self.tree.selection()
        if not selected: return

        if messagebox.askyesno("Confirmar", "Deseja realmente excluir este componente?"):
            conn = self.get_db_connection()
            if not conn: return
            
            try:
                cursor = conn.cursor()
                for item in selected:
                    item_values = self.tree.item(item, "values")
                    pn = item_values[0]
                    cursor.execute("DELETE FROM components WHERE agl_pn = %s", (pn,))
                conn.commit()
                self.refresh_treeview()
                messagebox.showinfo("Sucesso", "Componente excluído.")
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao excluir: {e}")
            finally:
                if conn.is_connected():
                    cursor.close()
                    conn.close()

if __name__ == "__main__":
    root = tk.Tk()
    app = BomAutomationApp(root)
    root.mainloop()