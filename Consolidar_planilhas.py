import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
import os
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

class ExcelConsolidator:
    def __init__(self, root):
        self.root = root
        self.root.title("Consolidar Planilhas Excel")
        self.root.configure(background='green')
        
        # Definindo estilos
        style = ttk.Style()
        style.configure("TFrame", background="green")
        style.configure("TLabel", background="green", foreground="black", font=("Helvetica", 10))
        style.configure("Bold.TLabel", background="green", foreground="black", font=("Helvetica", 14, "bold"))
        style.configure("TButton", background="white", foreground="black", font=("Helvetica", 10, "bold"))
        style.configure("TCheckbutton", background="green", foreground="black", font=("Helvetica", 10, "bold"))

        # Frame para o título
        self.title_frame = ttk.Frame(root)
        self.title_frame.pack(pady=10)
        
        self.label_title = ttk.Label(self.title_frame, text="Consolidar Planilhas Excel",style="Bold.TLabel")
        self.label_title.pack()

        # Frame para seleção de arquivos
        self.file_frame = ttk.Frame(root)
        self.file_frame.pack(pady=10, padx=10)

        self.label = ttk.Label(self.file_frame, text="Selecione os arquivos Excel:")
        self.label.pack(anchor=tk.W, pady=5)
        
        self.select_button = ttk.Button(self.file_frame, text="Selecionar Arquivos", command=self.select_files)
        self.select_button.pack(anchor=tk.W, pady=5)
        
        self.files_listbox = tk.Listbox(self.file_frame, selectmode=tk.MULTIPLE, width=50, height=10)
        self.files_listbox.pack(pady=5)
        
        # Frame para seleção de colunas e consolidação
        self.action_frame = ttk.Frame(root)
        self.action_frame.pack(pady=10, padx=10)

        self.column_select_button = ttk.Button(self.action_frame, text="Selecionar Colunas", command=self.select_columns)
        self.column_select_button.pack(pady=5)
        
        self.consolidate_button = ttk.Button(self.action_frame, text="Consolidar", command=self.consolidate_files)
        self.consolidate_button.pack(pady=5)
        
        self.files = []
        self.columns_to_keep = []

    def select_files(self):
        self.files = filedialog.askopenfilenames(filetypes=[("Excel files", "*.xlsx *.xls")])
        self.files_listbox.delete(0, tk.END)
        for file in self.files:
            self.files_listbox.insert(tk.END, file)
    
    def select_columns(self):
        column_window = tk.Toplevel(self.root)
        column_window.title("Selecionar Colunas")
        column_window.configure(background='green')

        ttk.Label(column_window, text="Selecione as colunas desejadas:", style="TLabel").pack(pady=10)
        
        self.columns_to_keep = []  
        self.column_checkboxes = []
        
        for file in self.files:
            try:
                df = pd.read_excel(file, sheet_name=0, header=0)
                for column in df.columns:
                    if column not in self.columns_to_keep:
                        self.columns_to_keep.append(column)
                        var = tk.BooleanVar(value=True)
                        checkbox = ttk.Checkbutton(column_window, text=column, variable=var, style="TCheckbutton")
                        checkbox.pack(anchor=tk.W)
                        self.column_checkboxes.append((column, var))
            except Exception as e:
                messagebox.showerror("Erro", f"Erro ao ler o arquivo: {file}")
                return
        
        ttk.Button(column_window, text="Confirmar", command=column_window.destroy, style="TButton").pack(pady=10)
        
    def consolidate_files(self):
        if not self.files:
            messagebox.showerror("Erro", "Nenhum arquivo selecionado")
            return
        
        if not self.columns_to_keep:
            messagebox.showerror("Erro", "Nenhuma coluna selecionada")
            return
        
        dataframes = []
        invalid_files = []
        
        for file in self.files:
            if not file.endswith(('.xlsx', '.xls')) or not os.path.isfile(file):
                invalid_files.append(file)
                continue
            try:
                df = pd.read_excel(file, sheet_name=0, header=0)
                filtered_df = self.filter_columns(df)
                if not filtered_df.empty:
                    dataframes.append(filtered_df)
            except Exception as e:
                invalid_files.append(file)
        
        if invalid_files:
            messagebox.showerror("Erro", f"Erro ao ler os seguintes arquivos: {', '.join(invalid_files)}")
        
        if dataframes:
            consolidated_df = pd.concat(dataframes, ignore_index=True)
            initial_count = len(consolidated_df)
            consolidated_df.drop_duplicates(inplace=True)  # Removendo duplicados
            final_count = len(consolidated_df)
            duplicates_removed = initial_count - final_count
            
            save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx *.xls")])
            if save_path:
                try:
                    consolidated_df.to_excel(save_path, index=False)
                    self.apply_header_style(save_path)
                    messagebox.showinfo("Sucesso", f"Planilhas consolidadas com sucesso! {duplicates_removed} itens duplicados foram removidos.")
                    
                    os.startfile(save_path)
                    
                    continue_consolidating = messagebox.askyesno("Continuar?", "Deseja consolidar mais planilhas?")
                    if continue_consolidating:
                        self.files_listbox.delete(0, tk.END)
                    else:
                        self.root.destroy()
                except Exception as e:
                    messagebox.showerror("Erro", f"Erro ao salvar o arquivo: {e}")
        else:
            messagebox.showinfo("Aviso", "Nenhum arquivo válido foi encontrado para consolidação.")

    def filter_columns(self, df):
        columns_to_keep = [column for column, var in self.column_checkboxes if var.get()]
        filtered_df = df.loc[:, df.columns.intersection(columns_to_keep)]
        return filtered_df

    def apply_header_style(self, filepath):
        workbook = load_workbook(filepath)
        worksheet = workbook.active

        header_fill = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")

        for cell in worksheet[1]:
            cell.fill = header_fill

        workbook.save(filepath)

if __name__ == "__main__":
    root = tk.Tk()
    
    # Estilizando botões em negrito e com fundo branco
    style = ttk.Style(root)
    style.configure("Bold.TButton", font=("Helvetica", 10, "bold"), background="white", foreground="black")
    
    app = ExcelConsolidator(root)
    root.mainloop()
