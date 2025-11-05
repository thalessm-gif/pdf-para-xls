import pdfplumber
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

def importar_pdf():
    pdf_path = filedialog.askopenfilename(
        title="Selecione o arquivo PDF",
        filetypes=[("PDF files","*.pdf")]
    )

    if not pdf_path:
        return

    try:
        tabelas = []

        with pdfplumber.open(pdf_path) as pdf:
            for pagina in pdf.pages:
                tables = pagina.extract_tables({
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                    "intersection_tolerance": 5,
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "edge_min_length": 3
                })
                for table in tables:
                    tabelas.append(table)

        if len(tabelas) == 0:
            messagebox.showwarning("Aviso", "Nenhuma tabela encontrada no PDF.")
            return

        dataframes = []
        for i, tabela in enumerate(tabelas):
            if len(tabela) == 0:
                continue
            max_cols = max(len(linha) for linha in tabela)
            col_names = [f"Col_{j+1}" for j in range(max_cols)]
            nova_tabela = [linha + [""]*(max_cols - len(linha)) for linha in tabela]
            df = pd.DataFrame(nova_tabela, columns=col_names)
            dataframes.append(df)

        # adiciona linha separadora entre tabelas
        dfs_final = []
        for i, df in enumerate(dataframes):
            dfs_final.append(df)
            if i < len(dataframes) - 1:   # não coloca separador após a última
                separador = pd.DataFrame([[""] * len(df.columns)], columns=df.columns)
                dfs_final.append(separador)

        resultado = pd.concat(dfs_final, ignore_index=True)

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files","*.xlsx")],
            title="Salvar arquivo Excel"
        )

        if save_path:
            resultado.to_excel(save_path, index=False)
            messagebox.showinfo("Sucesso", "PDF convertido e salvo com sucesso!")

    except Exception as e:
        messagebox.showerror("Erro", str(e))

# GUI
root = tk.Tk()
root.title("PDF para Excel - Extração de Tabelas")

btn = tk.Button(root, text="Selecionar PDF e Converter", command=importar_pdf, width=30, height=2)
btn.pack(padx=20, pady=20)

root.mainloop()
