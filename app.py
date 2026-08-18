import customtkinter as ctk
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from tkinter.ttk import *
from tkinter import *
import os
import sys
import re
import openpyxl
from docx import Document
from collections import Counter



    #=======================================FUNÇÃO IMPORTAR ARQUIVOS=======================================#
    
    
def janela_importar():
    janelaImportar = ctk.CTkToplevel()
    janelaImportar.title("Sistema de Filtros - Importar Arquivos")
    janelaImportar.geometry("400x350")
    janelaImportar.grab_set()

    lb_info = ctk.CTkLabel(janelaImportar, text="Selecione um arquivo Excel e um Word para comparar", font=('Calibri', 14, 'bold'))
    lb_info.pack(pady=10)

    excel_path = tk.StringVar()
    word_path = tk.StringVar()

    def selecionar_excel():
        caminho = tk.filedialog.askopenfilename(title="Selecione o arquivo Excel", filetypes=[("Excel files", "*.xlsx")])
        if caminho:
            excel_path.set(caminho)

    def selecionar_word():
        caminho = tk.filedialog.askopenfilename(title="Selecione o arquivo Word", filetypes=[("Word files", "*.docx")])
        if caminho:
            word_path.set(caminho)

    btn_excel = ctk.CTkButton(janelaImportar, text="Selecionar Excel (.xlsx)", command=selecionar_excel)
    btn_excel.pack(pady=5)
    lb_excel = ctk.CTkLabel(janelaImportar, textvariable=excel_path)
    lb_excel.pack(pady=2)

    btn_word = ctk.CTkButton(janelaImportar, text="Selecionar Word (.docx)", command=selecionar_word)
    btn_word.pack(pady=5)
    lb_word = ctk.CTkLabel(janelaImportar, textvariable=word_path)
    lb_word.pack(pady=2)



    def comparar_arquivos():
        excel_file = excel_path.get()
        word_file = word_path.get()
        if not excel_file or not word_file:
            messagebox.showwarning("Atenção", "Selecione ambos os arquivos antes de comparar.")
            return
        try:
            # Lê todo o texto do Word
            doc = Document(word_file)
            texto_word = " ".join([p.text for p in doc.paragraphs if p.text.strip()])

            # 1) Captura a data do DODF
            padrao_data = r"DODF\s*([^\s,]+)\s*,\s*([0-9]{2}/[0-9]{2}/[0-9]{4})"
            match_data = re.search(padrao_data, texto_word, re.IGNORECASE)
            if match_data:
                num_dodf = match_data.group(1)
                data_dodf = match_data.group(2).strip()
            else:
                messagebox.showerror("Erro", "Ajuste o cabeçalho.")
                return

            # 2) Captura EXONERAR e NOMEAR com SIGRH
            padrao = r"(EXONERAR|NOMEAR).*?([A-ZÀ-Ú\s\.]+).*?SIGRH\s*(\d+)"
            atos = re.findall(padrao, texto_word)

            # Monta dict por código
            movimentos = {}
            for acao, nome, codigo in atos:
                nome = nome.strip().title()
                if codigo not in movimentos:
                    movimentos[codigo] = {"exonerado": None, "nomeado": None, "data": data_dodf, "num_dodf": num_dodf}
                
                if acao == "EXONERAR":
                    movimentos[codigo]["exonerado"] = nome
                elif acao == "NOMEAR":
                    movimentos[codigo]["nomeado"] = nome

            # 3) Atualiza Excel
            wb = openpyxl.load_workbook(excel_file)
            ws = wb.active  # pega a primeira aba (ajuste se tiver mais)
            
            # Descobre as colunas importantes (ajuste os nomes conforme sua planilha)
            headers = {cell.value: idx for idx, cell in enumerate(ws[1], start=1)}
            col_codigo = headers.get("FUNCAO")  
            col_nome = headers.get("NOME")
            col_data = headers.get("DATA DODF")
            col_dodf = headers.get("DODF Nº")
            col_nomeado = headers.get("NOMEADO")

            if not (col_codigo and col_nome and col_data and col_dodf and col_nomeado):
                messagebox.showerror("Erro", "As colunas 'FUNCAO', 'NOME', 'DATA DODF', 'DODF Nº' e 'NOMEADO' não foram encontradas na planilha.")
                return
            
            all_codes = []
            for r in ws.iter_rows(min_row=2, min_col=col_codigo, max_col=col_codigo):
                val = r[0].value
                if val is None:
                    continue
                all_codes.append(str(val).strip())
                
            counts = Counter(all_codes)
            duplicates = [code for code, count in counts.items() if count > 1]
                
                
            # percorre a planilha
            codigos_concluidos = set()
            for row in ws.iter_rows(min_row=2):
                raw = row[col_codigo-1].value
                if raw is None:
                    continue
                codigo = str(raw).strip()
                
                if codigo in duplicates:
                    continue
                
                if codigo in movimentos:
                    mov = movimentos[codigo]
                
                
                    
                    # Caso tenha exonerado e nomeado
                    if mov["exonerado"] and mov["nomeado"]:
                        row[col_nome-1].value = mov["exonerado"]
                        row[col_nomeado-1].value = mov["nomeado"]
                
                # Só exonerado
                    elif mov["exonerado"] and not mov["nomeado"]:
                        row[col_nome-1].value = mov["exonerado"]
                        row[col_nomeado-1].value = "exonerado"  # ou "" se preferir vazio
                    
                    # Só nomeado
                    elif mov["nomeado"] and not mov["exonerado"]:
                        row[col_nomeado-1].value = mov["nomeado"]


                    # sempre atualizar data e dodf
                    row[col_dodf-1].value = mov["num_dodf"]
                    row[col_data-1].value = mov["data"]
                    
                    codigos_concluidos.add(codigo)

            wb.save(excel_file)
            
            for p in doc.paragraphs:
                match = re.search(r"SIGRH\s*(\d+)", p.text)
                if match:
                    codigo = match.group(1)
                    if codigo in codigos_concluidos and "[CONCLUÍDO]" not in p.text:
                        p.text += " [CONCLUÍDO]"
                        
            doc.save(word_file)
                        
            
            

            messagebox.showinfo("Sucesso", f"Planilha atualizada com {len(movimentos)} movimentações do DODF {data_dodf}.")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar arquivos:\n{e}")


    btn_comparar = ctk.CTkButton(janelaImportar, text="Comparar e Preencher", command=comparar_arquivos)
    btn_comparar.pack(pady=10)

        
    #=======================================FIM FUNÇÃO IMPORTAR ARQUIVOS=======================================#
    #==========================================================================================================#
    #=======================================CONFIGURAÇÃO JANELA PRINCIPAL======================================#
    
 
    lb_rodape = ctk.CTkLabel(janelaImportar, text="© 2025 julio.slima - SEEC", font=('Calibri', 10, 'italic'), text_color="#c0a50a")
    lb_rodape.pack(side="bottom", pady=(10, 0))
    
    def fechar_app():
        if messagebox.askokcancel("Sair", "Você tem certeza que deseja sair?"):
            janelaImportar.destroy()
            sys.exit()
    
    janelaImportar.protocol("WM_DELETE_WINDOW", fechar_app)

    
if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()
    janela_importar()
    root.mainloop()