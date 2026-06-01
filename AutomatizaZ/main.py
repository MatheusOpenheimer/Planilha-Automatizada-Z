import pandas as pd
import tkinter as tk
from tkinter import filedialog
from openpyxl import load_workbook
import win32com.client as win32
import os
import sys

caminho_planilha = ""
caminho_forms = ""

def caminho_recurso(relativo):
    return os.path.join(os.path.abspath("."), relativo)

def select_origem():
    global caminho_forms

    caminho_forms = filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx")])
    campo_origem.config(text=f"ORIGEM:\n{caminho_forms}")

def select_destino():
    global caminho_planilha

    caminho_planilha = filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx")])
    campo_destino.configure(text=f"DESTINO:\n{caminho_planilha}")

def execute():
    origem = pd.read_excel(caminho_forms)
    excel = win32.Dispatch("Excel.Application")
    excel.Visible = True

    destino = excel.Workbooks.Open(caminho_planilha)

    if "gestores" in caminho_forms.lower(): #or gestores se der erro
        print("PLANILHA GESTOR")
        aba = destino.Worksheets("Lançamento Gestores")
        coluna_inicial_aba_destino = 8 #COLUNA QUE SE INICIA O PREENCHIMENTO NO DESTINO
        questoes = 33
    else:
        print("NÂO")
        aba = destino.Worksheets("Lançamento")
        coluna_inicial_aba_destino = 14 #COLUNA QUE SE INICIA O PREENCHIMENTO NO DESTINO
        questoes = 28

    coluna_inicial = 11 #indice coluna L origem
    coluna_final = coluna_inicial + questoes #COLUNA QUE FINALIZA A BUSCA NA ORIGEM 11=indice

    #PEGA OS VALORES DE CADA OPÇÃO DA QUESTÃO PRA CONVERTER DEPOIS TEXTO EM NUMERO
    aba_valores =   destino.Worksheets("Valores")
    conversao = {}
    linha = 2
    while aba_valores.Cells(linha, 1).Value is not None:

        resposta = aba_valores.Cells(linha, 1).Value
        valor = aba_valores.Cells(linha, 2).Value

        conversao[resposta] = valor

        linha += 1
        
    linha = 7
    while aba.Range(f"B{linha}").Text != "":
        linha += 1

    for _, linha_forms in origem.iterrows(): #Reorganiza as linhas da origem dentro do linha_forms para passar pro destino melhor

            aba.Cells(linha, 2).Value = linha_forms["Nome do funcionário(a):"]
            aba.Cells(linha, 3).Value = linha_forms["Nome Gestor(a) responsável:"]
            aba.Cells(linha, 4).Value = linha_forms["Setor atual:"]
            aba.Cells(linha, 5).Value = linha_forms["Cargo atual:"]

            coluna = coluna_inicial_aba_destino
            for valor in linha_forms.iloc[coluna_inicial:coluna_final]: #VALOR PEGA OS VALORES GUARDADOS NO 
                                                                        #FORMS DENTRO DAS COLUNAS LISTADAS
                valor_convertido = conversao.get(valor, valor)
                aba.Cells(linha, coluna).Value = valor_convertido  #preenche todas as linhas do destino com as colunas certas
                coluna += 1
            
            linha += 1
    destino.Save()
    destino.Close()
    excel.quit()

    

janela = tk.Tk()
janela.title('AutomatizaZ')
janela.geometry("600x650")
janela.configure(bg="#ffffff")
janela.iconbitmap(caminho_recurso("assets/AutomatizaZ.ico"))

label_forms = tk.Label(janela, text="Planilha Formulário:", font=("Times New Roman", 18, "bold"), bg="#ffffff")
label_forms.pack(pady=10)

botao_origem = tk.Button(janela, text=("SELECIONAR ORIGEM"), font=("Times New Roman", 8, "bold"),
                          bg="#2609cc",
                          fg="white",
                          activeforeground="white", activebackground="#472cdf",
                          command=select_origem)
botao_origem.pack(pady=2)

label_planilha = tk.Label(janela, text="Planilha Principal:", font=("Times New Roman", 18, "bold"), bg="#ffffff")
label_planilha.pack(pady=10)

botao_destino = tk.Button(janela, text=("SELECIONAR DESTINO"), font=("Times New Roman", 8, "bold"),
                          bg="#2609cc",
                          fg="white",
                          activeforeground="white", activebackground="#472cdf",
                          command=select_destino)
botao_destino.pack(pady=2)

btn_execute = tk.Button(janela, text="EXECUTAR", bg="#083b08", fg="white", activebackground="#f7fffb", activeforeground="black", command=execute)
btn_execute.pack(pady=60)

campo_origem = tk.Label(janela, text="ORIGEM:\nNenhum arquivo selecionado.", wraplength=100, bg="#ffffff")
campo_origem.pack(pady=10)
campo_destino = tk.Label(janela, text="DESTINO:\nNenhum arquivo selecionado.", wraplength=100, bg="#ffffff")
campo_destino.pack(pady=10)


janela.mainloop()
