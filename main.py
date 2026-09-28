import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
import unicodedata
import pandas as pd
import win32com.client as win32


def caminho_recurso(relativo):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relativo)
    return os.path.join(os.path.abspath("."), relativo)


def normalizar_nome(nome):
    """Remove acentos, espaços extras, converte para UPPER e retorna 'PRIMEIRO_NOME ULTIMO_NOME'."""
    if not nome or pd.isna(nome):
        return ""
    
    # 1. Remove acentos e caracteres especiais
    nome_sem_acento = unicodedata.normalize('NFD', str(nome)).encode('ascii', 'ignore').decode('utf-8')
    
    # 2. Converte para maiúsculas e separa todas as palavras (restringindo múltiplos espaços)
    palavras = nome_sem_acento.upper().strip().split()
    
    if not palavras:
        return ""
    if len(palavras) == 1:
        return palavras[0]
    
    # 3. Retorna apenas 'PRIMEIRO ULTIMO'
    return f"{palavras[0]} {palavras[-1]}"


class AutomatizaZApp:
    def __init__(self, root):
        self.root = root
        self.root.title("AutomatizaZ")
        self.root.geometry("600x650")
        self.root.configure(bg="#ffffff")

        try:
            self.root.iconbitmap(caminho_recurso("assets/AutomatizaZ.ico"))
        except Exception as e:
            print(f"Não foi possível carregar o ícone: {e}")

        self.caminho_forms = ""
        self.caminho_planilha = ""

        self.criar_widgets()

    def criar_widgets(self):
        label_forms = tk.Label(self.root, text="Planilha Formulário:", font=("Times New Roman", 18, "bold"), bg="#ffffff")
        label_forms.pack(pady=10)

        botao_origem = tk.Button(self.root, text="SELECIONAR ORIGEM", font=("Times New Roman", 8, "bold"), bg="#2609cc", fg="white", activeforeground="white", activebackground="#472cdf", command=self.select_origem)
        botao_origem.pack(pady=2)

        label_planilha = tk.Label(self.root, text="Planilha Principal:", font=("Times New Roman", 18, "bold"), bg="#ffffff")
        label_planilha.pack(pady=10)

        botao_destino = tk.Button(self.root, text="SELECIONAR DESTINO", font=("Times New Roman", 8, "bold"), bg="#2609cc", fg="white", activeforeground="white", activebackground="#472cdf", command=self.select_destino)
        botao_destino.pack(pady=2)

        btn_execute = tk.Button(self.root, text="EXECUTAR", bg="#083b08", fg="white", activebackground="#f7fffb", activeforeground="black", command=self.execute)
        btn_execute.pack(pady=60)

        self.campo_origem = tk.Label(self.root, text="ORIGEM: Nenhum arquivo selecionado.", wraplength=400, bg="#ffffff")
        self.campo_origem.pack(pady=10)

        self.campo_destino = tk.Label(self.root, text="DESTINO: Nenhum arquivo selecionado.", wraplength=400, bg="#ffffff")
        self.campo_destino.pack(pady=10)

    def select_origem(self):
        arquivo = filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx")])
        if arquivo:
            self.caminho_forms = arquivo
            self.campo_origem.config(text=f"ORIGEM: {self.caminho_forms}")

    def select_destino(self):
        arquivo = filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx")])
        if arquivo:
            self.caminho_planilha = arquivo
            self.campo_destino.configure(text=f"DESTINO: {self.caminho_planilha}")

    def execute(self):
        if not self.caminho_forms or not self.caminho_planilha:
            messagebox.showwarning("Atenção", "Por favor, selecione os arquivos de ORIGEM e DESTINO!")
            return

        try:
            origem = pd.read_excel(self.caminho_forms)
            excel = win32.Dispatch("Excel.Application")
            excel.Visible = True

            destino = excel.Workbooks.Open(self.caminho_planilha)

            if "gestores" in self.caminho_forms.lower():
                aba = destino.Worksheets("Lançamento Gestores")
                coluna_inicial_aba_destino = 8
                questoes = 33
            else:
                aba = destino.Worksheets("Lançamento")
                coluna_inicial_aba_destino = 14
                questoes = 28

            coluna_inicial = 11
            coluna_final = coluna_inicial + questoes

            aba_valores = destino.Worksheets("Valores")
            conversao = {}
            linha_val = 2
            while aba_valores.Cells(linha_val, 1).Value is not None:
                resposta = aba_valores.Cells(linha_val, 1).Value
                valor = aba_valores.Cells(linha_val, 2).Value
                conversao[resposta] = valor
                linha_val += 1

            for _, linha_forms in origem.iterrows():
                nome_bruto = linha_forms["Nome do funcionário(a):"]
                nome_normalizado_origem = normalizar_nome(nome_bruto)

                linha_encontrada = None
                linha_atual = 7

                while aba.Range(f"B{linha_atual}").Text != "":
                    nome_existente_bruto = aba.Cells(linha_atual, 2).Value
                    nome_normalizado_destino = normalizar_nome(nome_existente_bruto)

                    if nome_normalizado_origem == nome_normalizado_destino:
                        linha_encontrada = linha_atual
                        break
                    linha_atual += 1

                linha_destino = linha_encontrada if linha_encontrada else linha_atual

                # Escreve os dados formatados em UPPER e sem espaços desnecessários
                aba.Cells(linha_destino, 2).Value = str(nome_bruto).strip().upper()
                aba.Cells(linha_destino, 3).Value = str(linha_forms["Nome Gestor(a) responsável:"]).strip().upper()
                aba.Cells(linha_destino, 4).Value = str(linha_forms["Setor atual:"]).strip().upper()
                aba.Cells(linha_destino, 5).Value = str(linha_forms["Cargo atual:"]).strip().upper()

                coluna = coluna_inicial_aba_destino
                for valor in linha_forms.iloc[coluna_inicial:coluna_final]:
                    valor_convertido = conversao.get(valor, valor)
                    if pd.isna(valor_convertido):
                        valor_convertido = ""

                    aba.Cells(linha_destino, coluna).Value = valor_convertido
                    coluna += 1

            destino.Save()
            destino.Close()
            excel.Quit()
            messagebox.showinfo("Sucesso", "Dados atualizados com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro na Execução", f"Ocorreu um erro ao processar: {e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AutomatizaZApp(root)
    root.mainloop()