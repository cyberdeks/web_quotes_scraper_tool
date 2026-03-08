import requests
from bs4 import BeautifulSoup
import openpyxl
import tkinter as tk
from tkinter import messagebox

def coletar_dados():

    url = "https://quotes.toscrape.com"
    resposta = requests.get(url)
    soup = BeautifulSoup(resposta.text, "html.parser")

    quotes = soup.find_all("span", class_="text")
    autores = soup.find_all("small", class_="author")

    planilha = openpyxl.Workbook()
    pagina_planilha = planilha.active
    pagina_planilha.title = "Citações"
    pagina_planilha.append(["Frase", "Autor"])

    # Aumentar o tamanho das colunas
    pagina_planilha.column_dimensions["A"].width = 100
    pagina_planilha.column_dimensions["B"].width = 30

    for quote, autor in zip(quotes, autores):
        frase = quote.text.strip()
        autor_nome = autor.text.strip()

        pagina_planilha.append([frase, autor_nome])
    
    total = len(quotes)
    planilha.save("quotes.xlsx")
    messagebox.showinfo("Sucesso", f'{total} citações foram salvas no arquivo "quotes.xlsx".')
    

janela = tk.Tk()
janela.title("Web Quotes Scraper Tool")

largura = 400
altura = 150
largura_tela = janela.winfo_screenwidth()
altura_tela = janela.winfo_screenheight()
pos_x = int(largura_tela / 2 - largura / 2)
pos_y = int(altura_tela / 2 - altura / 2)
janela.geometry(f"{largura}x{altura}+{pos_x}+{pos_y}")

descricao = tk.Label(janela, text="Capture citações do site quotes.toscrape.com", font=("Arial", 12))
descricao.pack(pady=20)

botao_coletar = tk.Button(janela, text="Coletar Dados", font=("Arial", 11), width=20, command=coletar_dados)
botao_coletar.pack(pady=10)

janela.mainloop()