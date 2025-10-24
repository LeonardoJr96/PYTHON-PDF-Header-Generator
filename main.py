from PyPDF2 import PdfReader, PdfWriter
import pdfplumber as pdftool
import pandas as pd
import os
from tkinter import *
from tkinter import messagebox
import tkinter as tk
from tkinter import filedialog
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4, landscape, portrait

PAGE_WIDTH, PAGE_HEIGHT = A4
MARGIN_TOP = 2.54 * cm
MARGIN_LEFT = 2.54 * cm
MARGIN_RIGHT = 2.54 * cm
HEADER_DISTANCE_FROM_TOP = 2.5 * cm
TEXT_FONT_SIZE = 28.0
TEXT_TOP_Y = PAGE_HEIGHT - MARGIN_TOP

pdf_file = None
xlsxfile = None

lista_item = {}
lista_maquina = {}
lista_molde = {}
dados = {}
dados_molde = {}

primeira_parte_item = "" #inserir a primeira parte do item aqui, ex: "número do item: "
primeira_parte_molde = "" #inserir a primeira parte do molde aqui, ex: "Quantidade: "
ultima_parte_item = "" #inserir a última parte do item aqui, ex: "Descrição"
delimitador = "/" #inserir o delimitador que indica que não há molde, ex: "/"
codigo_maquina = {} #inserir códigos e máquinas aqui, ex: {'30/34': '30/34', '40/45': '40/45', '50/55': '50/55', '60/65': '60/65', '70/75': '70/75', '80/85': '80/85', '90/95': '90/95', '100/110': '100/110', '120/130': '120/130', '150/160': '150/160', '200/220': '200/220', '250/280': '250/280', '300/340': '300/340'}

def buscar_texto(pdf_file, primeira_parte_item, ultima_parte_item, codigo_maquina, primeira_parte_molde, delimitador):
    global database_xslx
    database_xslx = pd.read_excel(xlsxfile)
    with pdftool.open(pdf_file) as pdf:
        for numero_pagina, pagina in enumerate(pdf.pages, 1):
            texto = pagina.extract_text()
            procurar_item(texto, primeira_parte_item, ultima_parte_item, numero_pagina)
            procurar_maquina(texto, codigo_maquina, numero_pagina)
            procurar_quantidade_molde(texto, primeira_parte_molde, ultima_parte_item, delimitador, numero_pagina, )
        ordernar_dados(numero_pagina, lista_item, lista_maquina)
        ordenar_dados_molde(lista_molde)
        paginas = criar_paginas(dados, lista_molde)
        return paginas
            
def procurar_item(texto, primeira_parte_item, ultima_parte_item, numero_pagina):
    posicao_incial = texto.find(primeira_parte_item)
            
    posicao_result_inicial = posicao_incial + len(primeira_parte_item)
    texto_restante = texto[posicao_result_inicial:]

    posicao_final = texto_restante.find(ultima_parte_item)

    item_number = texto[posicao_result_inicial:posicao_final+posicao_result_inicial]
    if item_number.isdigit():
        lista_item.update({numero_pagina:item_number})
        #print(f'Item number: {item_number} in page {numero_pagina}')

def procurar_maquina(texto, codigo_maquina, numero_pagina):
    for codigo, machine in codigo_maquina.items():
        if codigo in texto:
            lista_maquina.update({numero_pagina:codigo_maquina[codigo]})
        elif machine in texto:            
            lista_maquina.update({numero_pagina:codigo_maquina[codigo]})

def procurar_quantidade_molde(texto, primeira_parte_molde, ultima_parte_item, delimitador, numero_pagina):
    posicao_incial = texto.find(primeira_parte_molde)

    posicao_result_inicial = posicao_incial + len(primeira_parte_molde)
    texto_restante = texto[posicao_result_inicial:]

    posicao_final = texto_restante.find(ultima_parte_item)
    posicao_delimitador = texto_restante.find(delimitador)

    item_number = texto[posicao_result_inicial:posicao_final+posicao_result_inicial]

    if item_number.find(delimitador) != -1:
        lista_molde.update({numero_pagina:0})
    elif posicao_delimitador != -1:
        lista_molde.update({numero_pagina:item_number})
    else:
        lista_molde.update({numero_pagina:""})

def ordenar_dados_molde(lista_molde):
    dados_molde = {}    
    ultimo_molde_valido = None

    for chave in sorted(lista_molde, key=lambda x: int(x)):
        dado_atual = lista_molde[chave]

        if dado_atual != "":
            dados_molde[chave] = int(float(dado_atual))
            ultimo_molde_valido = int(float(dado_atual))

        else:
            if ultimo_molde_valido is not None:
                dados_molde[chave] = int(ultimo_molde_valido)
            else:
                dados_molde[chave] = 0
    return dados_molde

def calular_molde(item_number, machine, quantidade):
    localizar_maquina = database_xslx[database_xslx['Máquina abrev.'] == machine]
    localizar_peca = localizar_maquina[database_xslx['Part number'] == int(item_number)]

    if not localizar_peca.empty:
        figuras = localizar_peca['Fig'].iloc[0]
        if quantidade != '' and figuras !='':
            calculo =  (quantidade)/ (figuras)
        else:
            calculo = quantidade
        return int(calculo)
    else:
        return None
    
def procurar_peso(item_number, machine, pagina):

    print(machine, item_number)
    localizar_peca = database_xslx[database_xslx['Part number'] == int(item_number)]
    localizar_maquina = localizar_peca[database_xslx['Máquina abrev.'] == machine]

    if machine == '' or machine == '15/16':
        localizar_maquina = localizar_peca[database_xslx['Máquina abrev.'] == '15/16']
        pagina["Maq"] = '15/16'
        if localizar_maquina.empty:
            localizar_maquina = localizar_peca[database_xslx['Máquina abrev.'] == '17/18']
            pagina["Maq"] = '17/18'
            if localizar_maquina.empty:
                localizar_maquina = localizar_peca[database_xslx['Máquina abrev.'] == 0]
                pagina["Maq"] = 0

    if not localizar_maquina.empty:
        peso = localizar_peca['Peso conjunto'].iloc[0]
        return peso
    else:
        return None

def procurar_material(item_number, machine):
    localizar_maquina = database_xslx[database_xslx['Máquina abrev.'] == machine]
    localizar_peca = localizar_maquina[database_xslx['Part number'] == int(item_number)]

    if not localizar_peca.empty:
        material = localizar_peca['Mat. Abrev.'].iloc[0]
        return material
    else:
        return None

def ordernar_dados(numero_pagina:int, lista_item, lista_maquina):
    for i in range(1,numero_pagina+1):
        if i in lista_item and i in lista_maquina:
            dados.update({i:lista_item[i]})
        elif i in lista_item:
            dados.update({i:lista_item[i]})
        elif i in lista_maquina:
            dados.update({i:lista_maquina[i]})
        else:
            dados.update({i:""})
    return dados

def eh_numero(valor):
        return valor.isdigit()    
    
def criar_paginas(dados, dados_molde):
    paginas = [] 
    pagina = {}

    for k in sorted(dados):
        v = dados[k]
        
        if eh_numero(v):
            pagina = {
                'page': [k],
                'item': v,
                #'posicoes': [k], opcional
                #'dados': {k: v}    opcional
            }

        elif pagina:
            molde = dados_molde[k-1]
            pagina['Maq'] = v
            pagina['page'].append(k)
            pagina['peso'] = procurar_peso(pagina["item"], pagina["Maq"], pagina)
            if molde != '':
                pagina['QTD.'] = calular_molde(pagina['item'], pagina["Maq"], float(molde))
            else:
                pagina['QTD.'] = molde
            pagina['material'] = procurar_material(pagina["item"], pagina["Maq"])      
            paginas.append(pagina)     
            pagina = {}
    return paginas

def interface_grafica():
    def selecionar_pdf():
        global pdf_file
        arquivo = filedialog.askopenfilename(
            title="Selecione o arquivo PDF",
            filetypes=[("Arquivos PDF", "*.pdf"), ("Todos os arquivos", "*.*")]
        )
        if arquivo and arquivo.endswith('.pdf'):
            pdf_file = arquivo
            label_pdf.config(text=f"PDF selecionado:\n{arquivo}")
        else:
            messagebox.showwarning("Arquivo inválido", "Por favor selecione um arquivo PDF válido.")

    def selecionar_xlsx():
        global xlsxfile
        arquivo = filedialog.askopenfilename(
            title="Selecione a base de dados (.xlsx)",
            filetypes=[("Arquivos Excel", "*.xlsx"), ("Todos os arquivos", "*.*")]
        )
        if arquivo and arquivo.endswith('.xlsx'):
            xlsxfile = arquivo
            label_xlsx.config(text=f"Base de dados selecionada:\n{arquivo}")
        else:
            messagebox.showwarning("Arquivo inválido", "Por favor selecione um arquivo XLSX válido.")

    def salvar_dados():
        global database_xslx
        data = entrada_data.get()
        if not data:
            messagebox.showerror("Erro", "Por favor, preencha a data.")
            return
        if not pdf_file or not xlsxfile:
            messagebox.showerror("Erro", "Por favor, selecione o PDF e a base de dados.")
            return

        print("Sucesso")
        print(f"PDF Selecionado: {pdf_file}")
        print(f"Base Selecionada: {xlsxfile}")

        #janela.destroy()

        paginas = buscar_texto(pdf_file, primeira_parte_item, ultima_parte_item, codigo_maquina, primeira_parte_molde, delimitador)
        generate_pdf(paginas, data)
        messagebox.showinfo("Concluído", "PDF gerado com sucesso!")

    janela = Tk()
    janela.title("Gerar Cabeçalho WO em PDF")
    janela.geometry("750x400")
    janela.configure(bg="#f0f0f0")

    frame = tk.Frame(janela, padx=20, pady=20, bg="#f0f0f0")
    frame.pack(expand=True)

    Label(frame, text="Data da WO:", bg="#f0f0f0", font=("Arial", 12)).grid(row=0, column=0, sticky='w')
    entrada_data = Entry(frame, width=40, font=("Arial", 11))
    entrada_data.grid(row=0, column=1, padx=10, pady=5)

    Label(frame, text="Selecionar PDF com as WO:", bg="#f0f0f0", font=("Arial", 12)).grid(row=1, column=0, sticky='w')
    tk.Button(frame, text="Selecionar PDF", command=selecionar_pdf, width=20).grid(row=1, column=1, pady=5, sticky='w')
    label_pdf = Label(frame, text="Nenhum PDF selecionado", bg="#f0f0f0", wraplength=400, fg="gray")
    label_pdf.grid(row=2, column=1, sticky='w', padx=10)

    Label(frame, text="Selecionar Base de Dados:", bg="#f0f0f0", font=("Arial", 12)).grid(row=3, column=0, sticky='w')
    tk.Button(frame, text="Selecionar XLSX", command=selecionar_xlsx, width=20).grid(row=3, column=1, pady=5, sticky='w')
    label_xlsx = Label(frame, text="Nenhum arquivo XLSX selecionado", bg="#f0f0f0", wraplength=400, fg="gray")
    label_xlsx.grid(row=4, column=1, sticky='w', padx=10)

    Button(frame, text="Gerar", command=salvar_dados, bg="#007BFF", fg="white",
           font=("Arial", 12), width=20).grid(row=5, column=1, pady=20, sticky='e')

    janela.mainloop()

def create_watermark(c, maq, item, peso, qtd, material, data, page_size, rotated=False):
    PAGE_WIDTH, PAGE_HEIGHT = page_size

    c.setFillColorRGB(0, 0, 0)
    c.setFont('Helvetica-Bold', TEXT_FONT_SIZE)

    if rotated:
        c.translate(PAGE_WIDTH, 0)
        c.rotate(90)
        width, height = PAGE_HEIGHT, PAGE_WIDTH
    else:
        width, height = PAGE_WIDTH, PAGE_HEIGHT

    y_pos_maq = height - HEADER_DISTANCE_FROM_TOP
    x_right_limit = width - MARGIN_LEFT
    x_center = width / 2

    text_item = f'{item}'

    txt_maq = "MAQ: "
    info_maq = f'{maq}'

    info_material = f'{material}'

    txt_mold = 'Mold: '
    info_mold = f'{qtd}'

    info_data = f'{data}'

    txt_peso = f'PESO: '
    info_peso = f'{peso}'

    item_x_pos = x_right_limit - 20
    c.setFont('Helvetica-Bold', TEXT_FONT_SIZE - 8)
    c.drawCentredString(item_x_pos - 240, y_pos_maq + 50, text_item)

    c.setFont('Helvetica-Bold', TEXT_FONT_SIZE - 5)
    c.drawCentredString(item_x_pos - 240, y_pos_maq + 30, info_material)   # informação de material

    c.drawCentredString(item_x_pos - 240, y_pos_maq + 5, info_data)   # informação de data / reposição

    c.drawRightString(item_x_pos - 420, y_pos_maq + 30, txt_maq) # texto maq
    c.drawString(item_x_pos - 419, y_pos_maq + 30, info_maq) # info maq    

    c.drawRightString(item_x_pos - 30, y_pos_maq + 30, txt_mold) # texto mold
    c.drawString(item_x_pos - 29, y_pos_maq + 30, info_mold) # info mold

    c.drawRightString(item_x_pos - 30, y_pos_maq + 5, txt_peso) # texto peso
    c.drawString(item_x_pos - 29, y_pos_maq + 5, info_peso) # info peso

def generate_watermark_pdf(maq, item, peso, qtd, material, data, landscape_mode=False, temp_filename="watermark_temp.pdf"):
    page_size = landscape(A4) if landscape_mode else portrait(A4)
    c = canvas.Canvas(temp_filename, pagesize=page_size)

    create_watermark(c, maq, item, peso, qtd, material, data, page_size, rotated=landscape_mode)
    c.showPage()
    c.save()
    return temp_filename

def generate_pdf(paginas, data, filename="PDF_gerado.pdf"):

    print("🔧 Gerando PDF final com rotação automática...")

    original_reader = PdfReader(pdf_file)
    writer = PdfWriter()

    for pagina in paginas:
        maq = pagina.get("Maq", "")
        peso = pagina.get("peso", "")
        item = pagina.get("item", "")
        qtd = pagina.get("QTD.", "")
        material = pagina.get("material", "")
        pages = pagina.get("page", [])

        for num_pagina in pages:
            page = original_reader.pages[num_pagina - 1]

            width = float(page.mediabox.width)
            height = float(page.mediabox.height)
            landscape_mode = width > height

            temp_watermark_path = generate_watermark_pdf(
                maq, item, peso, qtd, material, data, landscape_mode=landscape_mode
            )

            watermark_reader = PdfReader(temp_watermark_path)
            watermark_page = watermark_reader.pages[0]

            page.merge_page(watermark_page)
            writer.add_page(page)

            os.remove(temp_watermark_path)

            print(f"✅ Página {num_pagina} ({'landscape' if landscape_mode else 'portrait'}) marcada")

    with open(filename, "wb") as out_file:
        writer.write(out_file)

    print(f"\n🎉 PDF final gerado com sucesso: {filename}")

if __name__ == "__main__":
    interface_grafica()