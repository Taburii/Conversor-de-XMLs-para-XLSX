import os
import re
import xml.etree.ElementTree as ET
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox

# --- 1. FUNÇÃO DE EXTRAÇÃO (Lógica do XML) ---
def extrair_dados_nfe(caminho_xml):
    tree = ET.parse(caminho_xml)
    root = tree.getroot()
    
    # Remove namespace
    for elem in root.iter():
        if '}' in elem.tag:
            elem.tag = elem.tag.split('}', 1)[1]
    
    # Dados do cabeçalho
    numero_nota = root.find('.//nNF').text
    data_hora_bruta = root.find('.//dhEmi').text 
    valor_total = root.find('.//vNF').text

    # Limpeza Nuclear com Regex (Captura apenas AAAA-MM-DD e HH:MM:SS)
    padrao = r'(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2}:\d{2})'
    busca = re.search(padrao, data_hora_bruta)
    data_hora_final = f"{busca.group(1)} {busca.group(2)}" if busca else data_hora_bruta
    
    itens_da_nota = []
    for det in root.findall('.//det'):
        produto = det.find('.//xProd').text
        quantidade = det.find('.//qCom').text
        valor_un = det.find('.//vUnCom').text
        
        itens_da_nota.append({
            'Nota': numero_nota,
            'Data_Hora': data_hora_final,
            'Produto': produto,
            'Qtd': float(quantidade),
            'Valor_Unit': float(valor_un),
            'Total_Nota': float(valor_total)
        })
    return itens_da_nota

# --- 2. FUNÇÕES DA INTERFACE ---
def selecionar_pasta():
    caminho = filedialog.askdirectory()
    if caminho:
        entrada_caminho.delete(0, tk.END)
        entrada_caminho.insert(0, caminho)

def processar():
    pasta = entrada_caminho.get()
    if not pasta or not os.path.exists(pasta):
        messagebox.showwarning("Aviso", "Selecione uma pasta válida!")
        return
    
    lista_final = []
    
    # Loop de leitura
    for arquivo in os.listdir(pasta):
        if arquivo.endswith('.xml'):
            try:
                dados = extrair_dados_nfe(os.path.join(pasta, arquivo))
                lista_final.extend(dados)
            except Exception as e:
                print(f"Erro no arquivo {arquivo}: {e}")

    if not lista_final:
        messagebox.showwarning("Atenção", "Nenhum XML encontrado.")
        return

    try:
        # Criar DataFrame e Formatar
        df = pd.DataFrame(lista_final)
        df['Data_Hora'] = pd.to_datetime(df['Data_Hora'])
        
        # Colunas de controle
        df['Analisado (S/N)'] = "" 
        df['Observações'] = ""
        
        # Ordenação
        df = df.sort_values(by=['Data_Hora', 'Nota'], ascending=[True, True])

        # Geração do Excel com XlsxWriter
        nome_arquivo = 'Relatorio.xlsx'
        writer = pd.ExcelWriter(nome_arquivo, engine='xlsxwriter')
        df.to_excel(writer, sheet_name='Vendas', index=False)

        workbook  = writer.book
        worksheet = writer.sheets['Vendas']

        # Estilos
        fmt_data = 'dd/mm/yyyy hh:mm:ss'
        cor_a = workbook.add_format({'bg_color': '#FFFFFF', 'border': 1})
        cor_a_dt = workbook.add_format({'bg_color': '#FFFFFF', 'border': 1, 'num_format': fmt_data})
        cor_b = workbook.add_format({'bg_color': '#E0E0E0', 'border': 1})
        cor_b_dt = workbook.add_format({'bg_color': '#E0E0E0', 'border': 1, 'num_format': fmt_data})

        # Lógica de cores por nota
        formato_atual, formato_data_atual = cor_a, cor_a_dt
        nota_anterior = None

        for row_num, nota_atual in enumerate(df['Nota']):
            if nota_anterior is not None and nota_atual != nota_anterior:
                if formato_atual == cor_a:
                    formato_atual, formato_data_atual = cor_b, cor_b_dt
                else:
                    formato_atual, formato_data_atual = cor_a, cor_a_dt
            
            for col_num in range(len(df.columns)):
                val = df.iloc[row_num, col_num]
                col_nome = df.columns[col_num]
                
                if col_nome == 'Data_Hora':
                    worksheet.write(row_num + 1, col_num, val, formato_data_atual)
                else:
                    worksheet.write(row_num + 1, col_num, val if pd.notnull(val) else "", formato_atual)
            nota_anterior = nota_atual

        worksheet.set_column('A:E', 18)
        worksheet.set_column('F:G', 40)
        writer.close()

        messagebox.showinfo("Sucesso", f"Relatório gerado com sucesso!\nSalvo como: {nome_arquivo}")

    except Exception as e:
        messagebox.showerror("Erro Crítico", f"Erro ao gerar Excel: {e}")

# --- 3. CONSTRUÇÃO DA JANELA ---
janela = tk.Tk()
janela.title("Conversor de XML para Excel")
janela.geometry("550x250")
janela.iconbitmap("lupa.ico")

tk.Label(janela, text="Selecione a pasta dos XMLs:", font=("Arial", 10, "bold")).pack(pady=15)

entrada_caminho = tk.Entry(janela, width=60)
entrada_caminho.pack(padx=20)

btn_pasta = tk.Button(janela, text="Procurar Pasta", command=selecionar_pasta)
btn_pasta.pack(pady=10)

btn_gerar = tk.Button(janela, text="GERAR RELATÓRIO", 
                      command=processar, bg="#27ae60", fg="white", 
                      font=("Arial", 10, "bold"), height=2)
btn_gerar.pack(pady=20)

janela.mainloop()