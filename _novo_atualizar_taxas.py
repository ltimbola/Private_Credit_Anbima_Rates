#%%
import pandas as pd
import time
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.alert import Alert
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import os
from datetime import datetime, timedelta
import pandas as pd
from pandas.tseries.offsets import CustomBusinessDay
import datetime as dt
import xlwings as xw
from selenium.webdriver.common.action_chains import ActionChains
from io import StringIO
import tkinter as tk
from pathlib import Path

def column_number_to_letter(column_number):
    """Converte número da coluna para a letra correspondente (ex: 1 -> A, 28 -> AB)"""
    column_letter = ''
    while column_number > 0:
        remainder = (column_number - 1) % 26
        column_letter = chr(65 + remainder) + column_letter
        column_number = (column_number - 1) // 26
    return column_letter

def ler_planilha_excel(caminho, aba, linha_inicial, coluna_inicial):

    wb = xw.Book(caminho)
    sht = wb.sheets[aba]
    
    ultima_linha = sht.range(coluna_inicial + str(sht.cells.last_cell.row)).end('up').row
    ultima_coluna = sht.range((linha_inicial, sht.cells.last_cell.column)).end('left').column
    ultima_coluna = column_number_to_letter(ultima_coluna)
    dados = sht.range(f'{coluna_inicial}{linha_inicial}:{ultima_coluna}{ultima_linha}').options(pd.DataFrame, header=1, index=False).value
    
    wb.close()

    return dados

def colar_dataframe_excel(dataframe, caminho, aba, linha_inicial, coluna_inicial):

    wb = xw.Book(caminho)
    sht = wb.sheets[aba]

    sht.range("A2:I1048576").clear_contents()

    sht.range(coluna_inicial + str(linha_inicial)).options(index=False, header=False).value = dataframe

# Pegar a pasta de downloads
def obter_pasta_downloads_folder():

    # Obter a pasta de downloads independentemente do sistema operacional
    downloads_folder = str(Path.home() / "Downloads")
    return downloads_folder

# Pegar a pasta de documentos
def obter_pasta_documentos():

    # Obter a pasta de documentos independentemente do sistema operacional
    documents_folder = str(Path.home() / "Documents")
    return documents_folder

# Obter as datas
def obter_datas():

    # Criar dias uteis
    cbd = CustomBusinessDay(holidays=feriados_brasileiros)

    # Obtendo a data de hoje no padrão Brasil
    data_atual = pd.Timestamp.now(tz='America/Sao_Paulo')

    # Definir d-1 (data arquivo)
    dt_dia_anterior = data_atual - int(1) * cbd
    dt_dia_anterior = datetime.fromtimestamp(dt_dia_anterior.timestamp())

    # Definir data para Deb
    data_deb = dt_dia_anterior.strftime('%y/%b/%d').lower()
    dt_dia_anterior = dt_dia_anterior.strftime('%d/%m/%Y')
    data_deb = data_deb.replace('/', '')

    # Data deb para portugues
    data_deb = data_deb.replace('jan', 'jan')
    data_deb = data_deb.replace('feb', 'fev')
    data_deb = data_deb.replace('mar', 'mar')
    data_deb = data_deb.replace('apr', 'abr')
    data_deb = data_deb.replace('may', 'mai')
    data_deb = data_deb.replace('jun', 'jun')
    data_deb = data_deb.replace('jul', 'jul')
    data_deb = data_deb.replace('aug', 'ago')
    data_deb = data_deb.replace('sep', 'set')
    data_deb = data_deb.replace('oct', 'out')
    data_deb = data_deb.replace('nov', 'nov')
    data_deb = data_deb.replace('dec', 'dez')
    
    # Definir data para CRA/CRI
    data_cra_cri = dt_dia_anterior
    
    # # Definir data para titulos públicos
    dt_dia_anterior = data_atual - int(1) * cbd
    dt_dia_anterior = datetime.fromtimestamp(dt_dia_anterior.timestamp())
    data_tp = datetime.fromtimestamp(dt_dia_anterior.timestamp())
    
    data_tp = data_tp.strftime('%Y/%m/%d')
    data_tp = data_tp.replace('2024', '24')
    data_tp = data_tp.replace('/', '')
    
    # Data d-1 para colocar no excel final
    data_d_1 = data_atual - 1 * cbd  
    data_d_1 = data_d_1.strftime('%m/%d/%Y')
    
    return data_tp, data_deb, data_cra_cri, data_d_1

# Configurar acesso a internet(Selenium)
def configurar_acesso_internet():

    # Instalar o driver do Chrome usando o ChromeDriverManager
    servico = Service(ChromeDriverManager().install())
    print(servico)
    print(ChromeDriverManager().install())
    
    # Definir o driver
    driver = webdriver.Chrome(service=servico)
    
    # Retornar o driver
    return driver

# Entrar na internet e baixar os arquivos    
def links_anbima(driver, data_cra_cri, data_tp):
    

    # Abrir página web (Debêntures)
    driver.get('https://www.anbima.com.br/pt_br/informar/taxas-de-debentures.htm')

    # Mudar para o iframe necessário
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    driver._switch_to.frame(iframes[0])

    # Clicar no botão "continuar"
    element = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, '//*[@id="cinza50"]/form/div/table/tbody/tr/td/img')))
    driver.execute_script("arguments[0].click();", element)

    # Retornar para o iframe
    driver.switch_to.default_content()

    # Localizar elementos dentro de novo iframe
    iframes1 = driver.find_elements(By.TAG_NAME, "iframe")
    
    # Iterar sobre os elementos e imprimir o texto de cada um
    for i in iframes1:
        print(i)

    # Mudar para o iframe necessário
    driver._switch_to.frame(iframes1[0])
    print("...........")

    # Localizar e clicar no elemento link (tag 'a')
    tag_a = driver.find_elements(By.XPATH, "/html/body/table/tbody/tr/td/div/table[2]/tbody/tr/td/table/tbody/tr/td/a[1]")
    
    # Iterar sobre os elementos e imprimir o texto de cada um
    for i in tag_a:
        print(f'tag a:{i}')
        
        # Tentar clicar no link download excel usando JavaScript
        driver.execute_script("arguments[0].click();", i)

    # Tempo de espera para o download
    time.sleep(5)

    # Abrir página web (CRI/CRA)
    driver.get('https://www.anbima.com.br/pt_br/informar/precos-e-indices/precos/taxas-de-cri-e-cra/taxas-de-cri-e-cra.htm')

    # Clicar no campo data e inputar a data(d-1)
    input_data = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.XPATH, '//*[@id="dtRef.date"]')))
    input_data.send_keys(data_cra_cri)
    input_data.send_keys(Keys.ENTER)

    # Clicar no botão "consultar"
    element = WebDriverWait(driver, 5).until(EC.presence_of_element_located((By.XPATH, '//*[@id="buscaData"]' )))

    # Rolar scroll da página para o elemento
    driver.execute_script("arguments[0].scrollIntoView(true);", element)

    # Clicar no elemento usando JavaScript
    driver.execute_script("arguments[0].click();", element)

    # Aguarde o botão estar presente no DOM
    button = WebDriverWait(driver, 15).until(
    EC.presence_of_element_located((By.ID, "exportArquivo"))
                                            )

    # Execute o JavaScript para clicar no botão
    driver.execute_script("arguments[0].click();", button)
        
        

    # Tempo de espera para o download
    time.sleep(5)

    # Abrir página web (TP)
    driver.get(f'https://www.anbima.com.br/informacoes/merc-sec/arqs/ms{data_tp}.txt')

    # Encontrar todos os elementos com a tag 'pre'
    tags_pre = driver.find_elements(By.TAG_NAME, "pre")

    # Iterar sobre os elementos e imprimir o texto de cada um
    for tag in tags_pre:
        texto = tag.text
        texto = texto.replace(',', '.')
        
    # Removendo a primeira linha (cabeçalho)
    linhas = texto.strip().split('\n')[1:]

    # Tempo de espera para o download
    time.sleep(5)

    # Fechar o navegador
    driver.quit()
    
    return linhas

# Carregar e manipular os dados de debentures
def dados_deb(downloads_folder, documents_folder, data_deb):
    # Carregar o arquivo Excel
    deb_down = os.path.join(downloads_folder, "d{}.xls".format(data_deb))
    wb = xw.Book(deb_down)  # Substitua pelo caminho do seu arquivo Excel

    # Selecionar a planilha
    sht = wb.sheets['IPCA_SPREAD']

    # Encontrar a última linha com dados na coluna B
    ultima_linha = sht.range('B' + str(sht.cells.last_cell.row)).end('up').row

    # Ler os dados da planilha e colocá-los em um DataFrame
    deb_ipca = sht.range(f'A8:Q{ultima_linha + 1}').options(pd.DataFrame, header=1, index=False).value

    # Copiar o nome das colunas para a primeira linha do DataFrame
    deb_ipca.columns = deb_ipca.iloc[0]
    deb_ipca = deb_ipca[1:]

    # Atualizar os índices das colunas
    deb_ipca.reset_index(drop=True, inplace=True)

    # Mudar o nome das colunas
    deb_ipca.columns = ['Código', 'Nome', 'Repac./  Venc.', 'Indice', 'Taxa de Compra', 
                        'Taxa de venda', 'Taxa Indicativa', 'Desvio Padrao', 'Intervalo Indicativo Minimo', 'Intervalo Indicativo Maximo',
                        'PU', '% PU Par', 'Duration', '% Reune', 'Ref NTN-B','test1','test2']


    deb_ipca = deb_ipca[['Código', 'Nome', 'Repac./  Venc.', 'Indice', 'Taxa de Compra', 
                        'Taxa de venda', 'Taxa Indicativa', 'Desvio Padrao', 'Intervalo Indicativo Minimo', 'Intervalo Indicativo Maximo',
                        'PU', '% PU Par', 'Duration', '% Reune', 'Ref NTN-B']]

    # Caminho para excel de manipulação de DEB
    caminho_deb_ipca = os.path.join(documents_folder, 'rascunho deb1.xlsx')
    deb_ipca.to_excel(caminho_deb_ipca, index=False)

    # Selecionar a planilha
    sht = wb.sheets['DI_SPREAD']

    # Encontrar a última linha com dados na coluna B
    ultima_linha = sht.range('B' + str(sht.cells.last_cell.row)).end('up').row

    # Ler os dados da planilha e colocá-los em um DataFrame
    deb_di_sum = sht.range(f'A8:Q{ultima_linha + 1}').options(pd.DataFrame, header=1, index=False).value

    # Copiar o nome das colunas para a primeira linha do DataFrame
    deb_di_sum.columns = deb_di_sum.iloc[0]
    deb_di_sum = deb_di_sum[1:]

    # Atualizar os índices das colunas
    deb_di_sum.reset_index(drop=True, inplace=True)

    # Mudar o nome das colunas
    deb_di_sum.columns = ['Código', 'Nome', 'Repac./  Venc.', 'Indice', 'Taxa de Compra', 
                        'Taxa de venda', 'Taxa Indicativa', 'Desvio Padrao', 'Intervalo Indicativo Minimo', 'Intervalo Indicativo Maximo',
                        'PU', '% PU Par', 'Duration', '% Reune', 'Ref NTN-B','test1','test2']


    deb_di_sum = deb_di_sum[['Código', 'Nome', 'Repac./  Venc.', 'Indice', 'Taxa de Compra', 
                        'Taxa de venda', 'Taxa Indicativa', 'Desvio Padrao', 'Intervalo Indicativo Minimo', 'Intervalo Indicativo Maximo',
                        'PU', '% PU Par', 'Duration', '% Reune', 'Ref NTN-B']]


    # Caminho para excel de manipulação de DEB
    caminho_deb_sum = os.path.join(documents_folder, 'rascunho deb2.xlsx')
    deb_di_sum.to_excel(caminho_deb_sum, index=False)

    # Selecionar a planilha
    sht = wb.sheets['DI_PERCENTUAL']

    # Encontrar a última linha com dados na coluna A
    ultima_linha = sht.range('B' + str(sht.cells.last_cell.row)).end('up').row

    # Ler os dados da planilha e colocá-los em um DataFrame
    deb_di_per = sht.range(f'A8:Q{ultima_linha + 1}').options(pd.DataFrame, header=1, index=False).value

    # Copiar o nome das colunas para a primeira linha do DataFrame
    deb_di_per.columns = deb_di_per.iloc[0]
    deb_di_per = deb_di_per[1:]

    # Atualizar os índices das colunas
    deb_di_per.reset_index(drop=True, inplace=True)

    # Mudar o nome das colunas
    deb_di_per.columns = ['Código', 'Nome', 'Repac./  Venc.', 'Indice', 'Taxa de Compra', 
                        'Taxa de venda', 'Taxa Indicativa', 'Desvio Padrao', 'Intervalo Indicativo Minimo', 'Intervalo Indicativo Maximo',
                        'PU', '% PU Par', 'Duration', '% Reune', 'Ref NTN-B','test1','test2']

    deb_di_per = deb_di_per[['Código', 'Nome', 'Repac./  Venc.', 'Indice', 'Taxa de Compra', 
                        'Taxa de venda', 'Taxa Indicativa', 'Desvio Padrao', 'Intervalo Indicativo Minimo', 'Intervalo Indicativo Maximo',
                        'PU', '% PU Par', 'Duration', '% Reune', 'Ref NTN-B']]

    caminho_deb_per = os.path.join(documents_folder, 'rascunho deb3.xlsx')
    deb_di_per.to_excel(caminho_deb_per, index=False)

    deb_ipca = pd.read_excel(caminho_deb_ipca)
    deb_di_per = pd.read_excel(caminho_deb_sum)
    deb_di_sum = pd.read_excel(caminho_deb_per)

    # Concatenar os DataFrames
    df_deb = pd.concat([deb_ipca, deb_di_sum, deb_di_per])
    df_deb.sort_values(by='Código')

    # Fechar a planilha de DEB
    wb.close()

    # Carregar o arquivo Excel
    wb = xw.Book(r"\\interserv008\PUBLICA\CAPTACAO\Trade_Desk\Mesa Renda Fixa\Relatórios\Taxas Médias Anbima.xlsm")

    # Selecionar a planilha DEB
    sht = wb.sheets['Colar dados DEB']
    ultima_linha = sht.range('B' + str(sht.cells.last_cell.row)).end('up').row

    # Limpar o boletador
    sht.range(f"A6:O{ultima_linha}").clear_contents()

    # Colar os dados na planilha DEB
    sht.range("A6").value = df_deb.values
    
    # Remover a planilha de DEB download
    os.remove(deb_down)
    
    # Retorna o dataframe DEB para a função
    return df_deb

# Carregar e manipular os dados de CRA/CRI
def daddo_cra_cri(downloads_folder, documents_folder):

    # Caminho do arquivo de taxas CRA/CRI
    tx_cra_cri = os.path.join(downloads_folder, 'taxas_CRI_CRA.csv')

    # Carregar o arquivo Excel
    wb = xw.Book(tx_cra_cri)
    sht = wb.sheets['taxas_CRI_CRA']

    # Encontrar a última linha com dados na coluna A
    ultima_linha = sht.range('A' + str(sht.cells.last_cell.row)).end('up').row

    # Ler os dados da planilha e colocá-los em um DataFrame
    df_cra_cri = sht.range(f'A1:Q{ultima_linha}').options(pd.DataFrame, header=1, index=False).value
    tx_cra_cri_doc = os.path.join(documents_folder, 'rascunho CRA - CRI.xlsx')

    # Cria um excel para manipulação de CRA/CRI
    df_cra_cri.to_excel(tx_cra_cri_doc, index=False)
    df_cra_cri = pd.read_excel(tx_cra_cri_doc)

    # Fechar excel
    wb.close()

    # Carregar o arquivo Excel
    wb = xw.Book(r"\\interserv008\PUBLICA\CAPTACAO\Trade_Desk\Mesa Renda Fixa\Relatórios\Taxas Médias Anbima.xlsm")  

    sht = wb.sheets['Colar dados CRACRI']
    ultima_linha = sht.range('B' + str(sht.cells.last_cell.row)).end('up').row

    # Limpar o boletador
    sht.range(f"A6:Q{ultima_linha}").clear_contents()

    # Colar os dados
    sht.range("A6").value = df_cra_cri.values
    
    # Remover a planilha CRA/CRI downloads
    os.remove(tx_cra_cri)

    return df_cra_cri

# Carregar e manipular os dados de títulos públicos
def dados_tp(linhas):
    
    # Criando o DataFrame
    df = pd.read_csv(StringIO('\n'.join(linhas)), delimiter='@')
    
    return df

# Substituir os dados no Excel(Taxas Anbima)
def update_excel(df_tp, df_cra_cri, df_deb, data_d_1):

    # Carregar o arquivo Excel(Taxas Anbima)
    wb = xw.Book(r"\\interserv008\PUBLICA\CAPTACAO\Trade_Desk\Mesa Renda Fixa\Relatórios\Taxas Médias Anbima.xlsm")

    # Selecionar a planilha Bs
    sht = wb.sheets['NTN-B']

    # Encontrar a última linha
    ultima_linha = sht.range('B' + str(sht.cells.last_cell.row)).end('up').row

    # Limpar o valores anteriores
    sht.range(f"A6:O{ultima_linha}").clear_contents()

    # Colar os dados de TP
    sht.range("A6").value = df_tp.values

    # Selecionar a planilha (colar dados TP)
    sht = wb.sheets['Anbima NTN-B']

    # Encontrar a última linha
    ultima_linha = sht.range('A' + str(sht.cells.last_cell.row)).end('up').row

    # Gerar o dataframe de Bs
    df_hist_b = sht.range(f'C1:D{ultima_linha}').options(pd.DataFrame, header=1, index=False).value

    # Criar uma coluna com a data de D-1
    df_hist_b['data_de_hoje'] = data_d_1

    # ordenar as colunas
    df_hist_b = df_hist_b[['B', 'Taxa', 'data_de_hoje']]

    # Selecionar a planilha (Histórico dados TP)
    sht = wb.sheets['HISTORICO_B']

    # Encontrar a última linha
    ultima_linha = sht.range('A' + str(sht.cells.last_cell.row)).end('up').row

    # Colar os dados de TP
    sht.range(f"A{ultima_linha + 1}").value = df_hist_b.values

    # Selecionar a planilha (Histórico dados CRA/CRI)
    sht = wb.sheets['HISTORICO_CRACRI']

    # Colar dados no Histórico de CRA/CRI
    df_cra_cri = df_cra_cri[[' Código ', ' Taxa Indicativa ']]
    df_cra_cri['data_de_hoje'] = data_d_1
    df_cra_cri = df_cra_cri[[' Código ', ' Taxa Indicativa ', 'data_de_hoje']]
    ultima_linha = sht.range('A' + str(sht.cells.last_cell.row)).end('up').row
    sht.range(f"A{ultima_linha + 1}").value = df_cra_cri.values

    # Selecionar a planilha (Histórico DEB)
    sht = wb.sheets['HISTORICO_DEB']

    # Colar dados no Histórico de DEB
    df_deb = df_deb[['Código', 'Taxa Indicativa']]
    df_deb['data_de_hoje'] = data_d_1
    df_deb = df_deb[['Código', 'Taxa Indicativa', 'data_de_hoje']]
    ultima_linha = sht.range('A' + str(sht.cells.last_cell.row)).end('up').row
    sht.range(f"A{ultima_linha + 1}").value = df_deb.values

# Fechar janela tkinter
def fechar_janela():
    root.destroy()

# Criar janela tkinter
def abrir_janela():
    
    # Definindo configurações de janela TK
    global root
    root = tk.Tk()
    root.title("Código Executado")

    # Definindo a largura e a altura da janela
    largura_janela = 300
    altura_janela = 200
    root.geometry(f"{largura_janela}x{altura_janela}")

    # Definindo a cor de fundo da janela
    root.configure(bg='orange')

    # Frame para centralizar os elementos verticalmente
    frame = tk.Frame(root, bg='orange')
    frame.pack(expand=True, fill=tk.BOTH)

    label = tk.Label(frame, text="Código executado com sucesso", bg='orange')
    label.pack(expand=True, pady=5)  # Diminui a distância entre a label e o botão

    botao_ok = tk.Button(frame, text="OK", command=fechar_janela, width=10)  # Aumenta a largura do botão
    botao_ok.pack(expand=True, pady=5)  # Diminui a distância entre o botão e a label

    root.mainloop()

# Definir feriados
feriados_brasileiros = pd.read_excel(
    r'C:\Users\leona\OneDrive - Instituto Presbiteriano Mackenzie\GitHub\Works\INTER\INTER_Private_Credit_Anbima_Rates\Private_Credit_Anbima_Rates\Holidays_Br.xlsx',
    'Holidays_Br'                                 
                                     )

feriados_brasileiros = feriados_brasileiros['Brazilian Holidays'].tolist()

# Criar dias uteis
cbd = CustomBusinessDay(holidays=feriados_brasileiros)

# Chama a função para obter as pastas
downloads_folder = obter_pasta_downloads_folder()
documents_folder = obter_pasta_documentos()

# Chamar função para obter as datas
data_tp, data_deb, data_cra_cri, data_d_1 = obter_datas()

# Chamar função para configurar acesso a internet
driver = configurar_acesso_internet()
#%%
# Chamar função para obter os links e entrar na internet
linhas = links_anbima(driver, data_cra_cri, data_tp)

# Chamar função para carregar os dados de debentures
df_deb = dados_deb(downloads_folder, documents_folder, data_deb)

# Chamar função para carregar os dados de CRA/CRI
df_cra_cri = daddo_cra_cri(downloads_folder, documents_folder)

# Chamar a função para criar o DataFrame
df_tp = dados_tp(linhas)

# Chamar a função para atualizar o Excel
update_excel(df_tp, df_cra_cri, df_deb, data_d_1)

# Abrir janela tkinter
abrir_janela()