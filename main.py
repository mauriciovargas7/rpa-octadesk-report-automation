from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime, timedelta
import pandas as pd
import time
import os
import shutil
import re


DataFim = datetime.now()
DataIni = DataFim - timedelta(days=20)

# formata string
DataFim_string = DataFim.strftime("%d-%m-%Y")
DataIni_string = DataIni.strftime("%d-%m-%Y")
#DataIni_string = "01/01/2025"
DataRel = DataIni_string + " - " + DataFim_string

print(DataRel)

Path_download = os.path.join(os.path.expanduser("~"), "Downloads")
caminho_pbix = os.path.join(Path_download, "Conversas.pbix")

# pasta que o script está rodando
pasta_atual = os.getcwd()


for arquivos in os.listdir(pasta_atual):
    if "Total de conversas" in arquivos:
        os.remove(os.path.join(pasta_atual, arquivos))
        print("arquivo removido:(pasta_atual, arquivos)")


url_login = "https://url/login"
url_reports = "https://url/reports"

usuario = "user"
senha = "Password"

# Acessa Web service
#service = Service(ChromeDriverManager().install())
options = webdriver.ChromeOptions()
driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, timeout=60) 
driver.maximize_window()
driver.get(url_login)

WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.ID, "email"))).clear()
driver.find_element(By.ID, "email").send_keys(usuario) 

driver.find_element(By.XPATH, "//input[@placeholder='Digite sua senha']").clear()
driver.find_element(By.XPATH, "//input[@placeholder='Digite sua senha']").send_keys(senha)

driver.find_element(By.XPATH, "//button[@type='submit']").click()


WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.XPATH, "//*[@id='octa-navigation']/div[1]/nav/a[5]")))
driver.find_element(By.XPATH, "//*[@id='octa-navigation']div[1]/nav/a[5]").click()

time.sleep(5)

driver.find_element(By.XPATH, "//*[@id='octa-navigation']div/").click()
time.sleep(3)
driver.find_element(By.XPATH, "//*[@id='octa-navigation']/div/div[1]//div[2]").click()

# fecha menu / espera a logo carregar
logo = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.XPATH, "//img[@alt='Octadesk']")))
# faz hover na logo
ActionChains(driver).move_to_element(logo).perform()

# agora espera o botão ficar clicável
botao_menu = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.XPATH, "//button[@data-cy='toggle_main_menu']")))

# passa o mouse no botão e clica
ActionChains(driver).move_to_element(botao_menu).click().perform()

# - acessa o IFRAME
iframe = driver.find_element(By.XPATH, "//iframe[contains(@src, 'embed/main/home/reports')]")
driver.switch_to.frame(iframe)

time.sleep(3)

# Clica no link dentro do iframe
driver.find_element(By.XPATH, "//a[contains(text(), 'Total de conversas')]").click()

time.sleep(3)

driver.find_element(By.XPATH, "/html/body//div[2]/div/div/input").click()

#limpa campo
driver.find_element(By.XPATH, "/html/body/div[1]/div/input").clear()

time.sleep(5)

#insere data
driver.find_element(By.XPATH, "/html/body/div[1]/div/div/input").send_keys(DataRel)
#aplica
driver.find_element(By.XPATH, "/html/body/div[3]/div/button[1]").click()

time.sleep(3)

#clica exportar relatório
driver.find_element(By.XPATH, "//*[@id='home']/div[2]/div/section/header/div[2]/div/button").click()

time.sleep(3)

# Acessa o iframe padrão (menu)
driver.switch_to.default_content()

WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.XPATH, '//a[@data-cy="menuItem_notification"]'))).click()

time.sleep(3)

# Acessa o iframe de notificação
#iframe = driver.find_element(By.XPATH, "//iframe[contains(@src, 'embed/notification-center')]")
#driver.switch_to.frame(iframe)

WebDriverWait(driver, 90).until(EC.element_to_be_clickable((By.XPATH, "//div[contains(@class,'py-2 flex items-start')]"))).click()

# botão download
elemento = driver.find_element(By.XPATH, "//button[@aria-label='download-outline']").click()

time.sleep(10)

WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.XPATH, '//a[@data-cy="menuItem_notification"]'))).click()
WebDriverWait(driver, 15).until(EC.element_to_be_clickable((By.XPATH, '//a[@data-cy="menuItem_notification"]'))).click()

# botão apaga
elemento = driver.find_element(By.XPATH, "/html/body/div[1]/div/button").click()


# -------------------------------------------------------------------------------------
while True:
    encontrado = False

    for file_name in os.listdir(Path_download):

        if "Total de conversas" in file_name and not file_name.endswith(".crdownload"):
            encontrado = True
            path_file = os.path.join(Path_download, file_name)
            print(f"Arquivo encontrado: {path_file}")
            file_name_xls = file_name

    if not encontrado:
        print("Aguardando arquivo com 'Total de conversas' na pasta Downloads...")
        time.sleep(2)

    if encontrado:
        break 

time.sleep(15)


# importa excel
Excel = pd.read_excel(path_file)

# Caminho final do arquivo após mover
destino = os.path.join(pasta_atual, file_name_xls)

# Move o arquivo
shutil.move(path_file, destino)

print("pasta atual:", pasta_atual)
print("arquivo bruto:", file_name_xls)
print("arquivo filtrado:", path_file)

# ------------------------------------------------------------------------------------------------

#df_filtrado = Excel[["ID", "Nome do solicitante", "Organização do solicitante", "Data e hora de entrada", "Data e hora de encerramento", "Tags"]].copy()
df_filtrado = Excel.copy()


# Primeiro, divide a string pela vírgula
tags_split = df_filtrado['Tags'].str.split(',', expand=True)

# Extrai os valores de cada campo com base nas palavras-chave

df_filtrado['Tipo'] = df_filtrado['Tags'].str.extract(r'Tipo:\s*([^,]*)')
df_filtrado['Acesso'] = df_filtrado['Tags'].str.extract(r'Ass:\s*([^,]*)')
df_filtrado['Solução'] = df_filtrado['Tags'].str.extract(r'Sol:\s*([^,]*)')
df_filtrado['Condomínio'] = df_filtrado['Tags'].str.extract(r'Cond:\s*([^,]*)')

# formata hora
df_filtrado['DataHoraEntrada'] = pd.to_datetime(
    df_filtrado['Data e hora de entrada'], format='%d/%m/%Y %H:%M', errors='coerce'
)

df_filtrado['DataHoraEncerramento'] = pd.to_datetime(
    df_filtrado['Data e hora de encerramento'], format='%d/%m/%Y %H:%M', errors='coerce'
)

# define status
df_filtrado['Status'] = df_filtrado['DataHoraEncerramento'].apply(
    lambda x: 'Em aberto' if pd.isna(x) else 'Concluído'
)

df_filtrado['Prioridade'] = 'N/A'

df_filtrado.rename(columns={
    'Ass': 'Acesso',
    'Sol': 'Solução',
    'Cond': 'Condomínio'
}, inplace=True)

df_filtrado['Prioridade'] = df_filtrado['Prioridade'].replace({
    'Medio': 'Médio',
    'medio': 'Médio',
    'Baixo': 'Baixo',
    'Alto': 'Alto',
    'Médio': 'Médio' 
})

df_filtrado['Prioridade'] = df_filtrado['Tags'].str.extract(r'^(Alto|M[eé]dio|Baixo)', flags=re.IGNORECASE)

#  reordena
colunas = df_filtrado.columns.tolist()
idx_tags = colunas.index('Tags')
colunas.insert(idx_tags + 1, colunas.pop(colunas.index('Prioridade')))
df_filtrado = df_filtrado[colunas]

df_filtrado = df_filtrado.fillna('N/A')

#df_filtrado.to_excel(os.path.join(pasta_atual, 'Df_Fill.xlsx'), index=False)

# Caminho do arquivo já existente
path_arquivo_fill = os.path.join(pasta_atual, 'Df_Fill.xlsx')
df_arquivo_fill = pd.read_excel(path_arquivo_fill)

# Substitui "-" por NaN nas colunas de data/hora
df_arquivo_fill['Data e hora de encerramento'] = df_arquivo_fill['Data e hora de encerramento'].replace("N/A", pd.NA)
df_arquivo_fill['Data e hora de encerramento'] = df_arquivo_fill['Data e hora de encerramento'].replace("-", pd.NA)
df_arquivo_fill['Tempo de espera após atribuição'] = df_arquivo_fill['Tempo de espera após atribuição'].replace("-", "null")
df_arquivo_fill['Tempo de espera'] = df_arquivo_fill['Tempo de espera'].replace("-", "null")

df_filtrado['Data e hora de encerramento'] = df_filtrado['Data e hora de encerramento'].replace("N/A", pd.NA)
df_filtrado['Data e hora de encerramento'] = df_filtrado['Data e hora de encerramento'].replace("-", pd.NA)
df_filtrado['Tempo de espera após atribuição'] = df_filtrado['Tempo de espera após atribuição'].replace("-", "null")
df_filtrado['Tempo de espera'] = df_filtrado['Tempo de espera'].replace("-", "null")

# tira canceladas
df_arquivo_fill = df_arquivo_fill[~df_arquivo_fill['Solução'].str.contains('Cancelar chamado', case=False, na=False, regex=False)]
df_filtrado = df_filtrado[~df_filtrado['Solução'].str.contains('Cancelar chamado', case=False, na=False, regex=False)]

# tira valores maiores que 20h
m1 = pd.to_timedelta(df_arquivo_fill['Tempo de espera'], errors='coerce') >= pd.Timedelta(hours=20)
df_arquivo_fill.loc[m1, 'Tempo de espera'] = "null"

m2 = pd.to_timedelta(df_filtrado['Tempo de espera'], errors='coerce') >= pd.Timedelta(hours=20)
df_filtrado.loc[m2, 'Tempo de espera'] = "null"

m1 = pd.to_timedelta(df_arquivo_fill['Tempo de espera após atribuição'], errors='coerce') >= pd.Timedelta(hours=20)
df_arquivo_fill.loc[m1, 'Tempo de espera após atribuição'] = "null"

m2 = pd.to_timedelta(df_filtrado['Tempo de espera após atribuição'], errors='coerce') >= pd.Timedelta(hours=20)
df_filtrado.loc[m2, 'Tempo de espera após atribuição'] = "null"


# Mescla os dois, removendo duplicatas com base em uma chave (ex: 'ID')
df_mesclado = pd.concat([df_filtrado, df_arquivo_fill], ignore_index=True)

# Remove duplicatas, mantendo os dados mais recentes (últimos do concat)
df_mesclado = df_mesclado.drop_duplicates(subset='ID', keep='first')

# Salva de volta no mesmo arquivo
df_mesclado.to_excel(path_arquivo_fill, index=False)

time.sleep(10)

print("Arquivo salvo.")
driver.close()

# ----------------------------------------------------------------------------------------------------------------------------


