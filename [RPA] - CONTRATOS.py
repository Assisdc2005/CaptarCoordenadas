from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import Select
import pyautogui
import time
import pandas as pd
import os
import shutil

driver_path = r"C:\Users\matheus.assis\Downloads\msedgedriver.exe"
service = Service(driver_path)
driver = webdriver.Edge(service=service)

driver.get("https://bireport.amaggi.com.br/Report/index/MzE3?rhversion=20250929131948-1")
driver.maximize_window()

time.sleep(10)

x, y = 893, 310

pyautogui.click(x, y)
print(f"Primeiro clique realizado em X={x}, Y={y} > Operacional")
time.sleep(3)

x, y = 1185, 391

pyautogui.click(x, y)
print(f"Segundo clique realizado em X={x}, Y={y} > Contratos pendentes")
time.sleep(3)

x, y = 1278, 162

pyautogui.click(x, y)
print(f"Terceiro clique realizado em X={x}, Y={y} > Contratos pendentes de criação")
time.sleep(3)

x, y = 1299, 411
pyautogui.click(x, y)
print(f"Quarto clique realizado em X={x}, Y={y} > Tres pontinhos")

time.sleep(3)

x, y = 1302, 396
pyautogui.click(x, y)
time.sleep(3)
x, y = 1204, 410

pyautogui.click(x, y)
print(f"Quinto será realizado em X={x}, Y={y} > Exportar dados")
time.sleep(4)

x, y = 985, 608
print(f"Sexto será realizado em X={x}, Y={y} > Exportar dados")

pyautogui.click(x, y)

x, y = 975, 664

pyautogui.click(x, y)

x, y = 936, 660

pyautogui.click(x, y)

print("Clique no botão Exportar realizado com sucesso!")
time.sleep(5)

# Abre nova aba
driver.switch_to.default_content()

# Navega para o Coupa na mesma aba
driver.get("https://amaggi.coupahost.com/contracts/list")
driver.maximize_window()
# Espera o elemento principal carregar
wait = WebDriverWait(driver, 10)
clique = wait.until(EC.element_to_be_clickable((By.ID, "si_contract")))
clique.click()

wait = WebDriverWait(driver, 20)
select_element = wait.until(
    EC.presence_of_all_elements_located(
        (By.CSS_SELECTOR, "select.cond_col_select[aria-label='Filtrar por']")
    )
)[0]


driver.execute_script("""
arguments[0].value = 'id'; 
arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
""", select_element)

print("Select alterado para 'ID do contrato' via JS")

#LER EXCEL

pasta = r"C:\Users\matheus.assis\Downloads"

for arquivo in os.listdir(pasta):
    if "data" in arquivo.lower() and arquivo.endswith(".xlsx"):
        excel_path = os.path.join(pasta, arquivo)
        print(f"Arquivo encontrado: {excel_path}")

        df = pd.read_excel(excel_path, sheet_name="Export")

        # Coluna G (índice 6) com dias
        col_f = df.iloc[:, 6].astype(str).str[:3]
        dias = pd.to_numeric(col_f, errors="coerce")

        filtro = dias > 30

        # Coluna C (índice 2)
        valores_para_inserir = df.loc[filtro, df.columns[2]]

        excecoes = ()
        # Converte para int e já filtra exceções
        valores_para_processar = [int(v) for v in valores_para_inserir if int(v) not in excecoes]

        print("Contratos que serão processados (dias > 30 e não estão em exceção):")
        print(valores_para_processar)
        break
else:
    print("Nenhum arquivo com 'data' no nome foi encontrado.")

pasta_destino = r"C:\Users\matheus.assis\Downloads\Processados"
os.makedirs(pasta_destino, exist_ok=True)

# Monta caminho de destino
destino_path = os.path.join(pasta_destino, os.path.basename(excel_path))

# Move o arquivo
shutil.move(excel_path, destino_path)

#PARTE 3 - ABRIR COUPA

time.sleep(4)

for valor in valores_para_processar:
    input_box = wait.until(
        EC.visibility_of_element_located(
            (By.CSS_SELECTOR, "input.cond_comparator[aria-label='Filtrar texto']")
        )
    )
    input_box.clear()
    input_box.send_keys(str(int(valor)))  # remove casas decimais
    input_box.send_keys(Keys.ENTER)
    time.sleep(2)  # aguarda resultados carregarem


    try:
        # Verifica se o botão "Excluir contrato" aparece
        botao_excluir = driver.find_element(
            By.CSS_SELECTOR,
            "img.icon_button.sprite-delete[title='Excluir contrato']"
        )
        botao_excluir.click()

        print(f"Contrato {valor} encontrado e excluído.")

        # Aguarda e clica no botão de confirmação do alerta
        botao_confirmar = wait.until(
            EC.element_to_be_clickable(
                (By.CSS_SELECTOR, "button.swal-button.swal-button--confirm.button.blue")
            )
        )
        botao_confirmar.click()
        print("Confirmação de exclusão clicada.")
        time.sleep(2)

    except:
        print(f"Contrato {valor} não encontrado, próximo valor.")

driver.quit()
