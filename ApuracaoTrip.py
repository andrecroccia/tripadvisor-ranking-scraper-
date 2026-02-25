from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import random
import re

# =============================
# CONECTAR AO CHROME ABERTO
# =============================

options = webdriver.ChromeOptions()
options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")

driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 20)

print("✅ Conectado ao Chrome já aberto")

# =============================
# LISTA DE LINKS
# =============================

with open("links.txt", "r", encoding="utf-8") as file:
    links = [linha.strip() for linha in file if linha.strip()]

dados = []

# =============================
# LOOP PRINCIPAL
# =============================

for link in links:
    print(f"\n🔎 Acessando: {link}")
    
    driver.get(link)
    
    time.sleep(random.uniform(2, 3.5))
    
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight/3);")
    time.sleep(random.uniform(0.6, 1.2))
    
    try:
        # Nome
        nome = wait.until(
            EC.presence_of_element_located((By.TAG_NAME, "h1"))
        ).text
        
        # Ranking
        ranking_texto = wait.until(
            EC.presence_of_element_located(
                (By.XPATH, "//*[contains(text(),'N.º')]")
            )
        ).text
        match = re.search(r"N\.º\s+([\d\.]+)", ranking_texto)
        ## match = re.search(r"N\.º\s+(\d+)", ranking_texto)
        ranking = match.group(1) if match else "Não encontrado"
        
    except Exception as e:
        print("⚠ Erro ao extrair dados:", e)
        nome = "Erro"
        ranking = "Erro"
    
    dados.append({
        "Nome": nome,
        "Ranking": ranking
    })
    
    print(f"✔ Nome: {nome}")
    print(f"✔ Ranking: {ranking}")

# =============================
# IMPRIMIR FORMATO TABELA
# =============================

print("\n\n===== RESULTADO FINAL =====\n")

print("Nome;Ranking")

for item in dados:
    print(f"{item['Nome']};{item['Ranking']}")

print("\n✅ Copie tudo e cole direto no Excel.")