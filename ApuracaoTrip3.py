from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import re

# =============================
# CONECTAR AO CHROME ABERTO
# =============================

options = webdriver.ChromeOptions()
options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")

driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, 15)

print("✅ Conectado ao Chrome já aberto")

# =============================
# LER LINKS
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

    try:
        # Espera apenas o H1
        nome = wait.until(
            EC.presence_of_element_located((By.TAG_NAME, "h1"))
        ).text

        # Pequeno scroll leve
        driver.execute_script("window.scrollBy(0, 400);")

        # Busca ranking completo
        ranking_element = wait.until(
            EC.presence_of_element_located(
                (By.XPATH, "//*[contains(text(),'N.º')]")
            )
        ).text

        # Regex capturando posição e total
        match = re.search(r"N\.º\s+([\d\.]+)\s+de\s+([\d\.]+)", ranking_element)

        if match:
            ranking = match.group(1).replace(".", "")
            total = match.group(2).replace(".", "")
        else:
            ranking = "Não encontrado"
            total = "Não encontrado"

    except Exception as e:
        print("⚠ Erro ao extrair dados:", e)
        nome = "Erro"
        ranking = "Erro"
        total = "Erro"

    dados.append({
        "Nome": nome,
        "Ranking": ranking,
        "Total": total
    })

    print(f"✔ Nome: {nome}")
    print(f"✔ Ranking: {ranking}")
    print(f"✔ Total: {total}")

# =============================
# IMPRIMIR FORMATO TABELA
# =============================

print("\n\n===== RESULTADO FINAL =====\n")

print("Nome;Ranking;Total")

for item in dados:
    print(f"{item['Nome']};{item['Ranking']};{item['Total']}")

print("\n✅ Copie tudo e cole direto no Excel.")