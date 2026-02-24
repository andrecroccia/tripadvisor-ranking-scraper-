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

links = [
    "https://www.tripadvisor.com.br/Restaurant_Review-g1162161-d24040493-Reviews-Camarada_Camarao_Sao_Caetano_ParkShopping_Sao_Caetano-Sao_Caetano_do_Sul_State_.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303631-d26328307-Reviews-Camarada_Camarao_Sao_Paulo_Mooca_Plaza_Shopping-Sao_Paulo_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303506-d33156947-Reviews-Camarada_Camarao_Shopping_Metropolitano_Barra-Rio_de_Janeiro_State_of_Rio_de_Jan.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g304560-d6692535-Reviews-Camarada_Camarao_Shopping_Center_Recife-Recife_State_of_Pernambuco.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303631-d21456584-Reviews-Camarada_Camarao_Shopping_Cidade_Sao_Paulo-Sao_Paulo_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303638-d25322327-Reviews-Camarada_Camarao_Aracaju_Shopping_Jardins-Aracaju_State_of_Sergipe.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303638-d14170731-Reviews-Camarada_Camarao_Aracaju_Shopping_Riomar_Aracaju-Aracaju_State_of_Sergipe.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g304560-d13164423-Reviews-Camarada_Camarao_Recife_Riomar-Recife_State_of_Pernambuco.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303624-d21410751-Reviews-Camarada_Camarao_Santo_Andre-Santo_Andre_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303631-d29358401-Reviews-Camarada_Camarao_Shopping_Lar_Center-Sao_Paulo_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303631-d27955373-Reviews-Camarada_Camarao_Shopping_Center_Norte-Sao_Paulo_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303216-d27955604-Reviews-Camarada_Camarao_Maceio_Shopping-Maceio_State_of_Alagoas.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303483-d27096052-Reviews-Camarada_Camarao_Shopping_Rio_Poty-Teresina_State_of_Piaui.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303605-d19911662-Reviews-Camarada_Camarao_Campinas_Parque_D_Pedro_Shopping-Campinas_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303546-d33094600-Reviews-Camarada_Camarao_Barra_Shopping_Sul-Porto_Alegre_State_of_Rio_Grande_do_Sul.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303623-d25322338-Reviews-Camarada_Camarao_Ribeirao_Shopping-Ribeirao_Preto_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303619-d26328255-Reviews-Camarada_Camarao_Mogi_das_Cruzes_Mogi_Shopping-Mogi_das_Cruzes_State_of_Sao_Paul.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303600-d25322342-Reviews-Camarada_Camarao_Alphaville_Shopping_Tambore-Barueri_State_of_Sao_Paulo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303506-d21410749-Reviews-Camarada_Camarao_Rio_de_Janeiro_Riosul_Shopping-Rio_de_Janeiro_State_of_Rio_de_J.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303506-d21410761-Reviews-Camarada_Camarao_Rio_de_Janeiro_Shopping_Nova_America-Rio_de_Janeiro_State_of_Ri.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303506-d23734686-Reviews-Camarada_Camarao_Shopping_Park_Jacarepagua-Rio_de_Janeiro_State_of_Rio_de_Janeir.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303506-d10264489-Reviews-Camarada_Camarao_Rio_de_Janeiro_New_York_City_Center-Rio_de_Janeiro_State_of_Rio.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303293-d17614880-Reviews-Camarada_Camarao_Fortaleza-Fortaleza_State_of_Ceara.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303506-d2622185-Reviews-Camarada_Camarao_Rio_de_Janeiro_Rio_Design_Barra-Rio_de_Janeiro_State_of_Rio_de_J.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303320-d25001538-Reviews-Camarada_Camarao_Vitoria_Shopping_Vitoria-Vitoria_State_of_Espirito_Santo.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g673267-d27096058-Reviews-Camarada_Camarao_Shopping_da_Ilha-Sao_Luis_State_of_Maranhao.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303322-d23734692-Reviews-Camarada_Camarao_Brasilia_Shopping_ID-Brasilia_Federal_District.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303272-d24175385-Reviews-Camarada_Camarao_Salvador_Shopping_Barra-Salvador_State_of_Bahia.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303272-d19140672-Reviews-Camarada_Camarao_Salvador_Salvador_Shopping-Salvador_State_of_Bahia.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303428-d19911653-Reviews-Camarada_Camarao_Joao_Pessoa_Mag_Shopping-Joao_Pessoa_State_of_Paraiba.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303404-d24040497-Reviews-Camarada_Camarao_Belem_Shopping_Boulevard_Belem-Belem_State_of_Para.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303324-d26328326-Reviews-Camarada_Camarao_Goiania_Shopping-Goiania_State_of_Goias.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g303235-d24175476-Reviews-Camarada_Camarao_Manaus_Manauara_Shopping-Manaus_Amazon_River_State_of_Amazonas.html",
    "https://www.tripadvisor.com.br/Restaurant_Review-g2342764-d33591524-Reviews-Camarada_Camarao_Buriti_Shopping-Aparecida_De_Goiania_State_of_Goias.html",

]

dados = []

# =============================
# LOOP PRINCIPAL
# =============================

for link in links:
    print(f"\n🔎 Acessando: {link}")
    
    driver.get(link)
    
    time.sleep(random.uniform(4, 7))
    
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight/3);")
    time.sleep(random.uniform(2, 4))
    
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