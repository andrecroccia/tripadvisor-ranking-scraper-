import os
import re
import sys
import time
import random
import subprocess
from datetime import date, datetime

sys.stdout.reconfigure(encoding="utf-8")
import win32com.client as win32
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ─── CONFIGURAÇÕES ──────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LINKS_FILE = os.path.join(SCRIPT_DIR, "links.txt")
EXCEL_PATH = (
    r"C:\Users\andre.silva\OneDrive - Grupo Drumattos"
    r"\Arquivos de Sac Grupo Drumattos - SAC\Tripadvisor - Pesquisa.xlsx"
)
TODAY      = date.today()
TODAY_STR  = TODAY.strftime("%d/%m/%Y")   # ex: 23/06/2026 (só para exibir no print)
TODAY_DATE = datetime(TODAY.year, TODAY.month, TODAY.day)  # objeto data real para o Excel

# ─── PARTE 1: SCRAPING ──────────────────────────────────────────────────────────

# Abre o Chrome com porta de depuração (igual ao método manual do ApuracaoTrip4.py)
CHROME_PATHS = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
]
chrome_exe = next((p for p in CHROME_PATHS if os.path.exists(p)), None)
if not chrome_exe:
    raise RuntimeError("Chrome não encontrado. Verifique o caminho de instalação.")

CHROME_PROFILE = os.path.join(SCRIPT_DIR, "chrome_perfil_scraper")
chrome_proc = subprocess.Popen([
    chrome_exe,
    "--remote-debugging-port=9222",
    f"--user-data-dir={CHROME_PROFILE}",
    "--no-first-run",
    "--no-default-browser-check",
    "--start-maximized",
])
print("⏳ Aguardando Chrome iniciar...")
time.sleep(5)

# Conecta ao Chrome já aberto via debuggerAddress (mesma abordagem do ApuracaoTrip4.py)
options = webdriver.ChromeOptions()
options.add_experimental_option("debuggerAddress", "127.0.0.1:9222")
driver = webdriver.Chrome(options=options)
wait   = WebDriverWait(driver, 20)
print("✅ Conectado ao Chrome\n")

with open(LINKS_FILE, "r", encoding="utf-8") as f:
    links = [linha.strip() for linha in f if linha.strip()]

scraped = {}   # { nome_tripadvisor: {"ranking": int|None, "total": int|None} }

for link in links:
    print(f"🔎 {link}")
    driver.get(link)
    time.sleep(random.uniform(3, 5))
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight / 3);")
    time.sleep(random.uniform(2, 4))
    try:
        nome = wait.until(
            EC.presence_of_element_located((By.TAG_NAME, "h1"))
        ).text
        ranking_text = wait.until(
            EC.presence_of_element_located((By.XPATH, "//*[contains(text(),'N.º')]"))
        ).text
        m       = re.search(r"N\.º\s+([\d\.]+)\s+de\s+([\d\.]+)", ranking_text)
        ranking = int(m.group(1).replace(".", "")) if m else None
        total   = int(m.group(2).replace(".", "")) if m else None
        scraped[nome] = {"ranking": ranking, "total": total}
        print(f"  ✔ {nome}: #{ranking} de {total}")
    except Exception as e:
        print(f"  ⚠ Erro: {e}")

print(f"\n📋 {len(scraped)} restaurantes coletados.\n")

# ─── PARTE 2: EXCEL (win32com — Excel atualiza fórmulas e tabelas internamente) ─

def atualizar_excel():
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible       = False
    excel.DisplayAlerts = False
    wb = None
    try:
        wb = excel.Workbooks.Open(EXCEL_PATH)
        time.sleep(5)

        # ── Aba Apuração ──────────────────────────────────────────────────────
        ws_a     = wb.Worksheets("Apuração")
        last_row = ws_a.Cells(ws_a.Rows.Count, 1).End(-4162).Row
        if last_row >= 2:
            ws_a.Range(ws_a.Cells(2, 1), ws_a.Cells(last_row, 3)).ClearContents()
        for i, (nome, vals) in enumerate(scraped.items(), start=2):
            ws_a.Cells(i, 1).Value = nome
            ws_a.Cells(i, 2).Value = vals["ranking"]
            ws_a.Cells(i, 3).Value = vals["total"]
        print("  ✔ Aba 'Apuração' atualizada")

        # ── Mapeamento Nome TripAdvisor → Unidade ─────────────────────────────
        ws_p = wb.Worksheets("Pesquisa")
        nome_para_unidade = {}
        for row in range(3, 38):
            nome    = ws_p.Cells(row, 3).Value
            unidade = ws_p.Cells(row, 4).Value
            if nome and unidade:
                nome_para_unidade[nome] = unidade

        # ── Remove linhas de hoje já existentes (duplicata / texto→data) ──────
        ws_h = wb.Worksheets("Base")
        r = ws_h.Cells(ws_h.Rows.Count, 1).End(-4162).Row
        removidas = 0
        while r >= 2:
            v = ws_h.Cells(r, 1).Value
            eh_hoje = (
                (isinstance(v, str) and v == TODAY_STR) or
                (hasattr(v, "year") and v.year == TODAY.year
                 and v.month == TODAY.month and v.day == TODAY.day)
            )
            if eh_hoje:
                ws_h.Rows(r).Delete()
                removidas += 1
            r -= 1
        if removidas:
            print(f"  ℹ {removidas} linhas antigas de hoje removidas")

        # ── Appenda novas linhas ───────────────────────────────────────────────
        last_row = ws_h.Cells(ws_h.Rows.Count, 1).End(-4162).Row
        nao_encontrados = []
        for nome, vals in scraped.items():
            unidade = nome_para_unidade.get(nome)
            if not unidade:
                nao_encontrados.append(nome)
                unidade = nome
            last_row += 1
            ws_h.Cells(last_row, 1).Value = TODAY_DATE
            ws_h.Cells(last_row, 2).Value = unidade
            ws_h.Cells(last_row, 3).Value = vals["ranking"]
            ws_h.Cells(last_row, 4).Value = vals["total"]

        if nao_encontrados:
            print(f"  ⚠ Unidade não encontrada (usou nome completo): {nao_encontrados}")
        print(f"  ✔ {len(scraped)} linhas adicionadas em 'Base' ({TODAY_STR})")

        wb.Save()
        print(f"\n✅ Concluído! Apuração de {TODAY_STR} salva na planilha.")

    finally:
        time.sleep(2)
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
            excel.Quit()
        except Exception:
            pass

# ── Tenta atualizar o Excel; se Excel estiver ocupado (outro script rodando),
#    aguarda 45s e tenta de novo (até 4 tentativas)
print("📊 Abrindo planilha...")
RPC_REJECTED = -2147418111
for tentativa in range(1, 5):
    try:
        atualizar_excel()
        break
    except Exception as e:
        cod = getattr(e, "args", [None])[0]
        if cod == RPC_REJECTED and tentativa < 4:
            print(f"  ⚠ Excel ocupado (outro script em execução?). Aguardando 45s... (tentativa {tentativa}/3)")
            time.sleep(45)
        else:
            print(f"\n❌ Erro ao atualizar planilha: {e}")
            raise

# Fecha o Chrome aberto pelo script
try:
    driver.quit()
except Exception:
    pass
try:
    chrome_proc.terminate()
except Exception:
    pass
