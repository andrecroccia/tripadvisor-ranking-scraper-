import sys
sys.stdout.reconfigure(encoding="utf-8")

import re
import time
import win32com.client as win32
from datetime import datetime

EXCEL_PATH = (
    r"C:\Users\andre.silva\OneDrive - Grupo Drumattos"
    r"\Arquivos de Sac Grupo Drumattos - SAC\Tripadvisor - Pesquisa.xlsx"
)

print("📊 Abrindo planilha...")

excel = win32.DispatchEx("Excel.Application")
excel.Visible      = False
excel.DisplayAlerts = False

wb = None
try:
    wb = excel.Workbooks.Open(EXCEL_PATH)
    time.sleep(3)  # aguarda Excel carregar o arquivo completamente
    ws_p = wb.Worksheets("Pesquisa")

    # ── Remove aba antiga se existir ─────────────────────────────────────────
    for i in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(i).Name == "Base":
            wb.Worksheets(i).Delete()
            print("  Aba antiga 'Base' removida.")
            break

    # ── Cria nova aba ────────────────────────────────────────────────────────
    ws_h = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_h.Name = "Base"

    # Cabeçalhos
    ws_h.Cells(1, 1).Value = "Data"
    ws_h.Cells(1, 2).Value = "Unidade"
    ws_h.Cells(1, 3).Value = "Ranking"
    ws_h.Cells(1, 4).Value = "Total"

    # ── Lê dados do Pesquisa em bulk ─────────────────────────────────────────
    # Linhas 2-37, colunas 1-36
    bulk = ws_p.Range(ws_p.Cells(2, 1), ws_p.Cells(37, 36)).Value
    # bulk[i][j] → linha i+2, coluna j+1

    # Encontra colunas de data (linha 2, a partir da col 6 = índice 5)
    # Aceita apenas valores que sejam datas reais ou texto "DD/MM/YYYY" reparável.
    # Ignora: "Avaliações", "Posição 05/03", "do 1º Lugar", textos sem data, etc.
    date_cols = []   # [(índice_0based, pywintypes.Time)]
    ignorados = []

    for j in range(5, 36):
        val = bulk[0][j]
        if val is None:
            continue

        # Já é um objeto data do COM (pywintypes.Time)
        if hasattr(val, "year") and hasattr(val, "month"):
            date_cols.append((j, datetime(val.year, val.month, val.day)))

        # Texto "DD/MM/YYYY" ou "DD/MM/YYYY" com "YYYY" como placeholder
        elif isinstance(val, str) and re.match(r"\d{2}/\d{2}/", val):
            ano = re.search(r"\d{4}$", val)
            texto = val if ano else val.replace("YYYY", "2026")
            try:
                dt = datetime.strptime(texto.strip(), "%d/%m/%Y")
                date_cols.append((j, dt))
            except ValueError:
                ignorados.append(val)
        else:
            ignorados.append(val)

    if ignorados:
        print(f"  Colunas ignoradas (não são datas): {ignorados}")
    print(f"  {len(date_cols)} datas válidas encontradas.")

    # Encontra coluna "Total" (para pegar o total de restaurantes da cidade)
    total_j = None
    for j in range(35, 0, -1):
        if bulk[0][j] == "Total":
            total_j = j
            break

    # ── Monta e escreve as linhas verticalmente ──────────────────────────────
    row_write = 2
    linhas_escritas = 0

    for (date_j, date_val) in date_cols:
        for i in range(1, 36):  # linhas 3-37 (índices bulk 1-35)
            unidade = bulk[i][3]   # col D = Unidade
            ranking = bulk[i][date_j]
            total   = bulk[i][total_j] if total_j is not None else None
            if unidade and ranking is not None:
                ws_h.Cells(row_write, 1).Value = date_val
                ws_h.Cells(row_write, 2).Value = unidade
                ws_h.Cells(row_write, 3).Value = ranking
                ws_h.Cells(row_write, 4).Value = total
                row_write += 1
                linhas_escritas += 1

    print(f"  {linhas_escritas} linhas gravadas.")

    # ── Formata coluna Data e cria Tabela Excel ───────────────────────────────
    ws_h.Columns(1).NumberFormat = "DD/MM/YYYY"

    tbl_range = ws_h.Range(ws_h.Cells(1, 1), ws_h.Cells(row_write - 1, 4))
    tbl = ws_h.ListObjects.Add(1, tbl_range, None, 1)
    tbl.Name = "TblHistorico"

    wb.Save()
    print(f"\n✅ Aba 'Base' criada com {linhas_escritas} linhas de histórico.")

except Exception as e:
    print(f"\n❌ Erro: {e}")
    raise

finally:
    if wb is not None:
        wb.Close(SaveChanges=False)
    excel.Quit()
