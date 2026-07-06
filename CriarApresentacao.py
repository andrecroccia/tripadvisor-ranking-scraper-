import sys
sys.stdout.reconfigure(encoding="utf-8")

import time
import win32com.client as win32

EXCEL_PATH = (
    r"C:\Users\andre.silva\OneDrive - Grupo Drumattos"
    r"\Arquivos de Sac Grupo Drumattos - SAC\Tripadvisor - Pesquisa.xlsx"
)
N = 100000  # linhas máximas na Base (cobre muitos anos de dados)

print("📊 Abrindo planilha...")

excel = win32.DispatchEx("Excel.Application")
excel.Visible      = False
excel.DisplayAlerts = False

wb = None
try:
    wb = excel.Workbooks.Open(EXCEL_PATH)
    time.sleep(3)

    ws_p = wb.Worksheets("Pesquisa")

    # ── Remove aba antiga se existir ─────────────────────────────────────────
    for i in range(wb.Worksheets.Count, 0, -1):
        if wb.Worksheets(i).Name in ("Apresentacao", "Apresentação"):
            wb.Worksheets(i).Delete()
            print("  Aba antiga removida.")
            break

    ws_ap = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws_ap.Name = "Apresentacao"   # sem acento para evitar nome reservado

    # ── Lê UF e Unidade do Pesquisa ──────────────────────────────────────────
    unidades = []   # [(uf, unidade_curto), ...]
    for row in range(3, 38):
        uf      = ws_p.Cells(row, 2).Value   # col B = UF
        unidade = ws_p.Cells(row, 4).Value   # col D = Unidade (código curto)
        if unidade:
            unidades.append((uf or "", unidade))

    print(f"  {len(unidades)} unidades encontradas.")

    # ── Título na linha 1 ────────────────────────────────────────────────────
    ws_ap.Cells(1, 1).Value = "Apresentação Ranking TripAdvisor"

    # ── Cabeçalhos na linha 2 ─────────────────────────────────────────────────
    cabecalhos = [
        "UF",
        "Unidade",
        "Primeira Apuração",
        "Semana Anterior",
        "Semana Atual",
        "Dif",
        "Total",
        "Primeiro Lugar",
    ]
    for j, h in enumerate(cabecalhos, 1):
        ws_ap.Cells(2, j).Value = h

    # ── Linhas de dados com fórmulas ──────────────────────────────────────────
    # Base!A = Data | Base!B = Unidade | Base!C = Ranking | Base!D = Total

    for idx, (uf, unidade) in enumerate(unidades):
        r  = idx + 3      # linha Excel (começa na 3)
        bu = f"B{r}"      # referência à célula Unidade nesta linha

        # A: UF — valor fixo
        ws_ap.Cells(r, 1).Value = uf

        # B: Unidade — valor fixo
        ws_ap.Cells(r, 2).Value = unidade

        # C: Primeira Apuração
        ws_ap.Cells(r, 3).Formula = (
            f"=IFERROR(XLOOKUP(1,"
            f"(Base!$B$2:$B${N}={bu})*(Base!$A$2:$A${N}=MINIFS(Base!$A$2:$A${N},Base!$B$2:$B${N},{bu})),"
            f"Base!$C$2:$C${N},0),\"\")"
        )

        # D: Semana Anterior — 2ª data mais recente
        ws_ap.Cells(r, 4).Formula = (
            f"=IFERROR(XLOOKUP(1,"
            f"(Base!$B$2:$B${N}={bu})*"
            f"(Base!$A$2:$A${N}=LARGE(FILTER(Base!$A$2:$A${N},Base!$B$2:$B${N}={bu}),2)),"
            f"Base!$C$2:$C${N},0),\"\")"
        )

        # E: Semana Atual — data mais recente
        ws_ap.Cells(r, 5).Formula = (
            f"=IFERROR(XLOOKUP(1,"
            f"(Base!$B$2:$B${N}={bu})*(Base!$A$2:$A${N}=MAXIFS(Base!$A$2:$A${N},Base!$B$2:$B${N},{bu})),"
            f"Base!$C$2:$C${N},0),\"\")"
        )

        # F: Dif = Anterior - Atual  (positivo = melhorou de posição)
        ws_ap.Cells(r, 6).Formula = f"=IFERROR(D{r}-E{r},\"\")"

        # G: Total restaurantes (da apuração mais recente)
        ws_ap.Cells(r, 7).Formula = (
            f"=IFERROR(XLOOKUP(1,"
            f"(Base!$B$2:$B${N}={bu})*(Base!$A$2:$A${N}=MAXIFS(Base!$A$2:$A${N},Base!$B$2:$B${N},{bu})),"
            f"Base!$D$2:$D${N},0),\"\")"
        )

        # H: Primeiro Lugar — preenchimento manual (fica em branco)

    # ── Cria Tabela Excel ─────────────────────────────────────────────────────
    last_data_row = 2 + len(unidades)
    tbl_range = ws_ap.Range(ws_ap.Cells(2, 1), ws_ap.Cells(last_data_row, 8))
    tbl = ws_ap.ListObjects.Add(1, tbl_range, None, 1)
    tbl.Name = "TblApresentacao"

    # ── Auto-ajusta largura das colunas ───────────────────────────────────────
    ws_ap.Columns("A:H").AutoFit()

    wb.Save()
    print(f"\n✅ Aba 'Apresentacao' criada com {len(unidades)} linhas.")
    print("   Formulas automáticas: Primeira Apuração, Semana Anterior, Semana Atual, Dif, Total.")
    print("   Coluna 'Primeiro Lugar' está em branco — preencha manualmente.")

except Exception as e:
    print(f"\n❌ Erro: {e}")
    raise

finally:
    if wb is not None:
        wb.Close(SaveChanges=False)
    excel.Quit()
