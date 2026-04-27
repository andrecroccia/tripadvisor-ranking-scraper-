import pandas as pd
import time
import json
from google import genai

# --- CONFIGURAÇÕES ---
EXCEL_PATH = r"C:\Users\andre.silva\OneDrive - Grupo Drumattos\Arquivos de Sac Grupo Drumattos - SAC\relatorio_relacionamento_cliente_queixas.xlsx"
SHEET_NAME = "Base Geral"
GEMINI_API_KEY = "AIzaSyCYl5rC65sl-DZq7tCS9jwvy9a4lBf43aQ"

client_ai = genai.Client(api_key=GEMINI_API_KEY)

def classify_with_gemini(relato):
    if not relato or len(str(relato).strip()) < 3: return "Atenção"
    try:
        response = client_ai.models.generate_content(
            model='gemini-2.0-flash',
            contents=f"Classifique em um destes: Impróprio, Sabor, Quantidade, Atenção, Baixa qualidade, Atraso, Embalagem, Entregador, Contato. Relato: {relato}. Responda apenas o JSON: {{\"subtipo\": \"NOME\"}}",
            config={'response_mime_type': 'application/json'}
        )
        return json.loads(response.text).get("subtipo", "Outros")
    except: return "Erro"

def main():
    print("--- MODO ULTRA-RÁPIDO (PANDAS) ---")
    print("Filtrando Canal 'iFood' e Subtipo vazio...")

    try:
        # Lê a planilha inteira de uma vez (muito mais rápido que openpyxl)
        df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)

        # FAZ O FILTRO IGUAL VOCÊ FAZ MANUALMENTE
        # Tradução: Me dê as linhas onde CANAL é ifood E SUBTIPO está vazio/nulo
        mask = (df['CANAL'].str.lower() == 'ifood') & (df['SUBTIPO'].isna() | (df['SUBTIPO'].astype(str).str.strip() == ""))
        
        pendencias = df[mask]
        total = len(pendencias)

        if total == 0:
            print("Nenhuma pendência encontrada. Tudo em dia!")
            return

        print(f"Encontradas {total} linhas para classificar. Iniciando...")

        # Processa apenas o que foi filtrado
        for idx, row in pendencias.iterrows():
            relato = row['RELATO']
            print(f"[*] Classificando relato da linha {idx + 2}...") # +2 ajusta pro Excel
            
            resultado = classify_with_gemini(relato)
            df.at[idx, 'SUBTIPO'] = resultado
            
            print(f"    -> Resultado: {resultado}")
            time.sleep(4) # Respeita o limite do plano grátis

        print("Salvando alterações no arquivo...")
        df.to_excel(EXCEL_PATH, index=False, sheet_name=SHEET_NAME)
        print("--- SUCESSO! ARQUIVO ATUALIZADO ---")

    except Exception as e:
        print(f"Erro: {e}\nCertifique-se de que os nomes das colunas estão certos.")

if __name__ == "__main__":
    main()