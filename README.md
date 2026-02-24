# TripAdvisor Ranking Scraper

Script para extrair o ranking (posição) de restaurantes no TripAdvisor.

## Requisitos

- Python 3.10+
- Google Chrome
- Chrome aberto em modo debug

## Como usar

1. Abrir Chrome em modo debug:

chrome.exe --remote-debugging-port=9222 --user-data-dir="C:\chrome_debug"

2. Instalar dependências:

pip install -r requirements.txt

3. Rodar o script:

python scraper.py
