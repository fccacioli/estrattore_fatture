import os
import json
import time
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
from google import genai
from google.genai import types, errors
from pypdf import PdfReader
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# --- IMPOSTAZIONI ---
load_dotenv()
client = genai.Client(
    api_key=os.getenv("GEMINI_API_KEY"),
    # Se un modello non risponde entro 30 secondi, smettiamo di aspettarlo
    http_options=types.HttpOptions(timeout=30_000),  # in millisecondi
)
# Modelli da usare in ordine: il primo e' il principale, gli altri sono di riserva
MODELLI = ["gemini-3.5-flash-lite", "gemini-3.8-flash"]
CARTELLA_FATTURE = Path("fatture")
FILE_EXCEL = "fatture_estratte.xlsx"

# Le istruzioni che diamo all'AI: cosa cercare e in che formato restituirlo
ISTRUZIONI = """
Sei un assistente che estrae dati dalle fatture italiane.
Leggi il testo della fattura qui sotto e restituisci SOLO un oggetto JSON
con esattamente queste chiavi:

- "fornitore": nome dell'azienda che ha emesso la fattura
- "partita_iva": partita IVA del fornitore
- "numero": numero della fattura
- "data": data della fattura nel formato GG/MM/AAAA
- "imponibile": importo senza IVA, come numero (es. 295.00)
- "iva": importo dell'IVA, come numero (es. 64.90)
- "totale": importo totale da pagare, come numero (es. 359.90)

Se un dato non c'e', usa null. Non aggiungere altro testo oltre al JSON.
"""


def leggi_testo_pdf(percorso):
    """Apre un PDF e restituisce tutto il testo che contiene."""
    lettore = PdfReader(percorso)
    testo = ""
    for pagina in lettore.pages:
        testo += pagina.extract_text() + "\n"
    return testo


def chiedi_al_modello(modello, testo):
    """Fa UNA richiesta a UN modello e restituisce i dati estratti."""
    risposta = client.models.generate_content(
        model=modello,
        contents=ISTRUZIONI + "\n\nTESTO DELLA FATTURA:\n" + testo,
        config=types.GenerateContentConfig(response_mime_type="application/json"),
    )
    return json.loads(risposta.text)


def estrai_dati(testo):
    """Prova i modelli uno dopo l'altro (fallback).
    Se sono tutti occupati, aspetta e rifa' il giro (retry), fino a 4 giri."""
    for giro in range(1, 5):
        for modello in MODELLI:
            try:
                return chiedi_al_modello(modello, testo)
            except errors.ServerError:
                # 503 e simili: il modello e' occupato -> passa al prossimo
                print(f"  {modello} occupato, provo il modello successivo...")
            except errors.ClientError as errore:
                # 404 = modello non disponibile, 429 = limite di richieste superato
                if errore.code in (404, 429):
                    print(f"  {modello} non disponibile (errore {errore.code}), "
                          f"provo il modello successivo...")
                else:
                    raise  # altri errori (es. chiave sbagliata): inutile insistere
            except Exception as errore:
                # Timeout, problemi di rete, risposta non valida: passa al prossimo
                print(f"  {modello} non risponde ({type(errore).__name__}), "
                      f"provo il modello successivo...")

        # Se arriviamo qui, nessun modello ha risposto in questo giro
        if giro == 4:
            raise RuntimeError("Tutti i modelli sono occupati, riprova piu' tardi.")
        attesa = 5 * giro  # 5, poi 10, poi 15 secondi
        print(f"  Tutti i modelli occupati, riprovo tra {attesa} secondi "
              f"(giro {giro} di 4)...")
        time.sleep(attesa)


def converti_data(testo_data):
    """Trasforma '14/10/2026' in una data vera, che Excel sa ordinare."""
    try:
        return datetime.strptime(testo_data, "%d/%m/%Y")
    except (TypeError, ValueError):
        return testo_data  # se non riesce, lascia il testo com'era


def formatta_excel(foglio):
    """Rende il foglio presentabile: intestazione, larghezze, formati."""
    # 1. Intestazione: grassetto bianco su sfondo blu scuro
    for cella in foglio[1]:
        cella.font = Font(bold=True, color="FFFFFF")
        cella.fill = PatternFill("solid", start_color="1F3A5F")

    # 2. Formati: date come GG/MM/AAAA, importi in euro con due decimali
    for riga in foglio.iter_rows(min_row=2):
        riga[4].number_format = "DD/MM/YYYY"           # colonna E: Data
        for cella in riga[5:8]:                         # colonne F, G, H: importi
            cella.number_format = '#,##0.00 "€"'

    # 3. Larghezza di ogni colonna in base al testo piu' lungo che contiene
    for colonna in foglio.columns:
        lunghezza_max = 0
        for c in colonna:
            if isinstance(c.value, datetime):
                lunghezza = 10                 # una data GG/MM/AAAA e' lunga 10
            elif c.value is None:
                lunghezza = 0
            else:
                lunghezza = len(str(c.value))
            lunghezza_max = max(lunghezza_max, lunghezza)
        lettera = colonna[0].column_letter
        foglio.column_dimensions[lettera].width = lunghezza_max + 4

    # 4. Blocca la prima riga: scorrendo in giu' l'intestazione resta visibile
    foglio.freeze_panes = "A2"


def main():
    # Prepara il file Excel con la riga di intestazione
    excel = Workbook()
    foglio = excel.active
    foglio.title = "Fatture"
    foglio.append(["File", "Fornitore", "Partita IVA", "Numero", "Data",
                   "Imponibile", "IVA", "Totale"])

    # Per ogni PDF nella cartella: leggi, estrai, scrivi una riga in Excel
    for pdf in sorted(CARTELLA_FATTURE.glob("*.pdf")):
        print(f"Leggo {pdf.name}...")
        try:
            testo = leggi_testo_pdf(pdf)
            dati = estrai_dati(testo)
            foglio.append([
                pdf.name,
                dati.get("fornitore"),
                dati.get("partita_iva"),
                dati.get("numero"),
                converti_data(dati.get("data")),
                dati.get("imponibile"),
                dati.get("iva"),
                dati.get("totale"),
            ])
            print(f"  OK: {dati.get('fornitore')} - totale {dati.get('totale')}")
        except Exception as errore:
            print(f"  ERRORE su {pdf.name}: {errore}")

    formatta_excel(foglio)
    excel.save(FILE_EXCEL)
    print(f"\nFatto! Dati salvati in {FILE_EXCEL}")


main()