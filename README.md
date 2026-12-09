# Estrattore di fatture con AI

Programma Python che legge una cartella di fatture PDF, estrae i dati principali con un modello di intelligenza artificiale (Google Gemini) e li raccoglie in un file Excel ordinato e pronto all'uso.

## Il problema

Molte piccole aziende, e-commerce e studi di commercialisti ricevono ogni mese decine o centinaia di fatture in PDF. Spesso qualcuno le apre una per una e ricopia a mano in Excel fornitore, data, numero, imponibile, IVA e totale: un lavoro lento, ripetitivo e soggetto a errori di battitura.

## La soluzione

Si mettono le fatture in una cartella, si lancia il programma, e in pochi secondi si ottiene un Excel compilato:

| File | Fornitore | Numero | Data | Imponibile | IVA | Totale |
|---|---|---|---|---|---|---|
| fattura_01.pdf | Tipografia Rossi & Figli S.r.l. | 2026/0147 | 14/10/2026 | 295,00 € | 64,90 € | 359,90 € |
| fattura_02.pdf | Nuvola Digitale S.r.l.s. | NH-88213 | 03/11/2026 | 300,90 € | 66,20 € | 367,10 € |
| fattura_03.pdf | Ferramenta Lupi SNC | 912 | 21/11/2026 | 231,70 € | 50,97 € | 282,67 € |

Le tre fatture di esempio nella cartella `fatture/` sono **volutamente impaginate in modo diverso** (tabella classica, layout moderno con etichette come "Da pagare" invece di "Totale" e data scritta in lettere, ricevuta in stile scontrino). Un programma basato su regole fisse si romperebbe; il modello AI invece riconosce i dati anche quando ogni fornitore usa un formato diverso.

> Le fatture di esempio contengono dati fittizi, creati apposta per il test.

## Come funziona

```
Cartella fatture/  →  lettura del testo (pypdf)  →  estrazione dati (Gemini, risposta in JSON)  →  Excel formattato (openpyxl)
```

1. **Lettura:** per ogni PDF della cartella viene estratto il testo.
2. **Estrazione:** il testo viene inviato al modello con istruzioni precise; il modello risponde in **JSON** con campi fissi (fornitore, partita IVA, numero, data, imponibile, IVA, totale), così il programma sa sempre dove trovare ogni dato.
3. **Excel:** i dati vengono scritti in un foglio con intestazione formattata, importi in euro, date vere (ordinabili) e colonne della larghezza giusta.

## Affidabilità

Il programma dipende da un servizio esterno (l'API di Gemini), che nei momenti di traffico può essere lento o rispondere "occupato". Per non perdere fatture:

- **Fallback:** se il modello principale è occupato o non disponibile, passa subito a un modello di riserva.
- **Retry:** se sono occupati tutti, aspetta (5, 10, 15 secondi) e riprova, fino a 4 giri.
- **Timeout:** se un modello non risponde entro 30 secondi, smette di aspettarlo e passa oltre.
- **Errori isolati:** se una singola fattura non si riesce a leggere, viene segnalata nel terminale e le altre vengono comunque elaborate e salvate.

## Tecnologie

- Python 3.13
- [google-genai](https://pypi.org/project/google-genai/) per l'API di Gemini
- [pypdf](https://pypi.org/project/pypdf/) per leggere i PDF
- [openpyxl](https://pypi.org/project/openpyxl/) per creare il file Excel
- [python-dotenv](https://pypi.org/project/python-dotenv/) per gestire la chiave API

## Installazione (Windows)

```
git clone https://github.com/fccacioli/estrattore_fatture.git
cd estrattore_fatture
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
```

Serve una chiave API gratuita di Google Gemini, da creare su [Google AI Studio](https://aistudio.google.com). Creare nella cartella del progetto un file chiamato `.env` con questa riga:

```
GEMINI_API_KEY=la_tua_chiave
```

Il file `.env` è escluso da git tramite `.gitignore`, quindi la chiave non finisce mai nel repository.

## Utilizzo

1. Mettere le fatture PDF nella cartella `fatture/`.
2. Lanciare:
   ```
   python estrattore.py
   ```
3. Aprire il file `fatture_estratte.xlsx` creato nella cartella del progetto.

## Limiti attuali

- Funziona con **PDF digitali** (che contengono testo selezionabile). Le fatture **scansionate** o fotografate non sono ancora supportate, perché non contengono testo da leggere.
- I dati estratti da un modello AI vanno comunque **verificati** prima di usarli per scopi contabili.
- Il programma si usa da terminale.

## Sviluppi futuri

- Supporto alle fatture scansionate, inviando al modello l'immagine della pagina invece del testo.
- Una piccola interfaccia web in cui trascinare i PDF e scaricare l'Excel, utilizzabile anche da chi non usa il terminale.
- Controlli automatici di coerenza (per esempio verificare che imponibile + IVA = totale).
