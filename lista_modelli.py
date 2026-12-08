import os
from dotenv import load_dotenv
from google import genai

load_dotenv()
client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))

# Chiede a Google l'elenco dei modelli disponibili e li stampa uno per riga
for modello in client.models.list():
    print(modello.name)