import os
from dotenv import load_dotenv
from google import genai

# 1. Legge il file .env e recupera la chiave
load_dotenv()
chiave = os.getenv("GEMINI_API_KEY")

# 2. Crea il "client": l'oggetto che parla con Gemini usando la tua chiave
client = genai.Client(api_key=chiave)

# 3. Manda una richiesta all'AI
risposta = client.models.generate_content(
    model="gemini-3.5-flash-lite",
    contents="Rispondi solo con questa frase: Ciao, la connessione funziona!"
)

# 4. Stampa la risposta
print(risposta.text)