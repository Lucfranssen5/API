import requests
from docx import Document
from pptx import Presentation
import os
import time

# ==============================================================================
# CONFIGURATIE
# ==============================================================================

SAPLING_API_KEY = "TJ82T8FXJU7H5LIQ8FII9WKBIAFN9OWG"
CURRENT_PROVIDER = "sapling" 

ENDPOINTS = {
    "edits": "https://api.sapling.ai/api/v1/edits",
}

# ==============================================================================
# 1. API CLIENT
# ==============================================================================

def check_text_with_sapling(text):
    # Sapling houdt niet van lege strings, dus check dat eerst
    if not text or not text.strip():
        return {"edits": []}

    url = ENDPOINTS["edits"]
    payload = {
        "key": SAPLING_API_KEY,
        "text": text,
        "lang": "nl"
    }
    response = requests.post(url, json=payload)
    response.raise_for_status()
    return response.json()

def check_text_with_openai(text):
    # Placeholder voor later
    return {"edits": []}

def get_grammar_edits(text):
    if CURRENT_PROVIDER == "sapling":
        return check_text_with_sapling(text)
    elif CURRENT_PROVIDER == "openai":
        return check_text_with_openai(text)
    else:
        raise ValueError("Onbekende provider")

# ==============================================================================
# 2. CONTEXT & OPMAAK
# ==============================================================================

def format_error_context(paragraph_text, start, end):
    """
    Maakt de fout dikgedrukt binnen de alinea.
    """
    # Zorg dat we niet buiten de tekstgrens gaan (safety check)
    start = max(0, start)
    end = min(len(paragraph_text), end)

    prefix = paragraph_text[:start]
    error_word = paragraph_text[start:end]
    suffix = paragraph_text[end:]

    # We knippen de context iets af als de alinea heel lang is (bijv. max 40 tekens eromheen)
    short_prefix = prefix[-40:] if len(prefix) > 40 else prefix
    short_suffix = suffix[:40] if len(suffix) > 40 else suffix
    
    # Als we tekst hebben weggeknipt, zetten we er '...' voor of achter
    disp_prefix = "..." + short_prefix if len(prefix) > 40 else short_prefix
    disp_suffix = short_suffix + "..." if len(suffix) > 40 else short_suffix

    # Verwijder enters voor nette weergave in terminal
    clean_context = f"{disp_prefix} **{error_word}** {disp_suffix}".replace('\n', ' ')
    
    return clean_context, error_word

# ==============================================================================
# 3. DOCUMENT LEZERS
# ==============================================================================

def extract_paragraphs(path):
    """
    Geeft een lijst terug met (alinea_tekst) strings.
    """
    if path.endswith(".docx"):
        doc = Document(path)
        return [p.text for p in doc.paragraphs if p.text.strip()]
    
    elif path.endswith(".pptx"):
        prs = Presentation(path)
        text_items = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    text_items.append(shape.text)
        return text_items
    
    else:
        raise ValueError("Bestand moet .docx of .pptx zijn")

# ==============================================================================
# 4. HOOFD PROGRAMMA
# ==============================================================================

def analyze_document(path):
    print(f"\n📄 Document verwerken: {path}...")
    
    try:
        paragraphs = extract_paragraphs(path)
    except Exception as e:
        print(f"Fout bij lezen bestand: {e}")
        return

    print(f"🔍 Start analyse per alinea ({len(paragraphs)} alinea's)...")
    print("=" * 60)

    total_errors = 0

    # We loopen door elke alinea apart. Hierdoor blijft de 'locatie' altijd correct.
    for index, para_text in enumerate(paragraphs, 1):
        
        try:
            # Check alleen deze ene alinea
            api_result = get_grammar_edits(para_text)
            edits = api_result.get("edits", [])

            if not edits:
                continue # Geen fouten in deze alinea? Door naar de volgende.

            total_errors += len(edits)

            for issue in edits:
                start = issue['start']
                end = issue['end']
                suggestie = issue['replacement']
                
                # Haal context op uit de huidige alinea
                context_str, original_error = format_error_context(para_text, start, end)

                # Filter lege fouten (API glitch)
                if not original_error.strip():
                    continue

                print(f"Fout:      '{original_error}'")
                print(f"Suggestie: '{suggestie}'")
                print(f"Locatie:   Alinea {index}") # We weten nu zeker dat het deze alinea is
                print(f"Context:   {context_str}")
                print("-" * 60)

        except Exception as e:
            print(f"⚠️ Fout bij checken alinea {index}: {e}")

    print(f"\nKlaar ✔️ - Totaal {total_errors} suggesties gevonden.")

if __name__ == "__main__":
    analyze_document("Test.docx")