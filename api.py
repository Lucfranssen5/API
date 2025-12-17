import requests
from docx import Document
from pptx import Presentation
import os

SAPLING_API_KEY = "TJ82T8FXJU7H5LIQ8FII9WKBIAFN9OWG"

ENDPOINTS = {
    "edits": "https://api.sapling.ai/api/v1/edits",
    "spellcheck": "https://api.sapling.ai/api/v1/spellcheck",
    "tone": "https://api.sapling.ai/api/v1/tone",
    "ping": "https://api.sapling.ai/api/v1/ping",
}

# -------------------------------------------------------------------
# 1. SAPLING CHECK (correcte versie)
# -------------------------------------------------------------------

def sapling_check(text, kind="edits"):
    if kind not in ENDPOINTS:
        raise ValueError("Invalid kind: use 'edits', 'spellcheck', 'tone', or 'ping'.")
    
    url = ENDPOINTS[kind]

    payload = {
        "key": SAPLING_API_KEY,
        "text": text,
    }

    response = requests.post(url, json=payload)
    response.raise_for_status()
    return response.json()

# -------------------------------------------------------------------
# 2. TEXT EXTRACTION
# -------------------------------------------------------------------

def extract_text_from_docx(path):
    doc = Document(path)
    text = []
    for paragraph in doc.paragraphs:
        if paragraph.text.strip():
            text.append(paragraph.text)
    return "\n".join(text)


def extract_text_from_pptx(path):
    prs = Presentation(path)
    text = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                if shape.text.strip():
                    text.append(shape.text)
    return "\n".join(text)


def extract_text(path):
    if path.endswith(".docx"):
        return extract_text_from_docx(path)
    elif path.endswith(".pptx"):
        return extract_text_from_pptx(path)
    else:
        raise ValueError("Bestand moet .docx of .pptx zijn")


# -------------------------------------------------------------------
# 3. CHECKLIST GENERATOR
# -------------------------------------------------------------------

def create_checklist(result):
    checklist = []

    for issue in result.get("edits", []):
        checklist.append({
            "error_type": issue.get("type"),
            "message": issue.get("general_error_type"),
            "suggested_replacement": issue.get("replacement"),
            "position": (issue.get("start"), issue.get("end"))
        })

    return checklist


# -------------------------------------------------------------------
# 4. MAIN
# -------------------------------------------------------------------

def analyze_document(path):
    print(f"📄 Document inlezen: {path}")
    text = extract_text(path)

    print("🔍 Versturen naar Sapling API…")
    result = sapling_check(text)   # gebruikt nu de goede!

    print("📝 Checklist genereren…")
    checklist = create_checklist(result)

    print("\n=== CHECKLIST ===")
    for i, item in enumerate(checklist, 1):
        print(f"\n{i}. Type: {item['error_type']}")
        print(f"   Beschrijving: {item['message']}")
        print(f"   Suggestie: {item['suggested_replacement']}")
        print(f"   Positie in tekst: {item['position']}")

    print("\nKlaar ✔️")
    return checklist


if __name__ == "__main__":
    analyze_document("Test.docx")
