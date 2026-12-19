
import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from datetime import datetime, timezone
from docx import Document
from pypdf import PdfReader
from io import BytesIO
import json
import os
import re
import unicodedata

# ==========================================
# CONFIGURATION
# ==========================================

PAGES = [
    "https://www.lfwo-dz.net/",
    "https://www.lfwo-dz.net/archives.php"
]

EXTENSIONS = (".pdf", ".doc", ".docx")

EQUIPES = {
    "NST": [
        "NST",
        "نجاح واد تليلات",
        "نجاح وادي تليلات",
        "نجاح واد التليلات",
        "نجاح وادي التليلات"
    ],
    "CFO": [
        "CFO",
        "فجر وهران"
    ]
}

HEADERS = {
    "User-Agent": "Mozilla/5.0 LFWO-Monitor/1.0"
}

# ==========================================
# NORMALISATION DU TEXTE
# ==========================================

def normalize_text(text):
    text = unicodedata.normalize("NFKC", text)
    text = text.upper()

    # Suppression des signes diacritiques arabes
    text = re.sub(r"[\u064B-\u065F\u0670]", "", text)

    # Suppression du tatweel
    text = text.replace("ـ", "")

    # Uniformisation des espaces
    text = re.sub(r"\s+", " ", text)

    return text.strip()


# ==========================================
# RECHERCHE DES DOCUMENTS
# ==========================================

def scan_page(page_url):
    print(f"\nAnalyse : {page_url}")

    response = requests.get(
        page_url,
        headers=HEADERS,
        timeout=40
    )
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    documents = []

    for link in soup.find_all("a", href=True):
        url = urljoin(page_url, link["href"])
        name = link.get_text(" ", strip=True)

        clean_url = url.lower().split("?")[0]

        if any(clean_url.endswith(ext) for ext in EXTENSIONS):
            documents.append({
                "name": name or url.split("/")[-1],
                "url": url,
                "source_page": page_url
            })

    print(f"Documents trouvés : {len(documents)}")

    return documents


# ==========================================
# EXTRACTION WORD DOCX
# ==========================================

def extract_docx(content):
    document = Document(BytesIO(content))

    paragraphs = [
        p.text for p in document.paragraphs if p.text.strip()
    ]

    for table in document.tables:
        for row in table.rows:
            paragraphs.append(
                " | ".join(cell.text for cell in row.cells)
            )

    return "\n".join(paragraphs)


# ==========================================
# EXTRACTION PDF
# ==========================================

def extract_pdf(content):
    reader = PdfReader(BytesIO(content))

    pages = []

    for page in reader.pages:
        pages.append(page.extract_text() or "")

    return "\n".join(pages)


# ==========================================
# EXTRACTION DES DOCUMENTS
# ==========================================

def extract_text(document):
    url = document["url"].lower().split("?")[0]

    if url.endswith(".doc"):
        return None, "Ancien format DOC non pris en charge"

    response = requests.get(
        document["url"],
        headers=HEADERS,
        timeout=60
    )
    response.raise_for_status()

    content = response.content

    if url.endswith(".docx"):
        return extract_docx(content), None

    if url.endswith(".pdf"):
        return extract_pdf(content), None

    return None, "Format non pris en charge"


# ==========================================
# RECHERCHE DES CLUBS
# ==========================================

def search_teams(text):
    results = []

    normalized = normalize_text(text)

    for code, aliases in EQUIPES.items():

        for alias in aliases:
            alias_normalized = normalize_text(alias)

            if alias_normalized in ["NST", "CFO"]:
                pattern = (
                    r"(?<![A-Z0-9])"
                    + re.escape(alias_normalized)
                    + r"(?![A-Z0-9])"
                )

                found = re.search(pattern, normalized)

            else:
                found = alias_normalized in normalized

            if found:
                results.append(code)
                break

    return results


# ==========================================
# PROGRAMME PRINCIPAL
# ==========================================

def main():

    all_documents = []
    errors = []

    # Recherche sur les pages du site
    for page in PAGES:

        try:
            all_documents.extend(scan_page(page))

        except Exception as error:
            errors.append({
                "page": page,
                "error": str(error)
            })

            print("ERREUR :", error)

    # Suppression des doublons
    unique = {}

    for document in all_documents:
        unique[document["url"]] = document

    documents = list(unique.values())

    os.makedirs("data", exist_ok=True)

    # Création du catalogue
    catalogue = {
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "documents_count": len(documents),
        "documents": documents,
        "errors": errors
    }

    with open(
        "data/catalogue.json",
        "w",
        encoding="utf-8"
    ) as file:

        json.dump(
            catalogue,
            file,
            ensure_ascii=False,
            indent=2
        )

    # Analyse des documents
    rapports = []

    analysed = 0
    extraction_errors = 0
    unsupported = 0

    print("\nDEBUT DE L'ANALYSE DES DOCUMENTS")

    for index, document in enumerate(documents, start=1):

        print(
            f"\n[{index}/{len(documents)}] "
            f"{document['name']}"
        )

        try:
            text, error = extract_text(document)

            if error:
                print("INFO :", error)
                unsupported += 1
                continue

            analysed += 1

            teams = search_teams(text)

            if teams:

                rapports.append({
                    "document": document["name"],
                    "url": document["url"],
                    "equipes": teams,
                    "texte": text
                })

                print(
                    "Equipes trouvées :",
                    ", ".join(teams)
                )

            else:
                print("Aucune équipe recherchée trouvée")

        except Exception as error:

            extraction_errors += 1

            print("ERREUR EXTRACTION :", error)

    # Création du rapport final
    rapport = {
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "documents_recenses": len(documents),
        "documents_analyses": analysed,
        "documents_non_pris_en_charge": unsupported,
        "erreurs_extraction": extraction_errors,
        "resultats": rapports
    }

    with open(
        "data/rapport.json",
        "w",
        encoding="utf-8"
    ) as file:

        json.dump(
            rapport,
            file,
            ensure_ascii=False,
            indent=2
        )

    # Bilan
    print("\n--------------------------------")
    print("BILAN FINAL LFWO")
    print("--------------------------------")

    print("Documents recensés :", len(documents))
    print("Documents analysés :", analysed)
    print("Documents non pris en charge :", unsupported)
    print("Erreurs extraction :", extraction_errors)
    print("Documents concernant NST/CFO :", len(rapports))

    print("\nRapports créés :")
    print("- data/catalogue.json")
    print("- data/rapport.json")


if __name__ == "__main__":
    main()
