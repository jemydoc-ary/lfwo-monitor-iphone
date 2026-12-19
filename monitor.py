

import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin
from datetime import datetime, timezone
import json
import os

PAGES = [
    "https://www.lfwo-dz.net/",
    "https://www.lfwo-dz.net/archives.php"
]

EXTENSIONS = (".pdf", ".doc", ".docx")

HEADERS = {
    "User-Agent": "Mozilla/5.0 LFWO-Monitor/1.0"
}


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

        if any(url.lower().split("?")[0].endswith(ext)
               for ext in EXTENSIONS):

            documents.append({
                "name": name or url.split("/")[-1],
                "url": url,
                "source_page": page_url
            })

    print(f"Documents trouvés : {len(documents)}")
    return documents


def main():
    all_documents = []
    errors = []

    for page in PAGES:
        try:
            all_documents.extend(scan_page(page))
        except Exception as error:
            errors.append({
                "page": page,
                "error": str(error)
            })
            print("ERREUR :", error)

    # Supprimer les doublons d'adresses
    unique = {}
    for document in all_documents:
        unique[document["url"]] = document

    documents = list(unique.values())

    os.makedirs("data", exist_ok=True)

    result = {
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "documents_count": len(documents),
        "documents": documents,
        "errors": errors
    }

    with open("data/catalogue.json", "w", encoding="utf-8") as file:
        json.dump(result, file, ensure_ascii=False, indent=2)

    print("\n-----------------------------")
    print("BILAN DE SURVEILLANCE LFWO")
    print("-----------------------------")
    print("Documents recensés :", len(documents))
    print("Erreurs :", len(errors))
    print("Catalogue sauvegardé dans data/catalogue.json")

    for document in documents:
        print("-", document["name"])
        print(" ", document["url"])


if __name__ == "__main__":
    main()
