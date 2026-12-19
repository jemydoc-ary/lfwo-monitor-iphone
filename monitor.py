
import requests
from bs4 import BeautifulSoup
from datetime import datetime, timezone

SITE_URL = "https://www.lfwo-dz.net/"

def check_site():
    print("Vérification du site LFWO...")
    print("Date :", datetime.now().astimezone())

    try:
        response = requests.get(
            SITE_URL,
            timeout=30,
            headers={"User-Agent": "LFWO-Monitor/1.0"}
        )
        response.raise_for_status()

        soup = BeautifulSoup(response.text, "html.parser")

        print("Connexion réussie.")
        print("Titre :", soup.title.get_text(strip=True) if soup.title else "Non trouvé")

        print("\nLiens vers les documents :")

        for link in soup.find_all("a", href=True):
            url = link["href"]
            text = link.get_text(" ", strip=True)

            if any(ext in url.lower() for ext in [".pdf", ".doc", ".docx"]):
                print(text, url)

    except Exception as error:
        print("Erreur :", error)


if __name__ == "__main__":
    check_site()
