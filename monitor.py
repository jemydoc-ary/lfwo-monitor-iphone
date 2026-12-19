
import os
import re
import json
import requests
import unicodedata

from datetime import datetime, date
from zoneinfo import ZoneInfo
from bs4 import BeautifulSoup
from docx import Document
from io import BytesIO
from pypdf import PdfReader

BASE = "https://www.lfwo-dz.net"

PAGES = [
    BASE,
    BASE + "/archives.php",
]

DOSSIER = "data"
os.makedirs(DOSSIER, exist_ok=True)

EQUIPES = {
    "NST": [
        "NST", "NS TLELAT", "نجاح واد تليلات",
        "نجاح وادي تليلات", "نجاح واد التليلات",
        "نجاح وادي التليلات"
    ],
    "CFO": [
        "CFO", "CF ORAN", "فجر وهران"
    ]
}

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "Mozilla/5.0"
})


def normaliser(texte):
    texte = str(texte or "").lower()
    texte = unicodedata.normalize("NFKD", texte)
    texte = "".join(
        c for c in texte
        if not unicodedata.combining(c)
    )
    texte = texte.replace("ـ", "")
    return re.sub(r"\s+", " ", texte).strip()


def identifier_equipe(texte):
    t = normaliser(texte)

    for equipe, alias in EQUIPES.items():
        for nom in alias:
            if normaliser(nom) in t:
                return equipe

    return None


def telecharger(url):
    try:
        r = SESSION.get(url, timeout=30)
        r.raise_for_status()
        return r.content
    except Exception as e:
        print("Erreur téléchargement:", url, e)
        return None


def trouver_documents():
    documents = {}

    for page in PAGES:
        contenu = telecharger(page)

        if not contenu:
            continue

        soup = BeautifulSoup(contenu, "html.parser")

        for lien in soup.find_all("a", href=True):
            url = requests.compat.urljoin(
                page,
                lien["href"]
            )

            chemin = url.lower().split("?")[0]

            if chemin.endswith((".docx", ".pdf")):
                documents[url] = {
                    "document": os.path.basename(chemin),
                    "url": url
                }

    return list(documents.values())


def extraire_pdf(contenu):
    try:
        pdf = PdfReader(BytesIO(contenu))

        return "\n".join(
            page.extract_text() or ""
            for page in pdf.pages
        )

    except Exception:
        return ""


def extraire_docx(contenu):
    try:
        return Document(BytesIO(contenu))
    except Exception:
        return None


def analyser_date(texte):
    texte = str(texte or "").strip()

    formats = [
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%d.%m.%Y"
    ]

    for fmt in formats:
        try:
            return datetime.strptime(
                texte,
                fmt
            ).date()
        except ValueError:
            pass

    return None


def analyser_heure(texte):
    texte = normaliser(texte)

    if not texte or texte in ["/", "-", "—"]:
        return None

    # Format LFWO : 30سا14 = 14:30
    m = re.search(
        r"(\d{1,2})\s*سا\s*(\d{1,2})",
        texte
    )

    if m:
        minute = int(m.group(1))
        heure = int(m.group(2))

        if 0 <= heure <= 23 and 0 <= minute <= 59:
            return f"{heure:02d}:{minute:02d}"

    # Format classique : 14:30
    m = re.search(
        r"(\d{1,2})\s*:\s*(\d{2})",
        texte
    )

    if m:
        heure = int(m.group(1))
        minute = int(m.group(2))

        if 0 <= heure <= 23 and 0 <= minute <= 59:
            return f"{heure:02d}:{minute:02d}"

    return None


def statut_match(date_match, heure):
    maintenant = datetime.now(
        ZoneInfo("Africa/Algiers")
    )

    if not date_match:
        return "à vérifier"

    if not heure:
        return "date à vérifier"

    h, m = map(int, heure.split(":"))

    match_datetime = datetime(
        date_match.year,
        date_match.month,
        date_match.day,
        h,
        m,
        tzinfo=ZoneInfo("Africa/Algiers")
    )

    if match_datetime > maintenant:
        return "à venir"

    return "passé"


def date_publication(document):
    """
    Extrait la date du nom du fichier.
    Exemple : 16-12-2026-08:38:47.docx
    """

    nom = document["document"]

    m = re.search(
        r"(\d{2})-(\d{2})-(20\d{2})",
        nom
    )

    if not m:
        return None

    try:
        return date(
            int(m.group(3)),
            int(m.group(2)),
            int(m.group(1))
        )
    except ValueError:
        return None


def date_suspecte(date_match, date_bulletin):
    if not date_match or not date_bulletin:
        return True

    ecart = abs(
        (date_match - date_bulletin).days
    )

    return ecart > 550


def extraire_lignes_docx(doc, document):
    resultats = []
    avertissements = []

    date_bulletin = date_publication(document)

    for table in doc.tables:

        lignes = []

        for row in table.rows:
            cellules = [
                normaliser(cell.text)
                for cell in row.cells
            ]

            lignes.append(cellules)

        if not lignes:
            continue

        entete = " ".join(lignes[0])

        jeunesse = (
            "u15" in entete
            or "u17" in entete
            or "u20" in entete
        )

        senior = (
            "التوقيت" in entete
            or "horaire" in entete
            or "heure" in entete
        )

        if not jeunesse and not senior:
            continue

        for cellules in lignes[1:]:

            try:

                if jeunesse:

                    if len(cellules) < 9:
                        continue

                    date_match = analyser_date(
                        cellules[3]
                    )

                    if not date_match:
                        continue

                    visiteur = (
                        cellules[4] + " " + cellules[5]
                    )

                    domicile = (
                        cellules[6] + " " + cellules[7]
                    )

                    stade = cellules[8]

                    categories = [
                        ("U15", cellules[0]),
                        ("U17", cellules[1]),
                        ("U20", cellules[2])
                    ]

                else:

                    if len(cellules) < 7:
                        continue

                    date_match = analyser_date(
                        cellules[1]
                    )

                    if not date_match:
                        continue

                    visiteur = (
                        cellules[2] + " " + cellules[3]
                    )

                    domicile = (
                        cellules[4] + " " + cellules[5]
                    )

                    stade = cellules[6]

                    categories = [
                        ("Seniors", cellules[0])
                    ]

                equipe_visiteur = identifier_equipe(
                    visiteur
                )

                equipe_domicile = identifier_equipe(
                    domicile
                )

                if not equipe_visiteur and not equipe_domicile:
                    continue

                suspecte = date_suspecte(
                    date_match,
                    date_bulletin
                )

                if suspecte:
                    avertissements.append({
                        "document": document["document"],
                        "date_lue": date_match.isoformat(),
                        "raison": (
                            "Date éloignée de la date "
                            "du bulletin ou publication inconnue"
                        )
                    })

                for categorie, texte_heure in categories:

                    heure = analyser_heure(
                        texte_heure
                    )

                    if not heure:
                        continue

                    equipes = [
                        (equipe_visiteur, "visiteur"),
                        (equipe_domicile, "domicile")
                    ]

                    for club, cote in equipes:

                        if not club:
                            continue

                        adversaire = (
                            domicile
                            if cote == "visiteur"
                            else visiteur
                        )

                        resultats.append({
                            "club": club,
                            "categorie": categorie,
                            "date": date_match.isoformat(),
                            "heure": heure,
                            "adversaire": adversaire,
                            "domicile_exterieur": cote,
                            "stade": stade,
                            "document": document["document"],
                            "url": document["url"],
                            "statut": (
                                "à vérifier"
                                if suspecte
                                else statut_match(
                                    date_match,
                                    heure
                                )
                            )
                        })

            except Exception as e:
                print(
                    "Erreur pendant l'analyse d'une ligne:",
                    e
                )

    return resultats, avertissements


def main():

    documents = trouver_documents()

    resultats = []
    avertissements = []

    analyses = 0
    erreurs = 0

    for document in documents:

        nom = document["document"].lower()

        contenu = telecharger(
            document["url"]
        )

        if not contenu:
            erreurs += 1
            continue

        if nom.endswith(".docx"):

            doc = extraire_docx(contenu)

            if doc is None:
                erreurs += 1
                continue

            matches, alertes = extraire_lignes_docx(
                doc,
                document
            )

            resultats.extend(matches)
            avertissements.extend(alertes)

            analyses += 1

        elif nom.endswith(".pdf"):

            extraire_pdf(contenu)
            analyses += 1

    maintenant = datetime.now(
        ZoneInfo("Africa/Algiers")
    ).isoformat()

    rapport = {
        "checked_at": maintenant,
        "documents_recenses": len(documents),
        "documents_analyses": analyses,
        "erreurs_extraction": erreurs,
        "resultats": resultats,
        "avertissements": avertissements
    }

    with open(
        os.path.join(DOSSIER, "rapport.json"),
        "w",
        encoding="utf-8"
    ) as f:

        json.dump(
            rapport,
            f,
            ensure_ascii=False,
            indent=2
        )

    with open(
        os.path.join(DOSSIER, "catalogue.json"),
        "w",
        encoding="utf-8"
    ) as f:

        json.dump(
            documents,
            f,
            ensure_ascii=False,
            indent=2
        )

    print("Surveillance terminée")
    print("Documents:", len(documents))
    print("Documents analysés:", analyses)
    print("Erreurs:", erreurs)
    print("Matchs trouvés:", len(resultats))
    print("Dates à vérifier:", len(avertissements))


if __name__ == "__main__":
    main()
