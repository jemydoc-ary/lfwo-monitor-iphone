import os
import re
import json
import unicodedata
from datetime import datetime, date
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse, unquote

import requests
from bs4 import BeautifulSoup
from docx import Document
from pypdf import PdfReader


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

BASE = "https://www.lfwo-dz.net"

PAGES = [
    BASE,
    BASE + "/archives.php",
]

DOSSIER_DATA = "data"

EQUIPES = {
    "NST": [
        "NST",
        "NS TLELAT",
        "نجاح واد تليلات",
        "نجاح وادي تليلات",
        "نجاح واد التليلات",
        "نجاح وادي التليلات",
    ],
    "CFO": [
        "CFO",
        "CF ORAN",
        "فجر وهران",
    ],
}

CATEGORIES_JEUNES = ["U15", "U17", "U20"]

HEADERS_HTTP = {
    "User-Agent": "Mozilla/5.0 (compatible; LFWO-Monitor/1.0)"
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS_HTTP)

ZONE = ZoneInfo("Africa/Algiers")


# --------------------------------------------------
# NORMALISATION
# --------------------------------------------------

def chiffres_arabes(texte):
    conversion = str.maketrans(
        "٠١٢٣٤٥٦٧٨٩",
        "0123456789"
    )
    return str(texte).translate(conversion)


def normaliser(texte):
    texte = chiffres_arabes(str(texte or ""))
    texte = texte.replace("ـ", "")

    texte = unicodedata.normalize("NFD", texte)
    texte = "".join(
        c for c in texte
        if unicodedata.category(c) != "Mn"
    )

    texte = texte.lower()
    texte = re.sub(r"\s+", " ", texte)

    return texte.strip()


def nettoyer_cellule(texte):
    texte = chiffres_arabes(str(texte or ""))
    texte = re.sub(r"\s+", " ", texte)
    return texte.strip()


def contient_equipe(texte, club):
    texte_normalise = normaliser(texte)

    for alias in EQUIPES[club]:
        alias_normalise = normaliser(alias)

        if alias_normalise and alias_normalise in texte_normalise:
            return True

    return False


# --------------------------------------------------
# DATES ET HORAIRES
# --------------------------------------------------

def analyser_date(texte):
    texte = chiffres_arabes(str(texte or ""))

    formats = [
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%d.%m.%Y",
        "%Y-%m-%d",
        "%d/%m/%y",
    ]

    for fmt in formats:
        try:
            return datetime.strptime(
                texte.strip(),
                fmt
            ).date().isoformat()
        except ValueError:
            pass

    # Recherche d'une date dans une cellule plus longue
    correspondance = re.search(
        r"(\d{1,2})[/-](\d{1,2})[/-](20\d{2})",
        texte
    )

    if correspondance:
        jour, mois, annee = correspondance.groups()

        try:
            return date(
                int(annee),
                int(mois),
                int(jour)
            ).isoformat()
        except ValueError:
            pass

    return None


def analyser_heure(texte):
    texte = chiffres_arabes(str(texte or ""))
    texte = normaliser(texte)

    # Exemple : 30سا14 ou 30 سا 14
    correspondance = re.search(
        r"(\d{1,2})\s*سا\s*(\d{1,2})",
        texte
    )

    if correspondance:
        minute = int(correspondance.group(1))
        heure = int(correspondance.group(2))

        if 0 <= heure <= 23 and 0 <= minute <= 59:
            return f"{heure:02d}:{minute:02d}"

    # Exemple : 14:30 ou 14h30
    correspondance = re.search(
        r"(?<!\d)(\d{1,2})\s*[:hH]\s*(\d{2})(?!\d)",
        texte
    )

    if correspondance:
        heure = int(correspondance.group(1))
        minute = int(correspondance.group(2))

        if 0 <= heure <= 23 and 0 <= minute <= 59:
            return f"{heure:02d}:{minute:02d}"

    return None


def date_publication(url):
    nom = unquote(os.path.basename(urlparse(url).path))

    correspondance = re.search(
        r"(\d{2})-(\d{2})-(20\d{2})",
        nom
    )

    if not correspondance:
        return None

    jour, mois, annee = correspondance.groups()

    try:
        return date(
            int(annee),
            int(mois),
            int(jour)
        )
    except ValueError:
        return None


def statut_match(date_match, heure_match):
    try:
        date_heure = datetime.strptime(
            f"{date_match} {heure_match or '00:00'}",
            "%Y-%m-%d %H:%M"
        ).replace(tzinfo=ZONE)

        maintenant = datetime.now(ZONE)

        if date_heure < maintenant:
            return "passé"

        return "à venir"

    except Exception:
        return "date inconnue"


# --------------------------------------------------
# RECHERCHE DES DOCUMENTS
# --------------------------------------------------

def recuperer_documents():
    documents = {}

    for page in PAGES:
        try:
            reponse = SESSION.get(
                page,
                timeout=30
            )
            reponse.raise_for_status()

            soup = BeautifulSoup(
                reponse.text,
                "html.parser"
            )

            for lien in soup.find_all("a", href=True):
                url = urljoin(
                    page,
                    lien["href"]
                )

                chemin = urlparse(url).path.lower()

                if chemin.endswith((".docx", ".pdf", ".doc")):
                    documents[url] = {
                        "nom": os.path.basename(
                            unquote(urlparse(url).path)
                        ),
                        "url": url,
                    }

        except Exception as erreur:
            print(f"Erreur page {page}: {erreur}")

    return list(documents.values())


# --------------------------------------------------
# EXTRACTION DU TEXTE WORD
# --------------------------------------------------

def telecharger_document(url):
    reponse = SESSION.get(
        url,
        timeout=45
    )
    reponse.raise_for_status()

    return reponse.content


def extraire_tableaux_docx(contenu):
    chemin_temporaire = "document_temporaire.docx"

    with open(chemin_temporaire, "wb") as fichier:
        fichier.write(contenu)

    document = Document(chemin_temporaire)

    tableaux = []
    paragraphes_precedents = []

    # Parcours dans l'ordre réel du document :
    # paragraphes et tableaux
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    for element in document.element.body.iterchildren():

        if element.tag.endswith("}p"):
            paragraphe = Paragraph(
                element,
                document
            )

            texte = nettoyer_cellule(
                paragraphe.text
            )

            if texte:
                paragraphes_precedents.append(texte)

        elif element.tag.endswith("}tbl"):
            tableau = Table(
                element,
                document
            )

            lignes = []

            for ligne in tableau.rows:
                cellules = [
                    nettoyer_cellule(cellule.text)
                    for cellule in ligne.cells
                ]

                lignes.append(cellules)

            tableaux.append({
                "lignes": lignes,
                "contexte": " ".join(
                    paragraphes_precedents[-8:]
                ),
            })

    return tableaux


# --------------------------------------------------
# IDENTIFICATION DES TABLEAUX DE PROGRAMMATION
# --------------------------------------------------

def est_tableau_programmation(tableau):
    contexte = normaliser(
        tableau.get("contexte", "")
    )

    contenu = " ".join(
        " ".join(ligne)
        for ligne in tableau["lignes"][:6]
    )

    texte = normaliser(contenu)

    mots_programmation = [
        "برمجة",
        "programmation",
        "programation",
    ]

    mots_resultats = [
        "نتائج",
        "resultats",
        "resultat",
    ]

    # Une table clairement identifiée comme résultats est ignorée
    if any(mot in contexte for mot in mots_resultats):
        return False

    # On privilégie les titres explicites de programmation
    if any(mot in contexte for mot in mots_programmation):
        return True

    if any(mot in texte for mot in mots_programmation):
        return True

    return False


def detecter_categorie_jeunes(tableau):
    texte = normaliser(
        " ".join(
            " ".join(ligne)
            for ligne in tableau["lignes"][:6]
        )
    )

    return any(
        categorie.lower() in texte
        for categorie in CATEGORIES_JEUNES
    )


# --------------------------------------------------
# EXTRACTION DES MATCHS
# --------------------------------------------------

def trouver_cellule_date(cellules):
    for index, cellule in enumerate(cellules):
        valeur = analyser_date(cellule)

        if valeur:
            return index, valeur

    return None, None


def extraire_matchs_tableau(tableau, document, url):
    resultats = []

    lignes = tableau["lignes"]

    if not est_tableau_programmation(tableau):
        return resultats

    jeunesse = detecter_categorie_jeunes(tableau)

    for cellules in lignes:

        if not cellules:
            continue

        index_date, date_match = trouver_cellule_date(
            cellules
        )

        if date_match is None:
            continue

        # Identifier NST ou CFO dans la ligne
        club = None
        index_equipe = None

        for index, cellule in enumerate(cellules):
            for nom_club in EQUIPES:
                if contient_equipe(cellule, nom_club):
                    club = nom_club
                    index_equipe = index
                    break

            if club:
                break

        if not club:
            continue

        # Les tableaux connus placent les deux équipes
        # après la date : visiteur puis domicile.
        # On conserve une vérification de structure.
        if jeunesse:
            if len(cellules) < 7:
                continue

            if index_date >= len(cellules) - 3:
                continue

            # Structure habituelle :
            # U15 | U17 | U20 | date |
            # code visiteur | nom visiteur |
            # code domicile | nom domicile | stade

            if index_equipe in (4, 5):
                domicile_exterieur = "visiteur"
                debut_adversaire = 6
                fin_adversaire = min(8, len(cellules) - 1)

            elif index_equipe in (6, 7):
                domicile_exterieur = "domicile"
                debut_adversaire = 4
                fin_adversaire = min(6, len(cellules) - 1)

            else:
                continue

            adversaire = " ".join(
                cellules[debut_adversaire:fin_adversaire]
            ).strip()

            stade = cellules[-1] if cellules else ""

            horaires = cellules[:3]

            for position, categorie in enumerate(
                CATEGORIES_JEUNES
            ):
                heure = (
                    analyser_heure(horaires[position])
                    if position < len(horaires)
                    else None
                )

                if not heure:
                    continue

                resultats.append({
                    "club": club,
                    "categorie": categorie,
                    "date": date_match,
                    "heure": heure,
                    "adversaire": adversaire,
                    "domicile_exterieur": domicile_exterieur,
                    "stade": stade,
                    "document": document,
                    "url": url,
                    "statut": statut_match(
                        date_match,
                        heure
                    ),
                })

        else:
            if len(cellules) < 6:
                continue

            heure = None

            # Dans le tableau seniors habituel :
            # heure | date | visiteur | visiteur arabe |
            # domicile | domicile arabe | stade

            if cellules:
                heure = analyser_heure(cellules[0])

            if not heure:
                continue

            if index_equipe in (2, 3):
                domicile_exterieur = "visiteur"
                adversaire = " ".join(
                    cellules[4:6]
                ).strip()

            elif index_equipe in (4, 5):
                domicile_exterieur = "domicile"
                adversaire = " ".join(
                    cellules[2:4]
                ).strip()

            else:
                continue

            stade = cellules[-1]

            resultats.append({
                "club": club,
                "categorie": "Seniors",
                "date": date_match,
                "heure": heure,
                "adversaire": adversaire,
                "domicile_exterieur": domicile_exterieur,
                "stade": stade,
                "document": document,
                "url": url,
                "statut": statut_match(
                    date_match,
                    heure
                ),
            })

    return resultats


# --------------------------------------------------
# TRAITEMENT DES DOCUMENTS
# --------------------------------------------------

def analyser_docx(document):
    url = document["url"]
    contenu = telecharger_document(url)

    tableaux = extraire_tableaux_docx(contenu)

    resultats = []

    for tableau in tableaux:
        resultats.extend(
            extraire_matchs_tableau(
                tableau,
                document["nom"],
                url
            )
        )

    return resultats


def analyser_pdf(document):
    url = document["url"]
    contenu = telecharger_document(url)

    chemin_temporaire = "document_temporaire.pdf"

    with open(chemin_temporaire, "wb") as fichier:
        fichier.write(contenu)

    lecteur = PdfReader(chemin_temporaire)

    texte = " ".join(
        page.extract_text() or ""
        for page in lecteur.pages
    )

    # Le PDF est extrait pour contrôle,
    # mais son tableau n'est pas encore converti en matchs.
    return texte


# --------------------------------------------------
# EXECUTION PRINCIPALE
# --------------------------------------------------

def main():
    os.makedirs(
        DOSSIER_DATA,
        exist_ok=True
    )

    documents = recuperer_documents()

    resultats = []
    erreurs = []

    analyses = 0

    for document in documents:
        nom = document["nom"].lower()

        try:
            if nom.endswith(".docx"):
                matchs = analyser_docx(document)
                resultats.extend(matchs)
                analyses += 1

            elif nom.endswith(".pdf"):
                analyser_pdf(document)
                analyses += 1

            else:
                # Les anciens fichiers .doc ne sont pas analysés
                continue

        except Exception as erreur:
            erreurs.append({
                "document": document["nom"],
                "url": document["url"],
                "erreur": str(erreur),
            })

    # Suppression des doublons exacts
    uniques = {}

    for match in resultats:
        cle = (
            match["club"],
            match["categorie"],
            match["date"],
            match["heure"],
            normaliser(match["adversaire"]),
            normaliser(match["stade"]),
            match["url"],
        )

        uniques[cle] = match

    resultats = list(uniques.values())

    # Tri chronologique
    resultats.sort(
        key=lambda x: (
            x["date"],
            x["heure"],
            x["club"],
            x["categorie"],
        )
    )

    maintenant = datetime.now(ZONE).isoformat()

    rapport = {
        "checked_at": maintenant,
        "documents_recenses": len(documents),
        "documents_analyses": analyses,
        "erreurs_extraction": len(erreurs),
        "resultats": resultats,
        "erreurs": erreurs,
        "avertissements": [],
    }

    catalogue = {
        "checked_at": maintenant,
        "documents": documents,
    }

    with open(
        os.path.join(DOSSIER_DATA, "rapport.json"),
        "w",
        encoding="utf-8"
    ) as fichier:
        json.dump(
            rapport,
            fichier,
            ensure_ascii=False,
            indent=2
        )

    with open(
        os.path.join(DOSSIER_DATA, "catalogue.json"),
        "w",
        encoding="utf-8"
    ) as fichier:
        json.dump(
            catalogue,
            fichier,
            ensure_ascii=False,
            indent=2
        )

    print(json.dumps(
        rapport,
        ensure_ascii=False,
        indent=2
    ))


if __name__ == "__main__":
    main()
