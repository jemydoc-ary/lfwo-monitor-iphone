import os
import re
import json
import unicodedata
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse, unquote

import requests
from bs4 import BeautifulSoup
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from pypdf import PdfReader


# ==================================================
# CONFIGURATION
# ==================================================

BASE = "https://www.lfwo-dz.net"

PAGES = [
    BASE,
    BASE + "/archives.php",
]

DOSSIER_DATA = "data"

FICHIER_HISTORIQUE = os.path.join(
    DOSSIER_DATA, "historique.json"
)

FICHIER_MODIFICATIONS = os.path.join(
    DOSSIER_DATA, "modifications.json"
)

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

ZONE = ZoneInfo("Africa/Algiers")

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "Mozilla/5.0 (compatible; LFWO-Monitor/2.0)"
})


# ==================================================
# NORMALISATION
# ==================================================

def chiffres_arabes(texte):
    return str(texte).translate(
        str.maketrans(
            "٠١٢٣٤٥٦٧٨٩",
            "0123456789"
        )
    )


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
    return re.sub(r"\s+", " ", texte).strip()


def contient_equipe(texte, club):
    texte = normaliser(texte)

    return any(
        normaliser(alias) in texte
        for alias in EQUIPES[club]
    )


# ==================================================
# DATE DE PUBLICATION DU BULLETIN
# ==================================================

def date_publication(url):
    nom = unquote(
        os.path.basename(urlparse(url).path)
    )

    correspondance = re.search(
        r"(\d{2})-(\d{2})-(20\d{2})[-_](\d{2})[-:](\d{2})[-:](\d{2})",
        nom
    )

    if correspondance:
        jour, mois, annee, heure, minute, seconde = (
            correspondance.groups()
        )

        try:
            return datetime(
                int(annee),
                int(mois),
                int(jour),
                int(heure),
                int(minute),
                int(seconde),
                tzinfo=ZONE
            )
        except ValueError:
            pass

    # Repli si le nom ne contient que la date
    correspondance = re.search(
        r"(\d{2})-(\d{2})-(20\d{2})",
        nom
    )

    if correspondance:
        jour, mois, annee = correspondance.groups()

        try:
            return datetime(
                int(annee),
                int(mois),
                int(jour),
                tzinfo=ZONE
            )
        except ValueError:
            pass

    return None


# ==================================================
# DATES ET HORAIRES DES MATCHS
# ==================================================

def analyser_date(texte):
    texte = chiffres_arabes(str(texte or ""))

    correspondance = re.search(
        r"(\d{1,2})[/-](\d{1,2})[/-](20\d{2})",
        texte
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


def date_valide(date_match, publication):
    if not date_match or not publication:
        return False

    ecart = (
        date_match - publication.date()
    ).days

    # Tolérance pour les programmations anciennes
    # et les matchs annoncés à l'avance.
    return -180 <= ecart <= 120


def analyser_heure(texte):
    texte = normaliser(texte)

    # Format arabe : 30 سا 14
    correspondance = re.search(
        r"(\d{1,2})\s*سا\s*(\d{1,2})",
        texte
    )

    if correspondance:
        minute = int(correspondance.group(1))
        heure = int(correspondance.group(2))

        if 0 <= heure <= 23 and 0 <= minute <= 59:
            return f"{heure:02d}:{minute:02d}"

    # Formats 14:30 ou 14h30
    correspondance = re.search(
        r"(?<!\d)(\d{1,2})\s*[:h]\s*(\d{2})(?!\d)",
        texte
    )

    if correspondance:
        heure = int(correspondance.group(1))
        minute = int(correspondance.group(2))

        if 0 <= heure <= 23 and 0 <= minute <= 59:
            return f"{heure:02d}:{minute:02d}"

    return None


def statut_match(date_match, heure_match):
    date_heure = datetime.strptime(
        f"{date_match} {heure_match}",
        "%Y-%m-%d %H:%M"
    ).replace(tzinfo=ZONE)

    return (
        "à venir"
        if date_heure > datetime.now(ZONE)
        else "passé"
    )


# ==================================================
# RECHERCHE DES DOCUMENTS
# ==================================================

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
                url = urljoin(page, lien["href"])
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


# ==================================================
# EXTRACTION WORD
# ==================================================

def telecharger_document(url):
    reponse = SESSION.get(
        url,
        timeout=45
    )
    reponse.raise_for_status()

    return reponse.content


def extraire_tableaux_docx(contenu):
    chemin = "document_temporaire.docx"

    with open(chemin, "wb") as fichier:
        fichier.write(contenu)

    document = Document(chemin)

    tableaux = []
    paragraphes_precedents = []

    for element in document.element.body.iterchildren():

        if element.tag.endswith("}p"):
            paragraphe = Paragraph(
                element,
                document
            )

            texte = nettoyer_cellule(paragraphe.text)

            if texte:
                paragraphes_precedents.append(texte)

        elif element.tag.endswith("}tbl"):
            tableau = Table(
                element,
                document
            )

            lignes = []

            for ligne in tableau.rows:
                lignes.append([
                    nettoyer_cellule(cellule.text)
                    for cellule in ligne.cells
                ])

            tableaux.append({
                "lignes": lignes,
                "contexte": " ".join(
                    paragraphes_precedents[-8:]
                ),
            })

    return tableaux


# ==================================================
# IDENTIFICATION DES TABLEAUX
# ==================================================

def est_tableau_programmation(tableau):
    contexte = normaliser(
        tableau.get("contexte", "")
    )

    contenu = normaliser(
        " ".join(
            " ".join(ligne)
            for ligne in tableau["lignes"][:6]
        )
    )

    mots_resultats = [
        "نتائج",
        "resultats",
        "resultat",
    ]

    mots_programmation = [
        "برمجة",
        "programmation",
        "programation",
    ]

    if any(mot in contexte for mot in mots_resultats):
        return False

    if any(mot in contexte for mot in mots_programmation):
        return True

    if any(mot in contenu for mot in mots_programmation):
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


# ==================================================
# EXTRACTION DES MATCHS
# ==================================================

def trouver_date_dans_ligne(cellules, publication):
    for index, cellule in enumerate(cellules):
        valeur = analyser_date(cellule)

        if valeur and date_valide(valeur, publication):
            return index, valeur.isoformat()

    return None, None


def extraire_matchs_tableau(tableau, document, url):
    resultats = []

    if not est_tableau_programmation(tableau):
        return resultats

    publication = date_publication(url)

    if not publication:
        return resultats

    jeunesse = detecter_categorie_jeunes(tableau)

    for cellules in tableau["lignes"]:

        if not cellules:
            continue

        index_date, date_match = trouver_date_dans_ligne(
            cellules,
            publication
        )

        if not date_match:
            continue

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

        if jeunesse:

            if len(cellules) < 7:
                continue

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

            stade = cellules[-1]

            for position, categorie in enumerate(CATEGORIES_JEUNES):

                heure = (
                    analyser_heure(cellules[position])
                    if position < len(cellules)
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
                    "publication": publication.isoformat(),
                })

        else:

            if len(cellules) < 6:
                continue

            heure = analyser_heure(cellules[0])

            if not heure:
                continue

            if index_equipe in (2, 3):
                domicile_exterieur = "visiteur"
                adversaire = " ".join(cellules[4:6])

            elif index_equipe in (4, 5):
                domicile_exterieur = "domicile"
                adversaire = " ".join(cellules[2:4])

            else:
                continue

            resultats.append({
                "club": club,
                "categorie": "Seniors",
                "date": date_match,
                "heure": heure,
                "adversaire": adversaire.strip(),
                "domicile_exterieur": domicile_exterieur,
                "stade": cellules[-1],
                "document": document,
                "url": url,
                "publication": publication.isoformat(),
            })

    return resultats


# ==================================================
# ANALYSE DES DOCUMENTS
# ==================================================

def analyser_docx(document):
    contenu = telecharger_document(document["url"])

    tableaux = extraire_tableaux_docx(contenu)

    resultats = []

    for tableau in tableaux:
        resultats.extend(
            extraire_matchs_tableau(
                tableau,
                document["nom"],
                document["url"]
            )
        )

    return resultats


def analyser_pdf(document):
    contenu = telecharger_document(document["url"])

    chemin = "document_temporaire.pdf"

    with open(chemin, "wb") as fichier:
        fichier.write(contenu)

    lecteur = PdfReader(chemin)

    return " ".join(
        page.extract_text() or ""
        for page in lecteur.pages
    )


# ==================================================
# IDENTIFICATION ET DEDOUBLONNAGE
# ==================================================

def cle_match(match):
    return "|".join([
        match["club"],
        match["categorie"],
        normaliser(match["adversaire"]),
    ])


def choisir_programmation_la_plus_recente(matchs):
    selection = {}

    for match in matchs:
        cle = cle_match(match)

        ancienne = selection.get(cle)

        if ancienne is None:
            selection[cle] = match
            continue

        date_nouvelle = match.get("publication", "")
        date_ancienne = ancienne.get("publication", "")

        if date_nouvelle > date_ancienne:
            selection[cle] = match

    return list(selection.values())


# ==================================================
# HISTORIQUE ET DETECTION DES MODIFICATIONS
# ==================================================

def charger_json(chemin, valeur_defaut):
    if not os.path.exists(chemin):
        return valeur_defaut

    try:
        with open(
            chemin,
            "r",
            encoding="utf-8"
        ) as fichier:
            return json.load(fichier)

    except Exception:
        return valeur_defaut


def enregistrer_json(chemin, donnees):
    with open(
        chemin,
        "w",
        encoding="utf-8"
    ) as fichier:
        json.dump(
            donnees,
            fichier,
            ensure_ascii=False,
            indent=2
        )


def comparer_avec_historique(matchs_actuels):
    ancien_historique = charger_json(
        FICHIER_HISTORIQUE,
        {}
    )

    nouveau_historique = {}
    modifications = []

    champs_a_comparer = [
        "date",
        "heure",
        "stade",
        "domicile_exterieur",
    ]

    for match in matchs_actuels:
        cle = cle_match(match)

        ancien = ancien_historique.get(cle)

        if ancien:
            changements = {}

            for champ in champs_a_comparer:
                ancienne_valeur = ancien.get(champ)
                nouvelle_valeur = match.get(champ)

                if ancienne_valeur != nouvelle_valeur:
                    changements[champ] = {
                        "ancienne_valeur": ancienne_valeur,
                        "nouvelle_valeur": nouvelle_valeur,
                    }

            if changements:
                modifications.append({
                    "type": "modification",
                    "club": match["club"],
                    "categorie": match["categorie"],
                    "adversaire": match["adversaire"],
                    "changements": changements,
                    "ancien_document": ancien.get("document"),
                    "nouveau_document": match.get("document"),
                    "url": match.get("url"),
                })

        else:
            modifications.append({
                "type": "nouveau_match",
                "club": match["club"],
                "categorie": match["categorie"],
                "adversaire": match["adversaire"],
                "date": match["date"],
                "heure": match["heure"],
                "stade": match["stade"],
                "document": match["document"],
                "url": match["url"],
            })

        nouveau_historique[cle] = match

    enregistrer_json(
        FICHIER_HISTORIQUE,
        nouveau_historique
    )

    enregistrer_json(
        FICHIER_MODIFICATIONS,
        {
            "checked_at": datetime.now(ZONE).isoformat(),
            "nombre_modifications": len(modifications),
            "modifications": modifications,
        }
    )

    return modifications


# ==================================================
# EXECUTION PRINCIPALE
# ==================================================

def main():
    os.makedirs(
        DOSSIER_DATA,
        exist_ok=True
    )

    documents = recuperer_documents()

    resultats_bruts = []
    erreurs = []
    analyses = 0

    for document in documents:
        nom = document["nom"].lower()

        try:
            if nom.endswith(".docx"):
                resultats_bruts.extend(
                    analyser_docx(document)
                )
                analyses += 1

            elif nom.endswith(".pdf"):
                analyser_pdf(document)
                analyses += 1

        except Exception as erreur:
            erreurs.append({
                "document": document["nom"],
                "url": document["url"],
                "erreur": str(erreur),
            })

    # Conserver la programmation la plus récente
    tous_matchs = choisir_programmation_la_plus_recente(
        resultats_bruts
    )

    # Comparer avec l'exécution précédente
    modifications = comparer_avec_historique(
        tous_matchs
    )

    maintenant = datetime.now(ZONE)

    # Ne montrer dans le rapport principal
    # que les matchs encore à venir
    matchs_a_venir = []

    for match in tous_matchs:
        match["statut"] = statut_match(
            match["date"],
            match["heure"]
        )

        if match["statut"] == "à venir":
            matchs_a_venir.append(match)

    matchs_a_venir.sort(
        key=lambda x: (
            x["date"],
            x["heure"],
            x["club"],
            x["categorie"],
        )
    )

    rapport = {
        "version": "2.0",
        "checked_at": maintenant.isoformat(),
        "documents_recenses": len(documents),
        "documents_analyses": analyses,
        "erreurs_extraction": len(erreurs),
        "matchs_extraits": len(tous_matchs),
        "matchs_a_venir": len(matchs_a_venir),
        "nombre_modifications": len(modifications),
        "resultats": matchs_a_venir,
        "erreurs": erreurs,
    }

    enregistrer_json(
        os.path.join(DOSSIER_DATA, "rapport.json"),
        rapport
    )

    enregistrer_json(
        os.path.join(DOSSIER_DATA, "catalogue.json"),
        {
            "checked_at": maintenant.isoformat(),
            "documents": documents,
        }
    )

    print(json.dumps(
        rapport,
        ensure_ascii=False,
        indent=2
    ))


if __name__ == "__main__":
    main()
