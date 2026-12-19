
import os
import re
import json
import hashlib
import requests
import unicodedata

from datetime import datetime, date
from urllib.parse import urljoin, unquote
from bs4 import BeautifulSoup
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from io import BytesIO

BASE_URL = "https://www.lfwo-dz.net/"
ARCHIVES_URL = urljoin(BASE_URL, "archives.php")

DOSSIER = "data"
os.makedirs(DOSSIER, exist_ok=True)

FICHIER_HISTORIQUE = os.path.join(DOSSIER, "historique.json")
FICHIER_MODIFICATIONS = os.path.join(DOSSIER, "modifications.json")
FICHIER_RAPPORT = os.path.join(DOSSIER, "rapport.json")

ALIASES = {
    "NST": [
        "NST", "NS TLELAT",
        "نجاح واد تليلات", "نجاح وادي تليلات",
        "نجاح واد التليلات", "نجاح وادي التليلات"
    ],
    "CFO": [
        "CFO", "CF ORAN", "فجر وهران"
    ]
}

CATEGORIES = {
    "Seniors": ["SENIORS", "SENIOR", "أكابر", "الاكابر"],
    "U15": ["U15", "U 15", "أقل من 15", "أقل من 15 سنة"],
    "U17": ["U17", "U 17", "أقل من 17", "أقل من 17 سنة"],
    "U20": ["U20", "U 20", "أقل من 20", "أقل من 20 سنة"]
}

MOTS_PROGRAMMATION = [
    "PROGRAMMATION", "PROGRAMME", "PROGRAMMEE",
    "PROGRAMMATION DES RENCONTRES",
    "برمجة", "البرمجة", "مباريات الجولة"
]

MOTS_RESULTATS = [
    "RESULTAT", "RESULTATS", "RESULTATS DES RENCONTRES",
    "النتائج", "نتائج المقابلات", "نتائج المباريات"
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; LFWO-Monitor/3.0)"
}

session = requests.Session()
session.headers.update(HEADERS)


def normaliser(texte):
    texte = str(texte or "").upper()
    texte = unicodedata.normalize("NFKD", texte)
    texte = "".join(
        c for c in texte
        if not unicodedata.combining(c)
    )
    texte = texte.replace("ـ", "")
    texte = re.sub(r"[أإآٱ]", "ا", texte)
    texte = re.sub(r"[ى]", "ي", texte)
    texte = re.sub(r"[ؤ]", "و", texte)
    texte = re.sub(r"[ئ]", "ي", texte)
    texte = re.sub(r"[^\w\s:/.-]", " ", texte)
    return re.sub(r"\s+", " ", texte).strip()


def date_publication(url):
    nom = unquote(url.split("/")[-1])

    m = re.search(
        r"(\d{2})-(\d{2})-(\d{4})-(\d{2}):(\d{2}):(\d{2})",
        nom
    )

    if not m:
        return None

    try:
        return datetime(
            int(m.group(3)),
            int(m.group(2)),
            int(m.group(1)),
            int(m.group(4)),
            int(m.group(5)),
            int(m.group(6))
        )
    except ValueError:
        return None


def date_valide(date_match, publication):
    if not date_match or not publication:
        return False

    ecart = (date_match - publication.date()).days

    return 0 <= ecart <= 120


def extraire_date(texte):
    texte = normaliser(texte)

    mois = {
        "JANVIER": 1, "FEVRIER": 2, "MARS": 3,
        "AVRIL": 4, "MAI": 5, "JUIN": 6,
        "JUILLET": 7, "AOUT": 8, "SEPTEMBRE": 9,
        "OCTOBRE": 10, "NOVEMBRE": 11, "DECEMBRE": 12
    }

    # Formats numériques : 19/12/2026 ou 19-12-2026
    m = re.search(
        r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b",
        texte
    )

    if m:
        try:
            return date(
                int(m.group(3)),
                int(m.group(2)),
                int(m.group(1))
            )
        except ValueError:
            pass

    # Formats français : 19 DECEMBRE 2026
    for nom_mois, numero in mois.items():
        m = re.search(
            rf"\b(\d{{1,2}})\s+{nom_mois}\s+(20\d{{2}})\b",
            texte
        )
        if m:
            try:
                return date(
                    int(m.group(2)),
                    numero,
                    int(m.group(1))
                )
            except ValueError:
                pass

    return None


def extraire_heure(texte):
    texte = normaliser(texte)

    m = re.search(
        r"\b([01]?\d|2[0-3])\s*[:H]\s*([0-5]\d)\b",
        texte
    )

    if not m:
        return None

    return f"{int(m.group(1)):02d}:{m.group(2)}"


def identifier_club(texte):
    t = normaliser(texte)

    for club, aliases in ALIASES.items():
        for alias in aliases:
            if normaliser(alias) in t:
                return club

    return None


def identifier_categorie(texte):
    t = normaliser(texte)

    for categorie, aliases in CATEGORIES.items():
        for alias in aliases:
            if normaliser(alias) in t:
                return categorie

    return None


def est_programmation(contexte):
    t = normaliser(contexte)

    if any(normaliser(m) in t for m in MOTS_RESULTATS):
        return False

    return any(
        normaliser(m) in t
        for m in MOTS_PROGRAMMATION
    )


def extraire_stade(texte):
    lignes = [x.strip() for x in str(texte).splitlines() if x.strip()]

    for ligne in lignes:
        t = normaliser(ligne)

        if any(m in t for m in [
            "STADE", "TERRAIN", "ملعب", "الميدان"
        ]):
            return ligne[:120]

    return None


def texte_tableau(table):
    lignes = []

    for row in table.rows:
        cellules = [
            c.text.strip().replace("\n", " ")
            for c in row.cells
        ]
        lignes.append(" | ".join(cellules))

    return "\n".join(lignes)


def iterer_contenu_docx(document):
    body = document.element.body

    for element in body.iterchildren():
        if isinstance(element, CT_P):
            yield Paragraph(element, document)

        elif isinstance(element, CT_Tbl):
            yield Table(element, document)


def extraire_liens():
    liens = {}

    for page in [BASE_URL, ARCHIVES_URL]:
        try:
            response = session.get(page, timeout=30)
            response.raise_for_status()

            soup = BeautifulSoup(response.text, "html.parser")

            for a in soup.find_all("a", href=True):
                href = urljoin(page, a["href"])
                nom = unquote(href).lower()

                if nom.endswith((".docx", ".pdf", ".doc")):
                    liens[href] = True

        except Exception as e:
            print("Erreur page :", page, str(e))

    return list(liens.keys())


def telecharger_document(url):
    response = session.get(url, timeout=45)
    response.raise_for_status()
    return response.content


def extraire_tableaux_docx(contenu, url):
    document = Document(BytesIO(contenu))
    publication = date_publication(url)

    resultats = []
    contexte = []
    derniere_date = None
    dernier_stade = None
    mode_programmation = False

    for element in iterer_contenu_docx(document):

        if isinstance(element, Paragraph):
            texte = element.text.strip()

            if not texte:
                continue

            contexte.append(texte)
            contexte = contexte[-8:]

            nouvelle_date = extraire_date(texte)
            if nouvelle_date:
                derniere_date = nouvelle_date

            stade = extraire_stade(texte)
            if stade:
                dernier_stade = stade

            if est_programmation(texte):
                mode_programmation = True

            if any(
                normaliser(m) in normaliser(texte)
                for m in MOTS_RESULTATS
            ):
                mode_programmation = False

        elif isinstance(element, Table):
            texte = texte_tableau(element)

            contexte_tableau = "\n".join(contexte)
            contexte_complet = contexte_tableau + "\n" + texte

            # Le tableau doit être associé à une section de programmation.
            programmation = (
                mode_programmation
                or est_programmation(contexte_tableau)
            )

            if programmation:
                date_tableau = extraire_date(contexte_complet)
                if not date_tableau:
                    date_tableau = derniere_date

                if date_tableau and date_valide(
                    date_tableau, publication
                ):
                    stade = extraire_stade(contexte_complet)
                    if not stade:
                        stade = dernier_stade

                    resultats.extend(
                        analyser_tableau(
                            element,
                            url,
                            date_tableau,
                            stade
                        )
                    )

            # Important : ne pas transporter un ancien titre
            # vers le tableau suivant.
            contexte = []

    return resultats


def analyser_tableau(table, url, date_match, stade):
    lignes = []

    for row in table.rows:
        cellules = [
            c.text.strip().replace("\n", " ")
            for c in row.cells
        ]
        lignes.append(cellules)

    texte_complet = normaliser(
        " ".join(" ".join(ligne) for ligne in lignes)
    )

    categorie = identifier_categorie(texte_complet)

    if not categorie:
        return []

    resultat = []

    for ligne in lignes:
        texte_ligne = " ".join(ligne)
        club = identifier_club(texte_ligne)

        if not club:
            continue

        heure = extraire_heure(texte_ligne)

        # Le tableau peut avoir une colonne pour chaque horaire.
        # On conserve uniquement les lignes qui ont une heure.
        if not heure:
            continue

        equipes = []

        for cellule in ligne:
            nom = cellule.strip()

            if len(nom) < 3:
                continue

            if identifier_club(nom):
                continue

            if extraire_heure(nom):
                continue

            if extraire_date(nom):
                continue

            if normaliser(nom) in [
                "DOMICILE", "EXTERIEUR", "VISITEUR",
                "RECEVANT", "EQUIPE", "ADVERSAIRE"
            ]:
                continue

            equipes.append(nom)

        adversaire = None

        for nom in equipes:
            if nom and nom not in adversaire if adversaire else True:
                adversaire = nom
                break

        if not adversaire:
            continue

        texte_norm = normaliser(texte_ligne)

        domicile = None

        if any(x in texte_norm for x in [
            "DOMICILE", "RECEVANT", "CHEZ"
        ]):
            domicile = True

        elif any(x in texte_norm for x in [
            "EXTERIEUR", "VISITEUR", "DEPLACEMENT"
        ]):
            domicile = False

        resultat.append({
            "club": club,
            "categorie": categorie,
            "date": date_match.isoformat(),
            "heure": heure,
            "adversaire": adversaire,
            "domicile": domicile,
            "stade": stade,
            "document": unquote(url.split("/")[-1]),
            "url": url
        })

    return resultat


def charger_json(chemin, valeur_defaut):
    if not os.path.exists(chemin):
        return valeur_defaut

    try:
        with open(chemin, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return valeur_defaut


def sauvegarder_json(chemin, contenu):
    with open(chemin, "w", encoding="utf-8") as f:
        json.dump(
            contenu,
            f,
            ensure_ascii=False,
            indent=2
        )


def cle_match(match):
    base = "|".join([
        match.get("club", ""),
        match.get("categorie", ""),
        match.get("adversaire", ""),
        match.get("date", "")
    ])

    return hashlib.sha256(
        normaliser(base).encode("utf-8")
    ).hexdigest()


def comparer_avec_historique(matchs):
    ancien = charger_json(FICHIER_HISTORIQUE, {})
    nouveau = {}
    modifications = []

    for match in matchs:
        cle = cle_match(match)
        nouveau[cle] = match

        precedent = ancien.get(cle)

        if not precedent:
            modifications.append({
                "type": "nouveau_match",
                "match": match
            })
            continue

        changements = {}

        for champ in ["date", "heure", "stade", "domicile"]:
            if precedent.get(champ) != match.get(champ):
                changements[champ] = {
                    "ancien": precedent.get(champ),
                    "nouveau": match.get(champ)
                }

        if changements:
            modifications.append({
                "type": "match_modifie",
                "match": match,
                "changements": changements
            })

    sauvegarder_json(FICHIER_HISTORIQUE, nouveau)
    sauvegarder_json(FICHIER_MODIFICATIONS, modifications)

    return modifications


def main():
    debut = datetime.now().astimezone()

    liens = extraire_liens()

    tous_matchs = []
    erreurs = []
    documents_analyses = 0

    for url in liens:
        if not url.lower().endswith(".docx"):
            continue

        try:
            contenu = telecharger_document(url)
            matchs = extraire_tableaux_docx(contenu, url)

            tous_matchs.extend(matchs)
            documents_analyses += 1

        except Exception as e:
            erreurs.append({
                "url": url,
                "erreur": str(e)
            })

    # Éliminer les doublons exacts
    uniques = {}

    for match in tous_matchs:
        cle = cle_match(match)
        uniques[cle] = match

    tous_matchs = list(uniques.values())

    aujourd_hui = date.today()

    matchs_a_venir = [
        m for m in tous_matchs
        if date.fromisoformat(m["date"]) >= aujourd_hui
        and m.get("club") in ["NST", "CFO"]
    ]

    modifications = comparer_avec_historique(matchs_a_venir)

    rapport = {
        "version": "3.0",
        "checked_at": debut.isoformat(),
        "documents_recenses": len(liens),
        "documents_analyses": documents_analyses,
        "erreurs_extraction": len(erreurs),
        "matchs_extraits": len(tous_matchs),
        "matchs_a_venir": len(matchs_a_venir),
        "nombre_modifications": len(modifications),
        "resultats": matchs_a_venir,
        "modifications": modifications,
        "erreurs": erreurs
    }

    sauvegarder_json(FICHIER_RAPPORT, rapport)

    print(json.dumps(
        rapport,
        ensure_ascii=False,
        indent=2
    ))


if __name__ == "__main__":
    main()
