
import os
import re
import json
import hashlib
import requests
import unicodedata

from datetime import datetime, date
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, unquote, urlparse
from bs4 import BeautifulSoup
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from io import BytesIO


# =====================================================
# CONFIGURATION
# =====================================================

BASE_URL = "https://www.lfwo-dz.net/"
ARCHIVES_URL = urljoin(BASE_URL, "archives.php")

DOSSIER = "data"
os.makedirs(DOSSIER, exist_ok=True)

FICHIER_HISTORIQUE = os.path.join(DOSSIER, "historique.json")
FICHIER_MODIFICATIONS = os.path.join(DOSSIER, "modifications.json")
FICHIER_RAPPORT = os.path.join(DOSSIER, "rapport.json")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,*/*",
    "Accept-Language": "fr-FR,fr;q=0.9,ar;q=0.8"
}

session = requests.Session()
session.headers.update(HEADERS)

ALIASES = {
    "NST": [
        "NST",
        "NS TLELAT",
        "نجاح واد تليلات",
        "نجاح وادي تليلات",
        "نجاح واد التليلات",
        "نجاح وادي التليلات"
    ],
    "CFO": [
        "CFO",
        "CF ORAN",
        "فجر وهران"
    ]
}

CATEGORIES = {
    "Seniors": [
        "SENIORS",
        "SENIOR",
        "أكابر",
        "الاكابر"
    ],
    "U15": [
        "U15",
        "U 15",
        "أقل من 15",
        "أقل من 15 سنة"
    ],
    "U17": [
        "U17",
        "U 17",
        "أقل من 17",
        "أقل من 17 سنة"
    ],
    "U20": [
        "U20",
        "U 20",
        "أقل من 20",
        "أقل من 20 سنة"
    ]
}

MOTS_PROGRAMMATION = [
    "PROGRAMMATION",
    "PROGRAMME",
    "PROGRAMMATION DES RENCONTRES",
    "برمجة",
    "البرمجة",
    "مباريات الجولة"
]

MOTS_RESULTATS = [
    "RESULTAT",
    "RESULTATS",
    "RESULTATS DES RENCONTRES",
    "النتائج",
    "نتائج المقابلات",
    "نتائج المباريات"
]


# =====================================================
# NORMALISATION
# =====================================================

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

    return re.sub(r"\s+", " ", texte).strip()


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


# =====================================================
# DATES ET HEURES
# =====================================================

def date_publication(url):
    nom = unquote(urlparse(url).path.split("/")[-1])

    m = re.search(
        r"(\d{2})-(\d{2})-(\d{4})-(\d{2})[:_](\d{2})[:_](\d{2})",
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
        "JANVIER": 1,
        "FEVRIER": 2,
        "MARS": 3,
        "AVRIL": 4,
        "MAI": 5,
        "JUIN": 6,
        "JUILLET": 7,
        "AOUT": 8,
        "SEPTEMBRE": 9,
        "OCTOBRE": 10,
        "NOVEMBRE": 11,
        "DECEMBRE": 12
    }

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


# =====================================================
# RECUPERATION DES DOCUMENTS
# =====================================================

def est_document(url):
    chemin = unquote(urlparse(url).path).lower()

    return chemin.endswith((".docx", ".doc", ".pdf"))


def extraire_liens():
    liens = set()
    erreurs = []

    pages = [
        BASE_URL,
        ARCHIVES_URL
    ]

    for page in pages:
        try:
            print("Lecture de la page :", page)

            response = session.get(
                page,
                timeout=45
            )

            response.raise_for_status()

            print("Statut HTTP :", response.status_code)
            print("Adresse finale :", response.url)

            soup = BeautifulSoup(
                response.content,
                "html.parser"
            )

            # Liens HTML classiques
            for a in soup.find_all("a", href=True):
                href = a.get("href", "").strip()

                if not href:
                    continue

                url = urljoin(response.url, href)

                if est_document(url):
                    liens.add(url)

            # Liens présents dans le code HTML brut
            motifs = re.findall(
                r"""(?:href|src)\s*=\s*["']([^"']+)["']""",
                response.text,
                flags=re.IGNORECASE
            )

            for lien in motifs:
                url = urljoin(response.url, lien)

                if est_document(url):
                    liens.add(url)

            print(
                "Documents trouvés sur cette page :",
                len(liens)
            )

        except Exception as e:
            erreurs.append({
                "page": page,
                "erreur": str(e)
            })

            print("ERREUR PAGE :", str(e))

    liens = sorted(liens)

    print("TOTAL DOCUMENTS :", len(liens))

    return liens, erreurs


def telecharger_document(url):
    response = session.get(
        url,
        timeout=60
    )

    response.raise_for_status()

    if not response.content:
        raise ValueError("Document vide")

    return response.content


# =====================================================
# LECTURE WORD
# =====================================================

def iterer_contenu_docx(document):
    body = document.element.body

    for element in body.iterchildren():

        if isinstance(element, CT_P):
            yield Paragraph(element, document)

        elif isinstance(element, CT_Tbl):
            yield Table(element, document)


def texte_tableau(table):
    lignes = []

    for row in table.rows:
        cellules = [
            cellule.text.strip().replace("\n", " ")
            for cellule in row.cells
        ]

        lignes.append(" | ".join(cellules))

    return "\n".join(lignes)


def est_section_programmation(texte):
    t = normaliser(texte)

    if any(normaliser(m) in t for m in MOTS_RESULTATS):
        return False

    return any(normaliser(m) in t for m in MOTS_PROGRAMMATION)


def extraire_stade(texte):
    lignes = [
        ligne.strip()
        for ligne in str(texte).splitlines()
        if ligne.strip()
    ]

    for ligne in lignes:
        t = normaliser(ligne)

        if any(m in t for m in [
            "STADE",
            "TERRAIN",
            "ملعب",
            "الميدان"
        ]):
            return ligne[:120]

    return None


# =====================================================
# ANALYSE DES TABLEAUX
# =====================================================

def analyser_tableau(table, url, date_match, stade, contexte):
    lignes = []

    for row in table.rows:
        cellules = [
            cellule.text.strip().replace("\n", " ")
            for cellule in row.cells
        ]

        lignes.append(cellules)

    texte_table = "\n".join(
        " | ".join(ligne)
        for ligne in lignes
    )

    texte_complet = contexte + "\n" + texte_table

    categorie = identifier_categorie(texte_complet)

    if not categorie:
        return []

    publication = date_publication(url)

    resultats = []

    for ligne in lignes:
        texte_ligne = " | ".join(ligne)

        club = identifier_club(texte_ligne)

        if not club:
            continue

        heure = extraire_heure(texte_ligne)

        if not heure:
            continue

        adversaire = None

        for cellule in ligne:
            nom = cellule.strip()

            if not nom:
                continue

            if identifier_club(nom):
                continue

            if extraire_heure(nom):
                continue

            if extraire_date(nom):
                continue

            nom_norm = normaliser(nom)

            if nom_norm in [
                "DOMICILE",
                "EXTERIEUR",
                "VISITEUR",
                "RECEVANT",
                "EQUIPE",
                "ADVERSAIRE"
            ]:
                continue

            if len(nom) < 3:
                continue

            adversaire = nom
            break

        if not adversaire:
            continue

        texte_norm = normaliser(texte_ligne)

        domicile = None

        if any(x in texte_norm for x in [
            "DOMICILE",
            "RECEVANT",
            "CHEZ"
        ]):
            domicile = True

        elif any(x in texte_norm for x in [
            "EXTERIEUR",
            "VISITEUR",
            "DEPLACEMENT"
        ]):
            domicile = False

        resultats.append({
            "club": club,
            "categorie": categorie,
            "date": date_match.isoformat(),
            "heure": heure,
            "adversaire": adversaire,
            "domicile": domicile,
            "stade": stade,
            "document": unquote(
                urlparse(url).path.split("/")[-1]
            ),
            "url": url,
            "publication": (
                publication.isoformat()
                if publication else None
            )
        })

    return resultats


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
            contexte = contexte[-10:]

            nouvelle_date = extraire_date(texte)

            if nouvelle_date:
                derniere_date = nouvelle_date

            stade = extraire_stade(texte)

            if stade:
                dernier_stade = stade

            texte_norm = normaliser(texte)

            if any(
                normaliser(m) in texte_norm
                for m in MOTS_RESULTATS
            ):
                mode_programmation = False

            elif est_section_programmation(texte):
                mode_programmation = True

        elif isinstance(element, Table):

            contexte_tableau = "\n".join(contexte)
            texte_table = texte_tableau(element)

            contexte_complet = (
                contexte_tableau + "\n" + texte_table
            )

            programmation = (
                mode_programmation
                or est_section_programmation(contexte_tableau)
            )

            if programmation:
                date_tableau = extraire_date(contexte_complet)

                if not date_tableau:
                    date_tableau = derniere_date

                if date_tableau and date_valide(
                    date_tableau,
                    publication
                ):
                    stade = extraire_stade(contexte_complet)

                    if not stade:
                        stade = dernier_stade

                    resultats.extend(
                        analyser_tableau(
                            element,
                            url,
                            date_tableau,
                            stade,
                            contexte_tableau
                        )
                    )

            # Réinitialiser le contexte après chaque tableau
            contexte = []

    return resultats


# =====================================================
# HISTORIQUE ET MODIFICATIONS
# =====================================================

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
        match.get("adversaire", "")
    ])

    return hashlib.sha256(
        normaliser(base).encode("utf-8")
    ).hexdigest()


def comparer_avec_historique(matchs):
    ancien = charger_json(
        FICHIER_HISTORIQUE,
        {}
    )

    nouveau = {}
    modifications = []

    for match in matchs:
        cle = cle_match(match)

        precedent = ancien.get(cle)

        nouveau[cle] = match

        if not precedent:
            modifications.append({
                "type": "nouveau_match",
                "match": match
            })

            continue

        changements = {}

        for champ in [
            "date",
            "heure",
            "stade",
            "domicile"
        ]:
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

    sauvegarder_json(
        FICHIER_HISTORIQUE,
        nouveau
    )

    sauvegarder_json(
        FICHIER_MODIFICATIONS,
        modifications
    )

    return modifications


# =====================================================
# PROGRAMME PRINCIPAL
# =====================================================

def main():
    debut = datetime.now(
        ZoneInfo("Africa/Algiers")
    )

    print("================================")
    print("SURVEILLANCE LFWO - VERSION 3.1")
    print("================================")

    liens, erreurs_pages = extraire_liens()

    documents_analyses = 0
    erreurs = list(erreurs_pages)
    tous_matchs = []

    # Si aucun lien n'est trouvé, ne pas effacer
    # l'historique existant.
    if not liens:
        rapport = {
            "version": "3.1",
            "checked_at": debut.isoformat(),
            "documents_recenses": 0,
            "documents_analyses": 0,
            "erreurs_extraction": len(erreurs),
            "matchs_extraits": 0,
            "matchs_a_venir": 0,
            "nombre_modifications": 0,
            "resultats": [],
            "modifications": [],
            "erreurs": erreurs,
            "alerte": "Aucun document trouvé sur les pages consultées."
        }

        sauvegarder_json(
            FICHIER_RAPPORT,
            rapport
        )

        print(json.dumps(
            rapport,
            ensure_ascii=False,
            indent=2
        ))

        return

    # Analyser les documents Word DOCX
    for url in liens:

        chemin = unquote(
            urlparse(url).path
        ).lower()

        if not chemin.endswith(".docx"):
            continue

        try:
            print("Téléchargement :", url)

            contenu = telecharger_document(url)

            matchs = extraire_tableaux_docx(
                contenu,
                url
            )

            tous_matchs.extend(matchs)

            documents_analyses += 1

            print(
                "Matchs extraits de ce document :",
                len(matchs)
            )

        except Exception as e:
            erreurs.append({
                "url": url,
                "erreur": str(e)
            })

            print("ERREUR DOCUMENT :", str(e))

    # Déduplication : conserver la version publiée
    # le plus récemment.
    uniques = {}

    for match in tous_matchs:
        cle = cle_match(match)

        precedent = uniques.get(cle)

        if not precedent:
            uniques[cle] = match
            continue

        date_nouvelle = match.get("publication") or ""
        date_precedente = precedent.get("publication") or ""

        if date_nouvelle >= date_precedente:
            uniques[cle] = match

    tous_matchs = list(uniques.values())

    aujourd_hui = debut.date()

    matchs_a_venir = []

    for match in tous_matchs:
        try:
            date_match = date.fromisoformat(
                match["date"]
            )

            if (
                date_match >= aujourd_hui
                and match.get("club") in ["NST", "CFO"]
            ):
                matchs_a_venir.append(match)

        except Exception:
            continue

    matchs_a_venir.sort(
        key=lambda m: (
            m.get("date", ""),
            m.get("heure", ""),
            m.get("club", "")
        )
    )

    modifications = comparer_avec_historique(
        matchs_a_venir
    )

    rapport = {
        "version": "3.1",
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

    sauvegarder_json(
        FICHIER_RAPPORT,
        rapport
    )

    print(json.dumps(
        rapport,
        ensure_ascii=False,
        indent=2
    ))


if __name__ == "__main__":
    main()
