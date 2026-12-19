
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

PAGES = [
    "https://www.lfwo-dz.net/",
    "https://www.lfwo-dz.net/archives.php"
]

EXTENSIONS = (".pdf", ".doc", ".docx")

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

HEADERS = {"User-Agent": "Mozilla/5.0 LFWO-Monitor/2.0"}


def normalize(text):
    text = unicodedata.normalize("NFKC", str(text)).upper()
    text = re.sub(r"[\u064B-\u065F\u0670]", "", text)
    text = text.replace("ـ", "")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def scan_page(page_url):
    response = requests.get(page_url, headers=HEADERS, timeout=40)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    documents = []

    for link in soup.find_all("a", href=True):
        url = urljoin(page_url, link["href"])
        clean_url = url.lower().split("?")[0]

        if clean_url.endswith(EXTENSIONS):
            documents.append({
                "name": link.get_text(" ", strip=True) or url.split("/")[-1],
                "url": url,
                "source_page": page_url
            })

    return documents


def extract_pdf(content):
    reader = PdfReader(BytesIO(content))
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def extract_docx(content):
    doc = Document(BytesIO(content))
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]

    for table in doc.tables:
        for row in table.rows:
            paragraphs.append(" | ".join(cell.text for cell in row.cells))

    return "\n".join(paragraphs)


def get_team(row_text):
    normalized = normalize(row_text)

    for code, aliases in EQUIPES.items():
        for alias in aliases:
            alias_n = normalize(alias)

            if alias_n in ("NST", "CFO", "CF ORAN", "NS TLELAT"):
                pattern = r"(?<![A-Z0-9])" + re.escape(alias_n) + r"(?![A-Z0-9])"
                if re.search(pattern, normalized):
                    return code
            elif alias_n in normalized:
                return code

    return None


def parse_date(value):
    match = re.search(r"\b(20\d{2})[-/](\d{1,2})[-/](\d{1,2})\b", value)
    if not match:
        return None

    year, month, day = match.groups()
    return f"{year}-{int(month):02d}-{int(day):02d}"


def parse_time(value):
    value = normalize(value).replace(" ", "")

    # Exemples LFWO : 30سا14 = 14:30 ; 00سا09 = 09:00
    match = re.search(r"(\d{1,2})سا(\d{1,2})", value)
    if match:
        minutes, hours = map(int, match.groups())
        if hours < 24 and minutes < 60:
            return f"{hours:02d}:{minutes:02d}"

    match = re.search(r"\b([01]?\d|2[0-3]):([0-5]\d)\b", value)
    if match:
        return f"{int(match.group(1)):02d}:{match.group(2)}"

    return None


def extract_matches_from_docx(content, document):
    doc = Document(BytesIO(content))
    matches = []

    for table in doc.tables:
        rows = []

        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows.append(cells)

        table_text = normalize(" ".join(" ".join(r) for r in rows))
        youth_table = any(x in table_text for x in ["U15", "U17", "U20"])

        for cells in rows:
            if not cells:
                continue

            joined = " | ".join(cells)
            date = None

            for cell in cells:
                date = parse_date(cell)
                if date:
                    break

            if not date:
                continue

            # Tableau des jeunes : horaires U15/U17/U20,
            # date, équipe visiteuse, équipe locale, stade.
            if youth_table and len(cells) >= 9:
                visitor_code = cells[4]
                visitor_name = cells[5]
                home_code = cells[6]
                home_name = cells[7]
                stadium = cells[8]

                categories = {
                    "U15": parse_time(cells[0]),
                    "U17": parse_time(cells[1]),
                    "U20": parse_time(cells[2])
                }

                for category, time in categories.items():
                    if not time:
                        continue

                    visitor = f"{visitor_code} {visitor_name}".strip()
                    home = f"{home_code} {home_name}".strip()

                    club = get_team(visitor)
                    side = "visiteur"

                    if not club:
                        club = get_team(home)
                        side = "local"

                    if club:
                        opponent = home if side == "visiteur" else visitor

                        matches.append({
                            "club": club,
                            "categorie": category,
                            "date": date,
                            "heure": time,
                            "adversaire": opponent,
                            "domicile_exterieur": side,
                            "stade": stadium,
                            "document": document["name"],
                            "url": document["url"]
                        })

            # Tableau des seniors : heure, date,
            # équipe visiteuse, équipe locale, stade.
            elif not youth_table and len(cells) >= 7:
                time = parse_time(cells[0])

                if not time:
                    continue

                visitor = f"{cells[2]} {cells[3]}".strip()
                home = f"{cells[4]} {cells[5]}".strip()

                club = get_team(visitor)
                side = "visiteur"

                if not club:
                    club = get_team(home)
                    side = "local"

                if club:
                    opponent = home if side == "visiteur" else visitor

                    matches.append({
                        "club": club,
                        "categorie": "Seniors",
                        "date": date,
                        "heure": time,
                        "adversaire": opponent,
                        "domicile_exterieur": side,
                        "stade": cells[6],
                        "document": document["name"],
                        "url": document["url"]
                    })

    return matches


def main():
    all_documents = []
    errors = []

    for page in PAGES:
        try:
            all_documents.extend(scan_page(page))
        except Exception as error:
            errors.append({"page": page, "error": str(error)})

    unique = {doc["url"]: doc for doc in all_documents}
    documents = list(unique.values())

    os.makedirs("data", exist_ok=True)

    catalogue = {
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "documents_count": len(documents),
        "documents": documents,
        "errors": errors
    }

    with open("data/catalogue.json", "w", encoding="utf-8") as f:
        json.dump(catalogue, f, ensure_ascii=False, indent=2)

    all_matches = []
    analysed = 0
    unsupported = 0
    extraction_errors = 0

    for index, document in enumerate(documents, 1):
        print(f"[{index}/{len(documents)}] {document['name']}")

        url = document["url"].lower().split("?")[0]

        try:
            response = requests.get(
                document["url"],
                headers=HEADERS,
                timeout=60
            )
            response.raise_for_status()
            content = response.content

            if url.endswith(".doc"):
                unsupported += 1
                print("Ancien format DOC : conversion à ajouter")
                continue

            if url.endswith(".docx"):
                text = extract_docx(content)
                matches = extract_matches_from_docx(content, document)

            elif url.endswith(".pdf"):
                text = extract_pdf(content)
                matches = []

            else:
                unsupported += 1
                continue

            analysed += 1
            all_matches.extend(matches)

            print(f"Matchs NST/CFO trouvés : {len(matches)}")

        except Exception as error:
            extraction_errors += 1
            print("Erreur :", error)

    # Élimination des doublons exacts
    unique_matches = {}
    for match in all_matches:
        key = (
            match["club"], match["categorie"], match["date"],
            match["heure"], match["adversaire"], match["stade"]
        )
        unique_matches[key] = match

    matches = list(unique_matches.values())
    matches.sort(key=lambda x: (x["date"], x["heure"], x["club"]))

    today = datetime.now().date().isoformat()

    for match in matches:
        match["statut"] = "à venir" if match["date"] >= today else "passé"

    report = {
        "checked_at": datetime.now(timezone.utc).isoformat(),
        "documents_recenses": len(documents),
        "documents_analyses": analysed,
        "documents_non_pris_en_charge": unsupported,
        "erreurs_extraction": extraction_errors,
        "nombre_matchs": len(matches),
        "matchs": matches
    }

    with open("data/rapport.json", "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print("\n===== BILAN LFWO =====")
    print("Documents recensés :", len(documents))
    print("Documents analysés :", analysed)
    print("Documents non pris en charge :", unsupported)
    print("Erreurs extraction :", extraction_errors)
    print("Matchs NST/CFO :", len(matches))
    print("Rapport : data/rapport.json")


if __name__ == "__main__":
    main()
