#!/usr/bin/env python3
"""LFWO Monitor - collecteur : surveille lfwo-dz.net, extrait les matchs de NST et CFO, détecte les rectificatifs.
Usage :  python monitor.py            (vérification complète)
         python monitor.py --file X.docx   (analyse d'un seul fichier, pour essai)"""
import argparse, hashlib, io, json, os, re, sys, time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import unquote, urljoin

import requests
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph

BASE = os.environ.get("LFWO_BASE", "https://www.lfwo-dz.net/")
PAGES = [BASE, BASE + "archives.php"]
DATA = Path(__file__).parent / "data"
TZ = timezone(timedelta(hours=1))  # heure d'Algérie
NP = "Non précisé"
TRACKED = ("NST", "CFO")
JOURNAL = []


def now():
    return datetime.now(TZ)


def log(msg):
    line = f"{now():%Y-%m-%d %H:%M:%S} {msg}"
    print(line, flush=True)
    JOURNAL.append(line)


# ───────────────────────── Normalisation ─────────────────────────
_DIG = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_INV = {ord(c): None for c in "\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2066\u2067\u2068\u2069\u200b\ufeff\u0640\xa0"}
_TASH = re.compile("[\u064b-\u065f\u0670]")


def clean(t):
    return re.sub(r"\s+", " ", (t or "").translate(_DIG).translate(_INV)).strip()


def norm_ar(t):
    t = _TASH.sub("", clean(t))
    for a, b in (("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ى", "ي"), ("ة", "ه")):
        t = t.replace(a, b)
    return re.sub(r"[.\s]+", " ", t).strip().lower()


def parse_date(t):
    t = clean(t)
    m = re.search(r"(?<!\d)(\d{4})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})(?!\d)", t)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.search(r"(?<!\d)(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{4})(?!\d)", t)
        if not m:
            return None
        d, mo, y = map(int, m.groups())
    return f"{y:04d}-{mo:02d}-{d:02d}" if 1 <= mo <= 12 and 1 <= d <= 31 and 2000 <= y <= 2100 else None


def _score(h, m):
    if not (6 <= h <= 23 and 0 <= m < 60):
        return 0
    return 2 if m % 15 == 0 else 1


def parse_time(t):
    """'30سا14' -> 14:30 ; '14h30' -> 14:30 ; sinon None."""
    t = clean(t)
    m = re.search(r"(?<!\d)(\d{1,2})\s*[hH:]\s*(\d{2})?(?!\d)", t)
    if m:
        h, mi = int(m.group(1)), int(m.group(2) or 0)
        return f"{h:02d}:{mi:02d}" if _score(h, mi) else None
    m = re.search(r"(?<!\d)(\d{1,2})\s*سا\s*(\d{1,2})?(?!\d)", t)
    if not m:
        return None
    a = int(m.group(1))
    if m.group(2) is None:
        return f"{a:02d}:00" if _score(a, 0) else None
    b = int(m.group(2))
    c1, c2 = (b, a), (a, b)  # (heures, minutes) : ordre observé "minutes سا heures", sinon l'inverse
    s1, s2 = _score(*c1), _score(*c2)
    if not (s1 or s2):
        return None
    h, mi = c1 if s1 >= s2 else c2
    return f"{h:02d}:{mi:02d}"


# ───────────────────────── Clubs et stades ─────────────────────────
def _key(t):
    return re.sub(r"[\s.]+", "", norm_ar(t)).upper()


CLUBS = {  # correspondance EXACTE uniquement : NST et RMOT ne se confondent jamais
    "NST": ["NST", "NS TLELAT", "نجاح واد تليلات", "ن. تليلات"],
    "CFO": ["CFO", "CF ORAN", "فجر وهران"],
    "RMOT": ["RMOT", "RM OUED TLELAT", "رائد واد تليلات", "رائد مستقبل تليلات"],
}
_CLUB_IDX = {_key(a): c for c, al in CLUBS.items() for a in al}
STADES = {  # seulement les noms confirmés ; un stade inconnu reste en arabe
    "طافراوي": "Tafraoui", "عين الترك": "Aïn El Turck", "كلوة": "Kloua", "السانية": "Es Senia",
    "السانيا": "Es Senia", "سيد الشحمي": "Sidi Chami", "سيدي الشحمي": "Sidi Chami", "بن عقبة": "Hassi Ben Okba",
    "محقن": "Mohgoun", "قديل": "Gdyel", "بونيف": "Hassi Bounif", "أرزيو": "Arzew",
}
_STADE_IDX = {norm_ar(k): v for k, v in STADES.items()}


def club_of(*texts):
    for t in texts:
        if _key(t) in _CLUB_IDX:
            return _CLUB_IDX[_key(t)]
    return None


# ───────────────────────── Lecture des bulletins DOCX ─────────────────────────
RESULT_WORDS = ("نتائج", "ترتيب", "résultats", "resultats", "classement")
SCHEDULE_WORDS = ("برمجة", "برمجه", "تعديل", "تصحيح", "تأجيل", "تاجيل", "programmation")
CAT_RE = re.compile(r"U\s?(15|17|20)", re.I)


def _rows(table):
    return [[clean(_Cell(tc, table).text) for tc in row._tr.tc_lst] for row in table.rows]


def _heading_cat(h):
    if "أكابر" in h or "seniors" in h.lower():
        return "Seniors"
    m = CAT_RE.search(h)
    return f"U{m.group(1)}" if m else NP


def _table_matches(table, heading, out, warns):
    rows = _rows(table)
    cat_cols, hdr_len = {}, 0
    for cells in rows:
        found = {f"U{m.group(1)}": i for i, c in enumerate(cells) if (m := re.fullmatch(CAT_RE, c))}
        if len(found) >= 2:
            cat_cols, hdr_len = found, len(cells)
            break
    default_cat = _heading_cat(heading)
    is_sched = any(w in heading for w in SCHEDULE_WORDS)
    for cells in rows:
        date = next((d for c in cells if (d := parse_date(c))), None)
        if date is None or len(cells) < 7:
            continue
        vf, va, lf, la, st_ar = cells[-5:]
        vis, loc = club_of(vf, va), club_of(lf, la)
        if cat_cols:
            if len(cells) != hdr_len:
                warns.append(f"Ligne ignorée (colonnes inattendues) : {' | '.join(cells)[:100]}")
                continue
            times = {cat: cells[i] for cat, i in cat_cols.items()}
        else:
            raw = next((c for c in cells[:-5] if parse_date(c) is None and parse_time(c)), "")
            times = {default_cat: raw or NP}
        if not (is_sched or any(parse_time(t) for t in times.values())):
            continue
        for club in {vis, loc} & set(TRACKED):
            home = club == loc
            af, aa = (vf, va) if home else (lf, la)
            for cat, raw in times.items():
                if raw.strip() in ("", "/", "-"):
                    continue
                heure = parse_time(raw)
                if heure is None and raw != NP:
                    warns.append(f"Heure illisible « {raw} » ({club} {cat} {date})")
                out.append({"club": club, "categorie": cat, "date": date, "heure": heure or NP,
                            "adversaire": af or NP, "adversaire_ar": aa or NP, "domicile": home,
                            "stade": _STADE_IDX.get(norm_ar(st_ar)) or st_ar or NP, "stade_ar": st_ar or NP})


def parse_docx(source):
    """source : chemin ou fichier. Retourne (matchs, avertissements)."""
    doc = Document(source)
    out, warns, heading = [], [], ""
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            t = clean(Paragraph(child, doc).text)
            if t:
                heading = t
        elif child.tag == qn("w:tbl") and not any(w in heading.lower() for w in RESULT_WORDS):
            _table_matches(Table(child, doc), heading, out, warns)
    seen, uniq = set(), []
    for m in out:
        k = (m["club"], m["categorie"], m["date"], m["heure"], m["adversaire"])
        if k not in seen:
            seen.add(k)
            uniq.append(m)
    return uniq, warns


# ───────────────────────── Rectificatifs : rejeu de l'historique ─────────────────────────
def _days(a, b):
    return abs((datetime.fromisoformat(a) - datetime.fromisoformat(b)).days)


def _snap(m):
    return {"date": m["date"], "heure": m["heure"], "stade": m["stade"], "lieu": "Domicile" if m["domicile"] else "Extérieur"}


def replay(docs):
    """Rejoue tous les bulletins du plus ancien au plus récent. Résultat identique à chaque exécution (pas de doublons)."""
    state, events = [], []
    for d in sorted(docs.values(), key=lambda x: x.get("published_at") or ""):
        pub = (d.get("published_at") or "")[:10]
        for m in d.get("matches", []):
            same = [s for s in state if (s["club"], s["categorie"], s["adversaire"]) == (m["club"], m["categorie"], m["adversaire"])]
            cur = next((s for s in same if s["date"] == m["date"]), None)
            if cur is None:  # même rencontre déplacée ? (pas encore jouée et date proche), sinon nouvelle rencontre (match retour)
                near = [s for s in same if s["date"] >= pub and _days(s["date"], m["date"]) <= 21]
                cur = min(near, key=lambda s: _days(s["date"], m["date"])) if near else None
            info = {"document": d["id"], "label": d.get("label", ""), "date_publication": d.get("published_at")}
            if cur is None:
                state.append({**m, "id": f'{m["club"]}|{m["categorie"]}|{m["adversaire"]}|{m["date"]}',
                              "versions": [{**_snap(m), **info}]})
                events.append({"type": "NOUVEAU", **{k: m[k] for k in ("club", "categorie", "adversaire")}, "apres": _snap(m), **info})
                continue
            if d["id"] in [v["document"] for v in cur["versions"]]:
                continue
            avant, apres = _snap(cur), _snap(m)
            diff = [k for k in avant if avant[k] != apres[k]]
            if diff:
                events.append({"type": "MODIFIÉ", **{k: m[k] for k in ("club", "categorie", "adversaire")},
                               "changements": diff, "avant": avant, "apres": apres, **info})
                cur.update({k: m[k] for k in ("date", "heure", "stade", "stade_ar", "domicile")})
            cur["versions"].append({**apres, **info})
    for e in events:
        e["id"] = hashlib.sha1(json.dumps([e["type"], e["club"], e["categorie"], e["adversaire"], e["document"], e["apres"]], sort_keys=True).encode()).hexdigest()[:12]
    return state, events


# ───────────────────────── Collecte sur le site ─────────────────────────
def fetch(session, url, **kw):
    last = None
    for i in range(3):
        try:
            r = session.get(url, timeout=40, **kw)
            r.raise_for_status()
            return r
        except Exception as e:
            last = e
            time.sleep(2 * (i + 1))
    raise last


def extract_links(html, page_url):
    links = {}
    for href, label in re.findall(r'<a\b[^>]*?href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', html, re.I | re.S):
        if not re.search(r"(?:^|/)downloads/(?:archives-)?bulletins/.+\.(?:docx?|pdf)$", href, re.I):
            continue
        url = urljoin(page_url, href.strip())
        label = clean(re.sub(r"<[^>]+>", " ", label))
        if url not in links or links[url].lower() == "télécharger":
            links[url] = label
    return links


def doc_meta(url):
    name = unquote(url.rsplit("/", 1)[-1])
    m = re.search(r"(\d{2})-(\d{2})-(\d{4})[-_ ](\d{2})[:_](\d{2})[:_](\d{2})", name)
    return name, (f"{m[3]}-{m[2]}-{m[1]}T{m[4]}:{m[5]}:{m[6]}" if m else None)


def load(name, default):
    p = DATA / name
    try:
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default
    except Exception as e:
        log(f"ATTENTION : {name} illisible ({e}) - sauvegarde .bak créée, données NON écrasées")
        p.rename(p.with_suffix(".bak"))
        return default


def save(name, obj):
    DATA.mkdir(exist_ok=True)
    tmp = DATA / (name + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(DATA / name)


def collect(docs, run):
    s = requests.Session()
    s.headers["User-Agent"] = "Mozilla/5.0 (compatible; LFWO-Monitor)"
    found, ok_pages = {}, 0
    for page in PAGES:
        try:
            html = fetch(s, page).content.decode("utf-8", errors="replace")
            ok_pages += 1
            for u, lab in extract_links(html, page).items():
                found.setdefault(u, lab)
            log(f"Page lue : {page}")
        except Exception as e:
            run["errors"].append(f"Page inaccessible {page} : {e}")
            log(f"ERREUR page {page} : {e}")
    run["site"] = "OK" if ok_pages == len(PAGES) else ("PARTIEL" if ok_pages else "INACCESSIBLE")
    run["found"] = len(found)
    if ok_pages == 0:
        run["alerts"].append("Site inaccessible : données conservées.")
        return
    if not found:
        run["alerts"].append("Aucun document trouvé sur le site (page peut-être modifiée). Historique conservé.")
        return
    for url, label in found.items():
        did, pub = doc_meta(url)
        d = docs.setdefault(did, {"id": did, "url": url, "first_seen": now().isoformat(timespec="seconds"), "status": "nouveau"})
        d.update({"url": url, "label": label or d.get("label", ""), "published_at": pub})
        if not did.lower().endswith(".docx"):
            if d["status"] == "nouveau":
                d.update(status="ignoré", reason="ancien format (.doc/.pdf) non pris en charge pour l'instant")
                run["ignored"] += 1
            continue
        sig = None
        if d["status"] == "analysé":
            try:
                h = s.head(url, timeout=20, allow_redirects=True).headers
                sig = "|".join(h.get(k, "") for k in ("ETag", "Last-Modified", "Content-Length"))
            except Exception:
                sig = None
            if not sig or not sig.strip("|") or sig == d.get("signature"):
                continue  # inchangé, ou pas d'information de version : on ne retélécharge pas
        try:
            r = fetch(s, url)
            run["downloaded"] += 1
            data = r.content
            if data[:2] != b"PK":
                raise ValueError("le fichier n'est pas un .docx valide")
            digest = hashlib.sha256(data).hexdigest()
            if d.get("sha256") == digest and d["status"] == "analysé":
                d["signature"] = sig or d.get("signature")
                continue
            matches, warns = parse_docx(io.BytesIO(data))
            h = r.headers
            d.update(status="analysé", sha256=digest, matches=matches, warnings=warns, error=None,
                     signature=sig or "|".join(h.get(k, "") for k in ("ETag", "Last-Modified", "Content-Length")),
                     analyzed_at=now().isoformat(timespec="seconds"))
            run["analyzed"] += 1
            log(f"Analysé : {d['label'] or did} -> {len(matches)} match(s) NST/CFO")
        except Exception as e:
            d.update(status="erreur", error=str(e))
            run["errors"].append(f"{did} : {e}")
            log(f"ERREUR document {did} : {e}")


# ───────────────────────── Tests de référence ─────────────────────────
PV16 = "16-12-2026-08:38:47.docx"
PV15 = "15-12-2026-12:43:59.docx"
EXP16 = {("NST", "Seniors", "JSMOH", "2026-12-17", "14:30", True, "Tafraoui"),
         ("NST", "U15", "CRBAET", "2026-12-19", "12:30", False, "Aïn El Turck"),
         ("NST", "U17", "CRBAET", "2026-12-19", "11:00", False, "Aïn El Turck"),
         ("NST", "U20", "CRBAET", "2026-12-19", "09:00", False, "Aïn El Turck"),
         ("CFO", "U15", "FCCB", "2026-12-18", "11:00", True, "Kloua"),
         ("CFO", "U17", "FCCB", "2026-12-18", "09:00", True, "Kloua")}
EXP15 = {("NST", c, "RMOT", "2026-12-25", h, True, "Tafraoui") for c, h in (("U15", "12:30"), ("U17", "11:00"), ("U20", "09:00"))}


def _tuple(m):
    return (m["club"], m["categorie"], m["adversaire"], m["date"], m["heure"], m["domicile"], m["stade"])


def run_tests(docs):
    res = []
    unit = [("heure 30سا14 = 14:30", parse_time("30سا14") == "14:30"), ("heure 00سا09 = 09:00", parse_time("00سا09") == "09:00"),
            ("heure 14h30", parse_time("14h30") == "14:30"), ("date 2026-12-17", parse_date("2026-12-17") == "2026-12-17"),
            ("NST ≠ RMOT", club_of("NST") == "NST" and club_of("RMOT") == "RMOT" and club_of("رائد واد تليلات") == "RMOT"),
            ("pas de correspondance partielle", club_of("تليلات") is None)]
    res += [{"test": n, "resultat": "réussi" if ok else "ÉCHEC"} for n, ok in unit]
    for name, key, exp, strict in (("PV 16 (16/12/2026)", PV16, EXP16, True),
                                   ("PV programmation suite (15/12/2026)", PV15, EXP15, False)):
        d = docs.get(key)
        if not d or d.get("status") != "analysé":
            res.append({"test": name, "resultat": "non exécuté (document non analysé)"})
            continue
        got = {_tuple(m) for m in d["matches"]}
        ok = got == exp if strict else exp <= got
        res.append({"test": name, "resultat": "réussi" if ok else "ÉCHEC",
                    **({} if ok else {"manquants": sorted(map(str, exp - got)), "en_trop": sorted(map(str, got - exp)) if strict else []})})
        if not any(m["club"] == "RMOT" for m in d["matches"]):
            res.append({"test": f"{name} : RMOT jamais pris pour NST", "resultat": "réussi"})
        else:
            res.append({"test": f"{name} : RMOT jamais pris pour NST", "resultat": "ÉCHEC"})
    d = docs.get(PV16)
    if d and d.get("status") == "analysé":
        res.append({"test": "CFO : aucun match U20 dans le PV 16", "resultat": "ÉCHEC" if any(m["club"] == "CFO" and m["categorie"] == "U20" for m in d["matches"]) else "réussi"})
    # détection d'un rectificatif (jeu d'essai)
    base = {"club": "NST", "categorie": "U15", "adversaire": "CRBAET", "adversaire_ar": "x", "domicile": False,
            "date": "2026-12-19", "heure": "12:30", "stade": "Aïn El Turck", "stade_ar": "x"}
    fake = {"a": {"id": "a", "published_at": "2026-12-16T08:00:00", "matches": [base]},
            "b": {"id": "b", "published_at": "2026-12-17T08:00:00", "matches": [{**base, "date": "2026-12-20", "heure": "14:00", "stade": "Tafraoui", "domicile": True}]},
            "c": {"id": "c", "published_at": "2027-04-01T08:00:00", "matches": [{**base, "date": "2027-04-10"}]}}
    st, ev = replay(fake)
    ok = len(st) == 2 and [e["type"] for e in ev] == ["NOUVEAU", "MODIFIÉ", "NOUVEAU"] and set(ev[1]["changements"]) == {"date", "heure", "stade", "lieu"}
    res.append({"test": "rectificatif détecté + match retour distinct (jeu d'essai)", "resultat": "réussi" if ok else "ÉCHEC"})
    return res


# ───────────────────────── Programme principal ─────────────────────────
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", help="analyser un seul fichier .docx et afficher les matchs")
    a = ap.parse_args()
    if a.file:
        ms, w = parse_docx(a.file)
        for m in sorted(ms, key=lambda m: (m["club"], m["categorie"])):
            print(m["club"], m["categorie"], m["date"], m["heure"], m["adversaire"], "Dom" if m["domicile"] else "Ext", m["stade"])
        print(len(ms), "match(s)", w or "")
        return
    docs = load("documents.json", {})
    status = load("status.json", {})
    run = {"site": "?", "found": 0, "downloaded": 0, "analyzed": 0, "ignored": 0, "errors": [], "alerts": []}
    before = len(docs)
    try:
        collect(docs, run)
    except Exception as e:  # filet de sécurité : on n'efface jamais l'existant
        run["errors"].append(f"Erreur inattendue : {e}")
        log(f"ERREUR inattendue : {e}")
    save("documents.json", docs)
    state, events = replay(docs)
    today = now().strftime("%Y-%m-%d")
    for m in state:
        m["statut"] = "À venir" if m["date"] >= today else "Passé"
    state.sort(key=lambda m: (m["date"], m["heure"]))
    save("matches.json", state)
    save("history.json", events)
    stats = {"documents_recenses": len(docs), "documents_telecharges_ce_passage": run["downloaded"],
             "documents_analyses_ce_passage": run["analyzed"], "documents_ignores": sum(d["status"] == "ignoré" for d in docs.values()),
             "documents_en_erreur": sum(d["status"] == "erreur" for d in docs.values()),
             "matchs_extraits": len(state), "matchs_a_venir": sum(m["statut"] == "À venir" for m in state),
             "modifications_detectees": sum(e["type"] == "MODIFIÉ" for e in events), "nouveaux_documents": len(docs) - before}
    save("status.json", {"derniere_verification": now().isoformat(timespec="seconds"), "site": run["site"], "statistiques": stats,
                         "alertes": run["alerts"], "erreurs": run["errors"], "tests": run_tests(docs),
                         "journal": (status.get("journal", []) + JOURNAL)[-300:]})
    log(f"Terminé : {stats}")
    if run["site"] == "INACCESSIBLE":
        sys.exit(0)  # pas d'échec du workflow : on garde simplement les données


if __name__ == "__main__":
    main()
