"""Generate and audit Pensoft-formatted References from verified Crossref/doi.org metadata.

Strictly enforces AEM / Pensoft Author Guidelines:
- Surname followed by concatenated initials with no full stops or spaces (e.g. Topping CJ)
- All authors listed in full (no 'et al.' in the reference list)
- Year in parentheses with no following punctuation
- Sentence-case titles preserving proper nouns, chemical symbols, and acronyms
- Full, unabbreviated journal names (not italicised)
- En-dash page ranges and https://doi.org/ links
- Pensoft sort order: alphabetical by first author surname, then author count (1, 2, 3+),
  and chronological within 3+ authors sharing the same first author.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
VERIFIED_PATH = ROOT / "results" / "verified_refs.json"

# Manual curated fixes strictly where Crossref lacked print year / volume / authors
# or for non-DOI primary sources (verified via publisher/EUR-Lex/ISO/Pertanika).
CROSSREF_PATCHES: dict[str, dict] = {
    "brooks2016": {"year": 2016},
    "campbell2020": {"year": 2020},
    "fenn1985": {"volume": "1", "issue": ""},
    "sommer2004": {"volume": "82", "issue": ""},
    "shen2015": {
        "authors": [
            {"family": "Shen", "given": "Ya-Zhen"},
            {"family": "Du", "given": "Chang-Wen"},
            {"family": "Zhou", "given": "Jian-Min"},
            {"family": "Ma", "given": "Fei"},
        ],
        "volume": "31",
        "issue": "2",
        "title": "Modeling nutrient release from swelling polymer-coated urea",
    },
    "chormova2014": {
        "title": "Boron bridging of rhamnogalacturonan-II, monitored by gel electrophoresis, occurs during polysaccharide synthesis and secretion but not post-secretion",
    },
    "breitenbach1988": {
        "title": "Proteus mirabilis urease. Partial purification and inhibition by boric acid and boronic acids",
    },
    "oneill2004": {
        "title": "Rhamnogalacturonan II: structure and function of a borate cross-linked cell wall pectic polysaccharide",
    },
    "vanduin1984": {
        "title": "Studies on borate esters 1: the pH dependence of the stability of esters of boric acid and borate in aqueous medium as studied by 11B NMR",
    },
    "vanduin1985": {
        "title": "Studies on borate esters II: structure and stability of borate esters of polyhydroxycarboxylates and related polyols in aqueous alkaline media as studied by 11B NMR",
    },
    "nielsen1967": {
        "journal": "Journal of Macromolecular Science, Part A",
    },
    "jabri1995": {
        "title": "The crystal structure of urease from Klebsiella aerogenes",
    },
    "xie2026": {
        "title": "Integrating spatial and environmental stressors in a population model of Folsomia candida (Collembola, Isotomidae): a Formal Model within ALMaSS framework",
    },
    "naz2014a": {"year_suffix": "a"},
    "naz2014b": {"year_suffix": "b"},
    "shaviv2003a": {"year_suffix": "a"},
    "shaviv2003b": {"year_suffix": "b"},
}

# Verified non-DOI primary literature, standards, and EU regulations
NON_DOI_REFS: dict[str, dict] = {
    "dobermann2000": {
        "type": "book",
        "authors": [
            {"family": "Dobermann", "given": "Achim"},
            {"family": "Fairhurst", "given": "Thomas"},
        ],
        "year": 2000,
        "title": "Rice: nutrient disorders and nutrient management",
        "publisher": "Potash and Phosphate Institute, Potash and Phosphate Institute of Canada, and International Rice Research Institute, Singapore and Makati City, 191 pp.",
        "url": "",
    },
    "eu2019": {
        "type": "legal",
        "authors": [{"family": "European Parliament and Council", "given": ""}],
        "year": 2019,
        "title": "Regulation (EU) 2019/1009 of the European Parliament and of the Council of 5 June 2019 laying down rules on the making available on the market of EU fertilising products",
        "journal": "Official Journal of the European Union",
        "volume": "L 170",
        "issue": "",
        "page": "1–114",
        "url": "https://eur-lex.europa.eu/eli/reg/2019/1009/oj",
    },
    "eu2024": {
        "type": "legal",
        "authors": [{"family": "European Commission", "given": ""}],
        "year": 2024,
        "title": "Commission Delegated Regulation (EU) 2024/2770 of 15 July 2024 amending Regulation (EU) 2019/1009 of the European Parliament and of the Council as regards the biodegradability criteria for coating agents and water retention polymers",
        "journal": "Official Journal of the European Union",
        "volume": "L 2024/2770",
        "issue": "",
        "page": "1–7",
        "url": "https://eur-lex.europa.eu/eli/reg_del/2024/2770/oj",
    },
    "hussin1995": {
        "type": "journal",
        "authors": [{"family": "Hussin", "given": "Aminuddin"}],
        "year": 1995,
        "title": "Ammonia volatilization loss from surface placed urea-treated POME pellets",
        "journal": "Pertanika Journal of Tropical Agricultural Science",
        "volume": "18",
        "issue": "2",
        "page": "103–107",
        "doi": "",
    },
    "iso2016": {
        "type": "standard",
        "authors": [{"family": "ISO", "given": ""}],
        "year": 2016,
        "title": "ISO 18644:2016 Fertilizers and soil conditioners, controlled-release fertilizer, general requirements",
        "publisher": "International Organization for Standardization, Geneva, 12 pp.",
        "url": "https://www.iso.org/standard/63119.html",
    },
    "khanif1992": {
        "type": "journal",
        "authors": [{"family": "Khanif", "given": "Yusop M."}],
        "year": 1992,
        "title": "Ammonia volatilization from Malaysian soils following application of urea",
        "journal": "Pertanika",
        "volume": "15",
        "issue": "2",
        "page": "115–120",
        "doi": "",
    },
    "lim2026": {
        "type": "book",
        "authors": [
            {"family": "Lim Hong Yan", "given": "Evan"},
            {"family": "Tan", "given": "Yun En"},
        ],
        "year": 2026,
        "title": "A coupled pH, swelling, and diffusion formal model for a hypothesised pectin, rice-husk nanosilica, and borate core–shell urea coating (version 1.0.0)",
        "publisher": "Zenodo.",
        "url": "https://doi.org/10.5281/zenodo.25647933",
    },
    "sriamornsak2003": {
        "type": "journal",
        "authors": [{"family": "Sriamornsak", "given": "Pornsak"}],
        "year": 2003,
        "title": "Chemistry of pectin and its pharmaceutical uses: a review",
        "journal": "Silpakorn University International Journal",
        "volume": "3",
        "issue": "1–2",
        "page": "206–228",
        "doi": "",
    },
}

# Acronyms / proper nouns to keep intact when converting titles to sentence case
KEEP_TOKENS = {
    "pH", "pKa", "NH3", "NH4+", "NPK", "PVA", "CMC", "NBPT", "RHA", "RG-II",
    "ALMaSS", "EU", "ISO", "IRRI", "NMR", "11B", "Ca", "Zn", "Fe", "SiO2",
    "POME", "Malaysian", "Malaysia", "SciPy", "NumPy", "Matplotlib", "Python",
    "Folsomia", "Proteus", "Klebsiella", "Collembola", "Isotomidae", "II", "IX", "2D", "Gouy", "Aspera", "Astra",
}


def format_author_pensoft(author: dict) -> str:
    fam = author.get("family", "").strip()
    giv = author.get("given", "").strip()
    if not fam:
        return author.get("name", "").strip()
    if not giv:
        return fam
    parts = re.split(r"[\s.\-]+", giv)
    initials = "".join(p[0].upper() for p in parts if p and p[0].isalpha())
    return f"{fam} {initials}"


def to_sentence_case(title: str) -> str:
    """Convert journal titles to clean sentence case while protecting technical terms."""
    title = re.sub(r"<[^>]+>", "", title).strip()
    title = re.sub(r"\s+", " ", title)
    words = title.split(" ")
    out = []
    cap_next = True
    for i, w in enumerate(words):
        clean = w.strip(".,:;()[]\"'")
        if clean in KEEP_TOKENS or any(c.isdigit() for c in clean) or (len(clean) >= 2 and clean.isupper()):
            out.append(w)
        elif cap_next:
            out.append(w[0].upper() + w[1:].lower() if len(w) > 1 else w.upper())
        else:
            if "-" in w:
                sub = w.split("-")
                sub_out = [s if s.strip(".,:;()") in KEEP_TOKENS else s.lower() for s in sub]
                out.append("-".join(sub_out))
            else:
                out.append(w.lower())
        cap_next = w.endswith(":") or w.endswith(".") or w.endswith("?")
    res = " ".join(out)
    res = res.replace("formal model", "Formal Model")
    return res


def clean_journal(j: str) -> str:
    j = j.replace("&amp;", "&").strip()
    return j


def format_entry(key: str, rec: dict) -> str:
    formatted_authors = [a for a in (format_author_pensoft(au) for au in rec["authors"]) if a]
    authors_str = ", ".join(formatted_authors)
    yr = f"{rec['year']}{rec.get('year_suffix', '')}"
    title = to_sentence_case(rec["title"]).rstrip(".")

    rtype = rec.get("type", "journal")
    if rtype in ("book", "standard"):
        entry = f"{authors_str} ({yr}) {title}. {rec['publisher']}"
        if rec.get("url"):
            entry += f" {rec['url']}"
        return entry

    journal = clean_journal(rec["journal"])
    vol = str(rec.get("volume", "")).strip()
    issue = str(rec.get("issue", "")).strip().replace("-", "–")
    page = str(rec.get("page", "")).strip().replace("-", "–")

    loc = vol
    if issue:
        loc += f"({issue})"
    if page:
        loc += f": {page}" if loc else page

    entry = f"{authors_str} ({yr}) {title}. {journal} {loc}."
    doi = rec.get("doi", "").strip()
    url = rec.get("url", "").strip()
    if doi:
        entry += f" https://doi.org/{doi}"
    elif url:
        entry += f" {url}"
    return entry


def pensoft_sort_key(item: tuple[str, dict]):
    key, rec = item
    authors = rec["authors"]
    first_fam = authors[0]["family"].lower()
    # Strip prefixes like "van " only for sorting? Pensoft sorts "van Tol" under v; keep literal lower
    n_au = len(authors)
    if n_au == 1:
        tier = 0
        sec = ""
    elif n_au == 2:
        tier = 1
        sec = authors[1]["family"].lower()
    else:
        tier = 2
        sec = ""
    return (first_fam, tier, sec, int(rec["year"]), rec.get("year_suffix", ""), key)


def load_all_references(selected_keys: list[str] | None = None) -> list[tuple[str, str]]:
    with open(VERIFIED_PATH) as f:
        raw = json.load(f)["ok"]

    merged: dict[str, dict] = {}
    for k, v in raw.items():
        rec = dict(v)
        if k in CROSSREF_PATCHES:
            rec.update(CROSSREF_PATCHES[k])
        merged[k] = rec
    for k, v in NON_DOI_REFS.items():
        merged[k] = dict(v)

    if selected_keys is not None:
        merged = {k: merged[k] for k in selected_keys}

    ordered = sorted(merged.items(), key=pensoft_sort_key)
    return [(k, format_entry(k, rec)) for k, rec in ordered]


if __name__ == "__main__":
    refs = load_all_references()
    print(f"Total verified references formatted: {len(refs)}\n")
    for k, txt in refs[:12]:
        print(f"[{k}] {txt}\n")
