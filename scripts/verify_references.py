import json
import urllib.request
import urllib.parse
import time
import html

DOIS = {
    "topping2022": "10.3897/fmj.3.91024",
    "topping2015": "10.1086/683181",
    "cilliers2005": "10.1177/0263276405058052",
    "xie2026": "10.3897/aem.8.184962",
    "mendes2026": "10.1021/acsomega.5c12753",
    "vanduin1984": "10.1016/S0040-4020(01)91300-6",
    "vanduin1985": "10.1016/S0040-4020(01)96693-1",
    "springsteen2002": "10.1016/S0040-4020(02)00489-1",
    "yan2004": "10.1016/j.tet.2004.08.051",
    "peters2014": "10.1016/j.ccr.2014.01.016",
    "brooks2016": "10.1021/acs.chemrev.5b00300",
    "oneill2004": "10.1146/annurev.arplant.55.031903.141750",
    "chormova2014": "10.1111/tpj.12403",
    "benini2004": "10.1021/ja049618p",
    "breitenbach1988": "10.1042/bj2500917",
    "thakur1997": "10.1080/10408399709527767",
    "sarkar2019": "10.1080/25740881.2019.1587772",
    "naz2014a": "10.1080/03602559.2014.919657",
    "naz2014b": "10.1007/s11998-014-9590-y",
    "wang2026": "10.1021/acsami.6c12450",
    "nichakornpong2023": "10.4028/p-grq6w4",
    "phoothong2019": "10.1088/1757-899X/600/1/012013",
    "lakshani2023": "10.1021/acsagscitech.3c00152",
    "ritger1987": "10.1016/0168-3659(87)90034-4",
    "mcquillan2025": "10.1021/acssuschemeng.5c01566",
    "shaviv2003a": "10.1021/es011462v",
    "shaviv2003b": "10.1021/es0205277",
    "irfan2018": "10.1016/j.jconrel.2017.12.017",
    "basu2010": "10.1016/j.simpat.2010.01.018",
    "wang2022": "10.1016/j.eti.2021.102256",
    "shen2015": "10.13031/aea.31.10733",
    "richbourg2020": "10.1016/j.progpolymsci.2020.101243",
    "brannonpeppas1991": "10.1016/0009-2509(91)80177-Z",
    "lustig1988": "10.1002/app.1988.070360401",
    "amsden1998": "10.1021/ma980765f",
    "axpe2019": "10.1021/acs.macromol.9b00753",
    "maireduposet2019": "10.1021/acs.biomac.9b00726",
    "campbell2020": "10.1021/acsbiomaterials.9b01520",
    "nielsen1967": "10.1080/10601326708053745",
    "adam2012": "10.1016/j.cattod.2012.04.056",
    "ketnawa2012": "10.1016/j.fbp.2011.12.006",
    "fenn1973": "10.2136/sssaj1973.03615995003700060020x",
    "fenn1985": "10.1007/978-1-4612-5046-3_4",
    "sommer2004": "10.1016/S0065-2113(03)82008-4",
    "choudhury2005": "10.1081/CSS-200059104",
    "gaudin2019": "10.4314/ijbcs.v13i4.42",
    "silva2017": "10.2134/agronj2016.04.0200",
    "emerson1975": "10.1139/f75-274",
    "millero1979": "10.1016/0016-7037(79)90184-4",
    "dickson1990": "10.1016/0198-0149(90)90004-F",
    "gosting1952": "10.1021/ja01128a060",
    "longsworth1954": "10.1021/j150519a017",
    "lee1972": "10.1021/je60054a021",
    "saltelli2010": "10.1016/j.cpc.2009.09.018",
    "jansen1999": "10.1016/S0010-4655(98)00154-4",
    "virtanen2020": "10.1038/s41592-019-0686-2",
    "harris2020": "10.1038/s41586-020-2649-2",
    "hunter2007": "10.1109/MCSE.2007.55",
}

def fetch_crossref(doi):
    url = f"https://api.crossref.org/works/{urllib.parse.quote(doi)}?mailto=researcher@university.edu"
    req = urllib.request.Request(url, headers={"User-Agent": "AEMFormalModel/1.0 (mailto:researcher@university.edu)"})
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=12) as resp:
                return json.load(resp)["message"]
        except urllib.error.HTTPError as e:
            if e.code == 429:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise
    raise RuntimeError("Rate limited after retries")

def fetch_doi_org(doi):
    url = f"https://doi.org/{urllib.parse.quote(doi)}"
    req = urllib.request.Request(url, headers={"Accept": "application/vnd.citationstyles.csl+json", "User-Agent": "AEMFormalModel/1.0"})
    with urllib.request.urlopen(req, timeout=15) as resp:
        return json.load(resp)

results = {}
errors = {}
for key, doi in DOIS.items():
    data = None
    src = None
    try:
        data = fetch_doi_org(doi)
        src = "doi.org"
    except Exception as e1:
        try:
            data = fetch_crossref(doi)
            src = "crossref"
        except Exception as e2:
            errors[key] = f"{doi}: doi.org={e1}; cr={e2}"
            print(f"FAIL {key:18s} | {doi} | {e2}")
            continue

    authors = []
    for a in data.get("author", []):
        fam = html.unescape(a.get("family", "")).strip()
        giv = html.unescape(a.get("given", "")).strip()
        authors.append({"family": fam, "given": giv})

    year = None
    for field in ("issued", "published-print", "published-online"):
        if field in data and "date-parts" in data[field] and data[field]["date-parts"][0]:
            year = data[field]["date-parts"][0][0]
            break

    title = data.get("title", "")
    if isinstance(title, list):
        title = title[0] if title else ""
    journal = data.get("container-title", "")
    if isinstance(journal, list):
        journal = journal[0] if journal else ""

    results[key] = {
        "doi": doi,
        "source": src,
        "authors": authors,
        "year": year,
        "title": html.unescape(title),
        "journal": html.unescape(journal),
        "volume": str(data.get("volume", "")),
        "issue": str(data.get("issue", "")),
        "page": str(data.get("page", "") or data.get("article-number", "")),
    }
    print(f"OK   {key:18s} | {year} | {results[key]['journal'][:34]:34s} | {results[key]['volume']}({results[key]['issue']}):{results[key]['page']} | {results[key]['title'][:42]}")
    time.sleep(0.15)

with open("/home/evanlim/.gemini/antigravity/scratch/pectin-borate-crf-formal-model/results/verified_refs.json", "w") as f:
    json.dump({"ok": results, "errors": errors}, f, indent=2)
print(f"\nVerified: {len(results)} / {len(DOIS)}, Errors: {len(errors)}")
