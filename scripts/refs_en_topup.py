# -*- coding: utf-8 -*-
"""英文文献补足到 69 条：在既有 65 条核验库上，用 Crossref 增补高质量期刊论文。"""
import json
import os
import re
import time
import urllib.parse
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
REFS = os.path.join(ROOT, "refs")

GOOD = [
    "engineering structures", "journal of constructional steel research",
    "thin-walled structures", "composite structures",
    "construction and building materials", "cement and concrete composites",
    "journal of building engineering", "structures", "steel and composite structures",
    "aci structural journal", "journal of structural engineering",
    "automation in construction", "structural concrete",
    "case studies in construction materials", "developments in the built environment",
    "journal of composites for construction", "composites part b",
    "materials and structures", "magazine of concrete research",
]
BAD = ["buildings", "materials", "applied sciences", "scientific reports", "symmetry",
       "sustainability", " polymers", "metals", "crystals"]

ADD_QUERIES = [
    ("CFRP confined concrete-filled double skin steel tube axial compression", "T3"),
    ("aluminum alloy tube confined concrete bond slip", "T1"),
    ("lightweight ultra-high performance concrete axial compression", "T4"),
    ("NSGA-II surrogate model structural member optimization", "T6"),
    ("embodied carbon structural column optimization", "T7"),
    ("concrete filled double skin tube stub column parametric study", "T2"),
]


def crossref(url):
    for _ in range(3):
        try:
            return json.load(urllib.request.urlopen(url, timeout=25))
        except Exception:
            time.sleep(2)
    return None


def main():
    base = json.load(open(os.path.join(REFS, "refs_verified.json"), encoding="utf-8"))
    lib = []
    seen = set()
    for x in base:
        if x.get("type") != "journal-article" and x.get("type") != "J":
            continue
        doi = (x.get("doi") or "").lower()
        if not doi or doi in seen:
            continue
        seen.add(doi)
        lib.append(x)
    print("既有英文期刊:", len(lib))

    for q, topic in ADD_QUERIES:
        if len(lib) >= 69:
            break
        url = ("https://api.crossref.org/works?" + urllib.parse.urlencode(
            {"query.bibliographic": q, "rows": 15,
             "select": "DOI,title,author,container-title,issued,volume,issue,page,type"}))
        d = crossref(url)
        if not d:
            continue
        for it in d["message"]["items"]:
            if len(lib) >= 69:
                break
            ct = (it.get("container-title") or [""])[0].lower()
            if not any(g in ct for g in GOOD) or any(b in ct for b in BAD):
                continue
            if it.get("type") != "journal-article":
                continue
            doi = it["DOI"].lower()
            if doi in seen:
                continue
            seen.add(doi)
            au = []
            for a in it.get("author", [])[:6]:
                fam = a.get("family", "")
                giv = a.get("given", "")
                ini = " ".join(p[0] for p in re.split(r"[\s\-]+", giv) if p)
                au.append(("%s %s" % (fam, ini)).strip())
            yr = (it.get("issued", {}).get("date-parts") or [[0]])[0][0]
            lib.append({
                "title": (it.get("title") or [""])[0],
                "authors": au,
                "journal": (it.get("container-title") or [""])[0],
                "year": str(yr),
                "volume": it.get("volume", ""),
                "issue": it.get("issue", ""),
                "pages": it.get("page", ""),
                "doi": it["DOI"],
                "tier": "A",
                "topic": topic,
                "verified": True,
            })
            print("  +", lib[-1]["journal"][:38], "|", lib[-1]["year"], "|",
                  lib[-1]["title"][:50])

    json.dump(lib, open(os.path.join(REFS, "refs_en.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    print("英文库:", len(lib))


if __name__ == "__main__":
    main()
