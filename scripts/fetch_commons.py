#!/usr/bin/env python3
"""Bulk-source openly-licensed images from Wikimedia Commons via its API.

Given a JSON list of {key, query} pairs, searches the File namespace, keeps the
best acceptably-licensed result (CC-BY / CC-BY-SA / CC0 / public domain) of
adequate resolution, downloads it, and records metadata (url, license, author,
description) for attribution + later visual QC.

Usage: python3 fetch_commons.py <requests.json> <out_dir>
  requests.json: [{"key":"iron_def","query":"iron deficiency anemia peripheral blood smear"}, ...]
Writes <out_dir>/<key>.<ext> and <out_dir>/_meta.json
"""
import json, os, re, sys, subprocess, urllib.parse, html

API = "https://commons.wikimedia.org/w/api.php"
UA = "MakassedCPCurriculum/1.0 (educational; contact github omarzbaba)"
OK_LIC = ("cc by", "cc-by", "cc0", "public domain", "pd-", "pdm")
BAD_LIC = ("non-free", "fair use", "cc by-nc", "cc-by-nc", "cc by-nd", "cc-by-nd", "all rights")

def _get(params):
    # sandbox blocks python urllib egress; shell out to curl (which works)
    params = {**params, "format": "json"}
    url = API + "?" + urllib.parse.urlencode(params)
    out = subprocess.run(["curl", "-sL", "-A", UA, url], capture_output=True, timeout=40).stdout
    return json.loads(out.decode())

def _strip(s):
    return html.unescape(re.sub("<[^>]+>", "", s or "")).strip()

def clean_author(a):
    # Commons Artist fields sometimes carry long consent/COI boilerplate — keep just the name
    a = re.split(r'Consent|Reusing images|Author info|Conflicts of interest|See also|https?://', a)[0]
    a = re.sub(r'\s+', ' ', a).strip(' .,;·—-')
    return (a[:55].strip() or "Wikimedia Commons")

def search(query, limit=15):
    """Return candidate file pages with imageinfo + license metadata."""
    try:
        d = _get({
            "action": "query", "generator": "search",
            "gsrsearch": query, "gsrnamespace": 6, "gsrlimit": limit,
            "prop": "imageinfo", "iiprop": "url|extmetadata|size|mime",
        })
    except Exception as e:
        return []
    pages = (d.get("query", {}) or {}).get("pages", {})
    out = []
    for p in pages.values():
        ii = (p.get("imageinfo") or [{}])[0]
        if not ii:
            continue
        em = ii.get("extmetadata", {}) or {}
        lic = (em.get("LicenseShortName", {}) or {}).get("value", "")
        terms = (em.get("UsageTerms", {}) or {}).get("value", "")
        licl = (lic + " " + terms).lower()
        mime = ii.get("mime", "")
        w, h = ii.get("width", 0), ii.get("height", 0)
        out.append({
            "title": p.get("title"),
            "url": ii.get("url"),
            "license": _strip(lic) or "?",
            "author": _strip((em.get("Artist", {}) or {}).get("value", "")),
            "desc": _strip((em.get("ImageDescription", {}) or {}).get("value", ""))[:200],
            "w": w, "h": h, "mime": mime,
            "index": p.get("index", 999),
            "ok_license": any(t in licl for t in OK_LIC) and not any(b in licl for b in BAD_LIC),
        })
    out.sort(key=lambda x: x["index"])
    return out

def pick(cands):
    for c in cands:
        if c["ok_license"] and c["mime"] in ("image/jpeg", "image/png") \
           and c["w"] >= 600 and c["h"] >= 450 and c["w"] <= 6000:
            return c
    return None

def download(url, dest):
    # Wikimedia rate-limits (HTTP 429); curl --retry honors Retry-After and backs off internally
    subprocess.run(["curl", "-sL", "--retry", "6", "--retry-delay", "6", "--retry-all-errors",
                    "--retry-max-time", "150", "-A", UA, "-e", "https://commons.wikimedia.org/",
                    url, "-o", dest], check=False, timeout=200)

if __name__ == "__main__":
    reqs = json.load(open(sys.argv[1]))
    outdir = sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    mpath = os.path.join(outdir, "_meta.json")
    meta = json.load(open(mpath)) if os.path.exists(mpath) else {}   # MERGE, don't clobber
    from PIL import Image
    def valid_image(p):
        try:
            Image.open(p).verify(); return True
        except Exception:
            return False
    for r in reqs:
        key, query = r["key"], r["query"]
        if meta.get(key, {}).get("status") == "ok" and os.path.exists(meta[key].get("file", "")) and valid_image(meta[key]["file"]):
            continue  # already have a good one
        cands = [c for c in search(query) if c["ok_license"] and c["mime"] in ("image/jpeg", "image/png")
                 and c["w"] >= 600 and c["h"] >= 450 and c["w"] <= 6000]
        chosen = None
        for c in cands[:6]:   # try candidates until one downloads as a real image
            ext = ".png" if c["mime"] == "image/png" else ".jpg"
            dest = os.path.join(outdir, key + ext)
            try:
                download(c["url"], dest)
            except Exception:
                continue
            if valid_image(dest):
                chosen = c; break
        if not chosen:
            print(f"  MISS  {key:28} (no downloadable acceptably-licensed image for {query!r})")
            meta[key] = {"status": "miss", "query": query}
            continue
        cred = f"{clean_author(chosen['author'])} · {chosen['license']} · Wikimedia Commons"
        meta[key] = {"status": "ok", "file": dest, "credit": cred, "license": chosen["license"],
                     "author": chosen["author"], "desc": chosen["desc"], "title": chosen["title"],
                     "url": chosen["url"], "w": chosen["w"], "h": chosen["h"], "query": query}
        print(f"  OK    {key:28} {chosen['w']}x{chosen['h']} {chosen['license']:14} {chosen['title'][:45]}")
    json.dump(meta, open(os.path.join(outdir, "_meta.json"), "w"), ensure_ascii=False, indent=1)
    ok = sum(1 for m in meta.values() if m.get("status") == "ok")
    print(f"\nfetched {ok}/{len(reqs)} images -> {outdir}/_meta.json")
