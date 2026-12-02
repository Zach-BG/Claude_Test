import sys, re, json, time, concurrent.futures as cf
from urllib.parse import urljoin, urlparse
import requests, bs4

UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/124 Safari/537.36"}
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[a-z]{2,6}")
PHONE_RE = re.compile(r"(?:\+33\s?|0)[1-9](?:[\s.-]?\d{2}){4}")
SIRET_RE = re.compile(r"\b(\d{3}\s?\d{3}\s?\d{3})(?:\s?\d{5})?\b")
BAD_EMAIL = ("example", "sentry", "wixpress", "domain.", "email.com", ".png", ".jpg", ".webp", "votre", "your", "nom@", "exemple")


def get(url, t=15):
    try:
        t0 = time.time()
        r = requests.get(url, headers=UA, timeout=t, allow_redirects=True)
        return r, time.time() - t0
    except Exception as e:
        return None, None


def emails_of(html):
    out = set()
    for e in EMAIL_RE.findall(html):
        el = e.lower().strip(".")
        if not any(b in el for b in BAD_EMAIL):
            out.add(el)
    return out


def phones_of(text):
    out = []
    for p in PHONE_RE.findall(text):
        d = re.sub(r"\D", "", p)
        if d.startswith("33"):
            d = "0" + d[2:]
        if len(d) == 10 and d not in out:
            out.append(d)
    return out


def fmt_phone(d):
    return " ".join(d[i:i + 2] for i in range(0, 10, 2))


def audit(line):
    sector, city, url = line.strip().split("|")
    row = {"secteur": sector, "ville": city, "url": url}
    r, dt = get(url)
    if r is None or r.status_code >= 400:
        row["erreur"] = f"site inaccessible ({r.status_code if r is not None else 'timeout'})"
        return row
    html = r.text
    s = bs4.BeautifulSoup(html, "html.parser")
    final = r.url
    base = f"{urlparse(final).scheme}://{urlparse(final).netloc}"
    issues = []
    score = 100

    def bad(pts, msg):
        nonlocal score
        score -= pts
        issues.append(msg)

    title = (s.title.text.strip() if s.title else "")
    md = s.find("meta", attrs={"name": re.compile("^description$", re.I)})
    mdesc = md.get("content", "").strip() if md else ""
    h1 = [h.get_text(" ", strip=True) for h in s.find_all("h1")]
    row["nom_site"] = title[:80]
    if not final.startswith("https"):
        bad(15, "Pas de HTTPS")
    if not title:
        bad(12, "Balise title absente")
    elif len(title) < 25:
        bad(6, f"Title trop court ({len(title)} car.)")
    elif len(title) > 65:
        bad(4, f"Title trop long ({len(title)} car.)")
    if not mdesc:
        bad(10, "Meta description absente")
    elif len(mdesc) < 70 or len(mdesc) > 165:
        bad(4, f"Meta description mal calibrée ({len(mdesc)} car.)")
    if len(h1) == 0:
        bad(10, "Aucun H1")
    elif len(h1) > 1:
        bad(4, f"{len(h1)} balises H1")
    if not s.find("meta", attrs={"name": "viewport"}):
        bad(12, "Pas responsive (viewport absent)")
    robots = s.find("meta", attrs={"name": re.compile("^robots$", re.I)})
    if robots and "noindex" in robots.get("content", "").lower():
        bad(25, "Page d'accueil en NOINDEX")
    if not s.find("link", rel=lambda v: v and "canonical" in v):
        bad(3, "Canonical absente")
    if "ld+json" not in html:
        bad(6, "Pas de données structurées (Schema.org)")
    if not s.find("meta", attrs={"property": "og:title"}):
        bad(2, "Open Graph absent")
    imgs = s.find_all("img")
    noalt = [i for i in imgs if not (i.get("alt") or "").strip()]
    if imgs and len(noalt) / len(imgs) > 0.3:
        bad(5, f"{len(noalt)}/{len(imgs)} images sans alt")
    for t in s(["script", "style", "noscript"]):
        t.decompose()
    words = len(s.get_text(" ", strip=True).split())
    if words < 300:
        bad(8, f"Contenu faible ({words} mots)")
    size_kb = len(r.content) / 1024
    if dt and dt > 2.5:
        bad(6, f"Réponse lente ({dt:.1f}s)")
    rb, _ = get(base + "/robots.txt", 8)
    if rb is None or rb.status_code >= 400 or "<html" in rb.text[:200].lower():
        bad(3, "robots.txt absent")
    sm_ok = False
    for p in ("/sitemap.xml", "/sitemap_index.xml", "/wp-sitemap.xml"):
        sm, _ = get(base + p, 8)
        if sm is not None and sm.status_code < 400 and "<" in sm.text[:50] and ("urlset" in sm.text[:2000] or "sitemapindex" in sm.text[:2000]):
            sm_ok = True
            break
    if not sm_ok and rb is not None and "sitemap" in rb.text.lower():
        sm_ok = True
    if not sm_ok:
        bad(5, "Sitemap XML absent")
    gen = re.search(r'<meta[^>]+name="generator"[^>]+content="([^"]+)"', html, re.I)
    cms = gen.group(1)[:30] if gen else ("WordPress" if "wp-content" in html else "Wix" if "wix" in html.lower() else "Shopify" if "shopify" in html.lower() else "")

    # contacts
    emails, phones, linkedin, sirens = set(), [], set(), set()
    soup_full = bs4.BeautifulSoup(html, "html.parser")
    pages = [soup_full]
    links = soup_full.find_all("a", href=True)
    cand = []
    for a in links:
        h = a["href"]; txt = (a.get_text() or "").lower(); hl = h.lower()
        if any(k in hl or k in txt for k in ("mention", "legal", "contact", "cgv", "a-propos", "qui-sommes")):
            u = urljoin(final, h)
            if urlparse(u).netloc == urlparse(final).netloc and u not in cand:
                cand.append(u)
    for u in cand[:4]:
        rr, _ = get(u, 10)
        if rr is not None and rr.status_code < 400:
            pages.append(bs4.BeautifulSoup(rr.text, "html.parser"))
    for p in pages:
        raw = str(p)
        emails |= emails_of(raw)
        for a in p.find_all("a", href=True):
            h = a["href"]
            if "linkedin.com/" in h and "share" not in h:
                linkedin.add(h.split("?")[0])
            if h.startswith("tel:"):
                for ph in phones_of(h[4:]):
                    if ph not in phones:
                        phones.append(ph)
        txt = p.get_text(" ", strip=True)
        for ph in phones_of(txt):
            if ph not in phones:
                phones.append(ph)
        for m in re.finditer(r"(?:SIRE[NT]|RCS)[^0-9]{0,40}(\d{3}\s?\d{3}\s?\d{3})", txt, re.I):
            sirens.add(re.sub(r"\D", "", m.group(1)))
    dom = urlparse(final).netloc.replace("www.", "")
    emails = sorted(emails, key=lambda e: (dom.split(".")[0] not in e, len(e)))
    row.update({
        "score_seo": max(score, 0), "problemes": issues, "cms": cms, "mots": words,
        "temps_s": round(dt or 0, 2), "poids_kb": round(size_kb),
        "emails": emails[:3], "telephones": [fmt_phone(p) for p in phones[:2]],
        "linkedin": sorted(linkedin)[:2], "siren": sorted(sirens)[:1],
    })
    return row


def dirigeant(siren):
    try:
        r = requests.get("https://recherche-entreprises.api.gouv.fr/search", params={"q": siren}, timeout=15)
        res = r.json()["results"]
        if not res:
            return {}
        e = res[0]
        dirs = []
        for d in e.get("dirigeants", [])[:2]:
            if d.get("type_dirigeant") == "personne physique":
                dirs.append(f"{(d.get('prenoms') or '').split(' ')[0].title()} {(d.get('nom') or '').title()} ({d.get('qualite') or ''})".strip())
            else:
                dirs.append(d.get("denomination", ""))
        return {"raison_sociale": e.get("nom_complet"), "dirigeants": dirs,
                "effectif": e.get("tranche_effectif_salarie"), "creation": e.get("date_creation")}
    except Exception:
        return {}


if __name__ == "__main__":
    lines = [l for l in open(sys.argv[1]) if l.strip()]
    with cf.ThreadPoolExecutor(12) as ex:
        rows = list(ex.map(audit, lines))
    for row in rows:
        if row.get("siren"):
            row.update(dirigeant(row["siren"][0]))
            time.sleep(0.15)
    json.dump(rows, open(sys.argv[2], "w"), ensure_ascii=False, indent=1)
    print(len(rows), "done;", sum(1 for r in rows if "erreur" in r), "errors")
