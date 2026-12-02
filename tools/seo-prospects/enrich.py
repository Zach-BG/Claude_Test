"""Enrich audited prospects with digital-presence and business data."""
import sys, re, json, time, datetime, concurrent.futures as cf
from urllib.parse import urljoin, urlparse
import requests, bs4

UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/124 Safari/537.36"}
YEAR = 2026
SOCIAL = {
    "facebook": r"facebook\.com/(?!sharer|share|dialog|plugins|tr\b|tr\?|2008)[A-Za-z0-9._%-]+",
    "instagram": r"instagram\.com/(?!p/|explore|share)[A-Za-z0-9._%-]+",
    "linkedin": r"linkedin\.com/(?:company|in|school)/[A-Za-z0-9._%-]+",
    "youtube": r"youtube\.com/(?:@|channel/|c/|user/)[A-Za-z0-9._%-]+",
    "tiktok": r"tiktok\.com/@[A-Za-z0-9._%-]+",
    "x_twitter": r"(?:twitter|x)\.com/(?!share|intent|home)[A-Za-z0-9_]{2,}",
    "pinterest": r"pinterest\.[a-z]+/(?!pin/create)[A-Za-z0-9_]+",
}
BOOKING = {
    "Doctolib": "doctolib.", "Planity": "planity.", "TheFork": "thefork", "Zenchef": "zenchef", "Calendly": "calendly.",
    "Resalib": "resalib.", "Treatwell": "treatwell.", "Guestonline": "guestonline", "SevenRooms": "sevenrooms",
    "Maiia": "maiia.", "Booksy": "booksy.", "Formitable": "formitable", "Covermanager": "covermanager",
    "Bookingshake": "bookingshake", "Vroomly": "vroomly.", "iDGarages": "idgarages.",
}
REVIEWS = {"Google avis (widget)": ("elfsight", "trustindex", "google-reviews", "googlereviews", "wpgr", "grw", "rplg", "trustmary"),
           "Trustpilot": ("trustpilot",), "Avis Vérifiés": ("avis-verifies", "netreviews"), "Guest Suite": ("guest-suite", "guestsuite"),
           "Custplace": ("custplace",)}
TRACKING = {"Google Analytics": ("gtag(", "google-analytics.com", "googletagmanager.com/gtag"), "GTM": ("googletagmanager.com/gtm",),
            "Meta Pixel": ("fbq(", "connect.facebook.net"), "Matomo": ("matomo", "piwik"), "Hotjar": ("hotjar",)}


def get(url, t=15):
    try:
        t0 = time.time()
        r = requests.get(url, headers=UA, timeout=t, allow_redirects=True)
        return r, time.time() - t0
    except Exception:
        return None, None


def sitemap_count(base, robots_txt):
    cands = re.findall(r"(?im)^sitemap:\s*(\S+)", robots_txt or "") + [base + "/sitemap.xml", base + "/sitemap_index.xml", base + "/wp-sitemap.xml"]
    for u in cands[:4]:
        r, _ = get(u, 10)
        if r is None or r.status_code >= 400 or "<" not in r.text[:100]:
            continue
        locs = re.findall(r"<loc>\s*([^<]+)</loc>", r.text)
        if "sitemapindex" in r.text[:3000]:
            n = 0
            for sub in locs[:8]:
                rr, _ = get(sub.strip(), 10)
                if rr is not None and rr.status_code < 400:
                    n += len(re.findall(r"<loc>", rr.text))
            return n
        if locs:
            return len(locs)
    return None


def enrich(row):
    if "erreur" in row:
        return row
    r, dt = get(row["url"])
    if r is None:
        return row
    html = r.text
    low = html.lower()
    s = bs4.BeautifulSoup(html, "html.parser")
    final = r.url
    base = f"{urlparse(final).scheme}://{urlparse(final).netloc}"
    d = {}
    hrefs = [a["href"] for a in s.find_all("a", href=True)]
    alltext = " ".join(hrefs) + " " + html
    for k, pat in SOCIAL.items():
        m = re.search(pat, alltext, re.I)
        d[k] = ("https://www." + m.group(0)) if m else ""
    d["gmaps"] = bool(re.search(r"google\.[a-z.]+/maps|maps\.google|goo\.gl/maps|maps\.app\.goo\.gl|g\.page/", alltext, re.I))
    d["booking"] = ", ".join(k for k, v in BOOKING.items() if v in low)
    d["reviews"] = ", ".join(k for k, v in REVIEWS.items() if any(x in low for x in v))
    d["tracking"] = ", ".join(k for k, v in TRACKING.items() if any(x in low for x in v))
    d["form"] = bool(s.find("form") and (s.find("textarea") or s.find("input", attrs={"type": "email"})))
    d["click_to_call"] = any(h.startswith("tel:") for h in hrefs)
    d["whatsapp"] = "wa.me/" in low or "api.whatsapp.com" in low
    d["blog"] = bool(re.search(r'href="[^"]*/(blog|actualites?|actus?|news|conseils|articles?)(/|")', html, re.I))
    yrs = [int(y) for y in re.findall(r"(?:©|&copy;|copyright)\s*(?:\d{4}\s*[-–]\s*)?(20\d\d)", html, re.I)]
    d["copyright"] = max(yrs) if yrs else None
    wpv = re.search(r'content="WordPress\s*([\d.]+)', html)
    d["wp_version"] = wpv.group(1) if wpv else ""
    d["hreflang"] = bool(s.find("link", attrs={"hreflang": True}))
    title = (s.title.text if s.title else "")
    d["ville_in_title"] = row["ville"].split("-")[0].lower()[:5] in title.lower() if row["ville"] != "France" else None
    d["localbusiness_schema"] = bool(re.search(r'"@type"\s*:\s*"(LocalBusiness|Restaurant|Attorney|LegalService|Dentist|Physician|MedicalClinic|Plumber|Electrician|RoofingContractor|HomeAndConstructionBusiness|GeneralContractor|AutoRepair|HairSalon|RealEstateAgent|Store|Organization|ProfessionalService|MedicalBusiness|HealthAndBeautyBusiness|LandscapeArchitect|FoodEstablishment)"', html))
    rb, _ = get(base + "/robots.txt", 8)
    d["pages_indexables"] = sitemap_count(base, rb.text if rb is not None and rb.status_code < 400 else "")
    d["nb_images"] = len(s.find_all("img"))
    d["poids_kb"] = round(len(r.content) / 1024)
    row.update(d)
    return row


def company(siren):
    try:
        r = requests.get("https://recherche-entreprises.api.gouv.fr/search", params={"q": siren}, timeout=15)
        if r.status_code == 429:
            return None
        res = r.json().get("results") or []
        if not res:
            return {}
        e = res[0]
        fin = e.get("finances") or {}
        ca = rn = an = None
        if fin:
            an = max(fin)
            ca = fin[an].get("ca")
            rn = fin[an].get("resultat_net")
        return {"naf": e.get("activite_principale"), "categorie": e.get("categorie_entreprise"),
                "ca": ca, "resultat_net": rn, "annee_fin": an, "nb_etab": e.get("nombre_etablissements_ouverts"),
                "nature_juridique": e.get("nature_juridique")}
    except Exception:
        return {}


if __name__ == "__main__":
    rows = []
    for f, vague in ((sys.argv[1], 1), (sys.argv[2], 2)):
        for r in json.load(open(f)):
            r["vague"] = vague
            rows.append(r)
    with cf.ThreadPoolExecutor(12) as ex:
        rows = list(ex.map(enrich, rows))
    for r in rows:
        if r.get("siren"):
            for _ in range(4):
                c = company(r["siren"][0])
                if c is not None:
                    r.update(c)
                    break
                time.sleep(3)
            time.sleep(0.7)
    json.dump(rows, open(sys.argv[3], "w"), ensure_ascii=False, indent=1)
    print(len(rows), "enriched")
