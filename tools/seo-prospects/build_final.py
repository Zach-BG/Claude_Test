import json, sys, datetime, re
from urllib.parse import urlparse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

rows = [r for r in json.load(open(sys.argv[1])) if "erreur" not in r and (r.get("telephones") or r.get("emails"))]
OUT = sys.argv[2]
YEAR = 2026
FONT = "Arial"
EFF = {"NN": "", "00": "0", "01": "1-2", "02": "3-5", "03": "6-9", "11": "10-19", "12": "20-49", "21": "50-99", "22": "100-199", "31": "200-249", "32": "250-499"}
EFF_MIN = {"01": 1, "02": 3, "03": 6, "11": 10, "12": 20, "21": 50, "22": 100, "31": 200, "32": 250}
B2C_SOCIAL = {"Restaurant", "Coiffure", "Clinique", "Santé", "E-commerce", "Paysagiste", "Immobilier"}
BOOKING_SECT = {"Restaurant", "Coiffure", "Clinique", "Santé", "Garage"}
LINKEDIN_SECT = {"Avocat", "Immobilier", "Clinique"}
METIER = {"BTP": "artisan du bâtiment", "Avocat": "avocat", "Restaurant": "restaurant", "E-commerce": "boutique en ligne",
          "Clinique": "cabinet / clinique", "Santé": "ostéopathe", "Garage": "garage", "Immobilier": "agence immobilière",
          "Coiffure": "salon de coiffure", "Paysagiste": "paysagiste"}
OBJ = {
    "BTP": ("« J'ai déjà assez de boulot »", "Le SEO sert à choisir vos chantiers (les plus rentables) et à lisser les mois creux, pas à en faire plus."),
    "Avocat": ("« La déontologie limite la pub »", "Le SEO repose sur du contenu informatif, autorisé par le RIN (art. 10) : aucune sollicitation personnalisée."),
    "Restaurant": ("« On est déjà sur TheFork / Google »", "Chaque réservation directe évite 2 à 4 € de commission par couvert ; le site doit capter la demande « restaurant + quartier »."),
    "E-commerce": ("« On fait déjà de la pub (Ads/Meta) »", "Le SEO baisse le coût d'acquisition : le trafic organique ne s'arrête pas quand le budget pub s'arrête."),
    "Clinique": ("« Le code de déontologie interdit la publicité »", "L'information médicale loyale est autorisée depuis 2020 (décret 2020-1662) : contenus actes/tarifs + fiche Google."),
    "Santé": ("« Doctolib me suffit »", "Doctolib prend le patient qui vous cherche déjà ; le SEO capte ceux qui cherchent « ostéopathe + quartier + douleur »."),
    "Garage": ("« Mon réseau / enseigne s'en occupe »", "Le réseau pousse la marque, pas votre atelier : la recherche « garage + ville » se joue sur votre fiche et votre site."),
    "Immobilier": ("« Les portails (SeLoger, LBC) suffisent »", "Les portails apportent des acheteurs ; le SEO local apporte des mandats vendeurs, qui font votre CA."),
    "Coiffure": ("« Planity me remplit déjà »", "Planity capte vos clientes existantes ; le SEO + Instagram amènent les nouvelles, sans commission."),
    "Paysagiste": ("« Je marche au bouche-à-oreille »", "Le bouche-à-oreille se vérifie sur Google : sans avis ni réalisations visibles, le prospect appelle le concurrent."),
}


def yn(b):
    return "Oui" if b else "Non"


def opportunity(r):
    sec = r["secteur"]
    pts, why = 0, []
    gap = min(35, round((100 - r["score_seo"]) * 1.2))
    pts += gap
    if not r.get("facebook") and sec in B2C_SOCIAL | {"BTP", "Garage"}: pts += 4
    if not r.get("instagram") and sec in B2C_SOCIAL: pts += 5
    if not r.get("linkedin") and sec in LINKEDIN_SECT: pts += 3
    if not r.get("reviews"): pts += 5
    if not r.get("booking") and sec in BOOKING_SECT: pts += 5
    if not r.get("tracking"): pts += 6
    if not r.get("blog"): pts += 4
    if r.get("copyright") and r["copyright"] <= YEAR - 3: pts += 6
    if not r.get("localbusiness_schema"): pts += 4
    if r.get("ville_in_title") is False: pts += 5
    pi = r.get("pages_indexables")
    if pi is not None and pi < 15: pts += 5
    if r.get("telephones"): pts += 4
    if r.get("emails"): pts += 2
    if r.get("dirigeants"): pts += 3
    ca, eff = r.get("ca"), EFF_MIN.get(r.get("effectif") or "", 0)
    if ca:
        pts += 8 if ca >= 1_000_000 else 6 if ca >= 300_000 else 2
    elif eff >= 10:
        pts += 6
    elif eff >= 3:
        pts += 4
    else:
        pts += 3
    return min(pts, 100)


def absent(r):
    sec = r["secteur"]
    nets = [("Facebook", "facebook"), ("Instagram", "instagram"), ("LinkedIn", "linkedin"), ("YouTube", "youtube"), ("TikTok", "tiktok")]
    return ", ".join(n for n, k in nets if not r.get(k))


def talking_points(r):
    sec, ville = r["secteur"], r["ville"]
    pts = []
    iss = " ".join(r["problemes"])
    lieu = f" à {ville}" if ville != "France" else ""
    pts.append(f"Vous ressortez déjà sur Google pour « {METIER.get(sec, sec)}{lieu} » : le canal marche, il reste des points faciles à corriger pour passer devant.")
    if "HTTPS" in iss:
        pts.append("Votre site s'affiche « Non sécurisé » dans Chrome (pas de HTTPS) : une partie des visiteurs repart immédiatement.")
    if "NOINDEX" in iss:
        pts.append("Votre page d'accueil demande à Google de ne PAS l'indexer (noindex) : correctif urgent, 10 minutes.")
    if "viewport" in iss:
        pts.append("Le site n'est pas adapté au mobile, alors que la majorité des recherches locales se font sur téléphone.")
    if "Aucun H1" in iss:
        pts.append("Votre page d'accueil n'a pas de titre principal (H1) : Google ne sait pas clairement ce que vous faites.")
    if r.get("ville_in_title") is False:
        pts.append(f"La ville ({ville}) n'apparaît pas dans le titre de votre page : vous perdez des recherches locales.")
    if not r.get("tracking"):
        pts.append("Aucun outil de mesure (Analytics) : vous ne savez pas combien de clients le site vous amène chaque mois.")
    if r.get("copyright") and r["copyright"] <= YEAR - 3:
        pts.append(f"Le pied de page affiche © {r['copyright']} : le site paraît à l'abandon aux yeux des visiteurs.")
    pi = r.get("pages_indexables")
    if pi is not None and pi < 15:
        pts.append(f"Seulement {pi} pages indexables : impossible de se positionner sur chaque service et chaque commune.")
    if not r.get("reviews"):
        pts.append("Aucun avis client affiché sur le site, alors que c'est le 1er critère de choix.")
    if not r.get("booking") and sec in BOOKING_SECT:
        pts.append("Pas de prise de rendez-vous / réservation en ligne directement sur le site.")
    if not r.get("instagram") and sec in B2C_SOCIAL:
        pts.append("Pas d'Instagram relié au site, alors que c'est la vitrine n°1 de votre secteur.")
    if not r.get("facebook") and not r.get("instagram"):
        pts.append("Aucun réseau social relié au site.")
    if not r.get("blog") and sec in ("Avocat", "Clinique", "Santé", "E-commerce", "BTP"):
        pts.append("Pas de blog / conseils : aucun contenu pour capter les recherches de type question (« combien coûte… »).")
    if "Schema" in iss:
        pts.append("Pas de données structurées : pas d'étoiles, horaires ni infos enrichies dans les résultats Google.")
    return pts[:4]


def offer(r):
    sec, iss = r["secteur"], " ".join(r["problemes"])
    o = []
    if "HTTPS" in iss or "viewport" in iss or (r.get("copyright") and r["copyright"] <= YEAR - 4):
        o.append("Refonte / mise aux normes du site")
    o.append("SEO local (pages services × villes + fiche Google)")
    if not r.get("tracking"):
        o.append("Tracking + reporting mensuel")
    if not r.get("reviews"):
        o.append("Collecte d'avis Google")
    if (not r.get("instagram") and sec in B2C_SOCIAL) or (not r.get("facebook") and not r.get("instagram")):
        o.append("Pack réseaux sociaux")
    if not r.get("blog") and sec in ("Avocat", "Clinique", "Santé", "E-commerce"):
        o.append("Contenu / blog SEO")
    return " + ".join(o[:3])


def diagnostic(r):
    s = r["score_seo"]
    lvl = "fragile" if s < 75 else "perfectible" if s < 88 else "correcte"
    gaps = []
    if not r.get("tracking"): gaps.append("aucune mesure")
    if not r.get("facebook") and not r.get("instagram"): gaps.append("absent des réseaux")
    elif not r.get("instagram") and r["secteur"] in B2C_SOCIAL: gaps.append("pas d'Instagram")
    if not r.get("reviews"): gaps.append("pas d'avis affichés")
    if r.get("copyright") and r["copyright"] <= YEAR - 3: gaps.append("site daté")
    return f"Base SEO {lvl} ({s}/100)" + (" ; " + ", ".join(gaps[:3]) if gaps else "")


def nom(r):
    dom = urlparse(r["url"]).netloc.replace("www.", "").split(".")[0]
    brand = dom.replace("-", " ").title()
    rs = (r.get("raison_sociale") or "").split("(")[0].strip()
    dirs = " ".join(r.get("dirigeants") or []).upper()
    if rs and not (rs.upper() in dirs or any(w in dirs for w in rs.upper().split()[-1:])) and len(rs) <= 35:
        return rs.title().replace("Sarl", "SARL").replace("Sas ", "SAS ").replace("Eurl", "EURL").replace("Selarl", "SELARL")
    t = r.get("nom_site") or ""
    t = re.split(r"\s+[-|–—:·,]\s*|\s*\|\s*", t)[0].strip()
    if len(t) < 3 or len(t) > 32 or t.lower() in ("accueil", "home", "bienvenue") or t.lower().startswith(("ostéopathe", "cabinet dentaire à", "électricien", "avocat à", "plombier", "artisan ")):
        return brand
    return t


# ---------------- build data rows ----------------
for r in rows:
    r["_opp"] = opportunity(r)
rows.sort(key=lambda r: -r["_opp"])

wb = Workbook()
NAVY, GREY = "1F3864", "F2F2F2"
GROUPS = [("IDENTITÉ", "1F3864"), ("CONTACT", "2E75B6"), ("ENTREPRISE", "548235"), ("PRÉSENCE DIGITALE", "BF8F00"),
          ("SITE & SEO", "C55A11"), ("ARGUMENTAIRE", "7030A0"), ("SUIVI (à remplir)", "404040")]
COLS = [  # (group idx, header, width, key)
    (0, "ID", 6), (0, "Note", 6), (0, "Score opportunité /100", 11), (0, "Vague", 6), (0, "Secteur", 11), (0, "Ville", 12), (0, "Entreprise", 28),
    (1, "Dirigeant(s)", 26), (1, "Téléphone", 15), (1, "Tél. 2", 15), (1, "Email", 30), (1, "Site web", 30),
    (2, "Raison sociale", 26), (2, "SIREN", 11), (2, "Catégorie", 9), (2, "Création", 11), (2, "Ancienneté (ans)", 9), (2, "Effectif", 9), (2, "CA (€)", 13), (2, "Résultat net (€)", 13), (2, "Année comptes", 8),
    (3, "Facebook", 9), (3, "Instagram", 9), (3, "LinkedIn", 9), (3, "YouTube", 8), (3, "TikTok", 8), (3, "Réseaux absents", 24), (3, "Lien Google Maps", 9), (3, "Avis clients affichés", 14), (3, "Réservation / RDV en ligne", 13), (3, "Formulaire contact", 10), (3, "Click-to-call", 9), (3, "Blog / conseils", 9), (3, "Outil de mesure", 16),
    (4, "Score SEO /100", 9), (4, "Nb problèmes SEO", 9), (4, "HTTPS", 7), (4, "Mobile", 7), (4, "CMS", 13), (4, "© année", 8), (4, "Pages indexables", 10), (4, "Mots accueil", 9), (4, "Temps réponse (s)", 9), (4, "Ville dans le title", 9), (4, "Schema local", 9),
    (5, "Diagnostic", 38), (5, "Points à dire au téléphone", 70), (5, "Offre recommandée", 38), (5, "Objection probable", 28), (5, "Réponse à l'objection", 50),
    (6, "Statut", 14), (6, "Date dernier contact", 12), (6, "Prochaine relance", 12), (6, "Notes d'appel", 40),
]
ws = wb.active
ws.title = "Prospects"
# group header row
c0 = 1
for gi, (gname, color) in enumerate(GROUPS):
    span = [i for i, c in enumerate(COLS, 1) if c[0] == gi]
    ws.merge_cells(start_row=1, start_column=span[0], end_row=1, end_column=span[-1])
    cell = ws.cell(1, span[0], gname)
    cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    for ci in span:
        ws.cell(1, ci).fill = PatternFill("solid", fgColor=color)
        h = ws.cell(2, ci, COLS[ci - 1][1])
        h.font = Font(name=FONT, bold=True, color="FFFFFF", size=9)
        h.fill = PatternFill("solid", fgColor=color)
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[L(ci)].width = COLS[ci - 1][2]
idx = {c[1]: i for i, c in enumerate(COLS, 1)}
ws.row_dimensions[1].height = 18
ws.row_dimensions[2].height = 42

thin = Side(style="thin", color="D9D9D9")
for n, r in enumerate(rows, 1):
    i = n + 2
    tel = r.get("telephones") or []
    created = None
    if r.get("creation"):
        try:
            created = datetime.date.fromisoformat(r["creation"])
        except Exception:
            pass
    obj = OBJ.get(r["secteur"], ("", ""))
    vals = {
        "ID": f"P{n:03d}", "Score opportunité /100": r["_opp"], "Vague": r["vague"], "Secteur": r["secteur"], "Ville": r["ville"], "Entreprise": nom(r),
        "Dirigeant(s)": ", ".join(d for d in (r.get("dirigeants") or []) if d and not re.search(r"COMPTAB|COMMISSAR|AUDIT|EXPERTISE", d, re.I)), "Téléphone": tel[0] if tel else "", "Tél. 2": tel[1] if len(tel) > 1 else "",
        "Email": (r.get("emails") or [""])[0], "Site web": r["url"],
        "Raison sociale": r.get("raison_sociale") or "", "SIREN": (r.get("siren") or [""])[0], "Catégorie": r.get("categorie") or "",
        "Création": created, "Effectif": EFF.get(r.get("effectif") or "", r.get("effectif") or ""),
        "CA (€)": r.get("ca"), "Résultat net (€)": r.get("resultat_net"), "Année comptes": r.get("annee_fin") or "",
        "Facebook": yn(r.get("facebook")), "Instagram": yn(r.get("instagram")), "LinkedIn": yn(r.get("linkedin")), "YouTube": yn(r.get("youtube")), "TikTok": yn(r.get("tiktok")),
        "Réseaux absents": absent(r), "Lien Google Maps": yn(r.get("gmaps")), "Avis clients affichés": r.get("reviews") or "Non",
        "Réservation / RDV en ligne": r.get("booking") or "Non", "Formulaire contact": yn(r.get("form")), "Click-to-call": yn(r.get("click_to_call")),
        "Blog / conseils": yn(r.get("blog")), "Outil de mesure": r.get("tracking") or "Non",
        "Score SEO /100": r["score_seo"], "Nb problèmes SEO": len(r["problemes"]),
        "HTTPS": yn(r["url"].startswith("https") and not any("HTTPS" in p for p in r["problemes"])),
        "Mobile": yn(not any("viewport" in p for p in r["problemes"])), "CMS": (r.get("cms") or "") + (f" {r['wp_version']}" if r.get("wp_version") and r.get("cms") == "WordPress" else ""),
        "© année": r.get("copyright") or "", "Pages indexables": r.get("pages_indexables") if r.get("pages_indexables") is not None else "",
        "Mots accueil": r.get("mots"), "Temps réponse (s)": r.get("temps_s"),
        "Ville dans le title": "" if r.get("ville_in_title") is None else yn(r["ville_in_title"]), "Schema local": yn(r.get("localbusiness_schema")),
        "Diagnostic": diagnostic(r), "Points à dire au téléphone": "\n".join("• " + p for p in talking_points(r)),
        "Offre recommandée": offer(r), "Objection probable": obj[0], "Réponse à l'objection": obj[1],
        "Statut": "À appeler",
    }
    for h, v in vals.items():
        ws.cell(i, idx[h], v)
    ws.cell(i, idx["Note"], f'=IF({L(idx["Score opportunité /100"])}{i}>=60,"A",IF({L(idx["Score opportunité /100"])}{i}>=45,"B","C"))')
    ws.cell(i, idx["Ancienneté (ans)"], f'=IF({L(idx["Création"])}{i}="","",YEAR(TODAY())-YEAR({L(idx["Création"])}{i}))')
    for ci in range(1, len(COLS) + 1):
        c = ws.cell(i, ci)
        c.font = Font(name=FONT, size=9)
        c.alignment = Alignment(vertical="top", wrap_text=COLS[ci - 1][2] >= 24)
        c.border = Border(bottom=thin)
    for h in ("Site web", "Email"):
        c = ws.cell(i, idx[h])
        if c.value:
            c.hyperlink = c.value if h == "Site web" else f"mailto:{c.value}"
            c.font = Font(name=FONT, size=9, color="0563C1", underline="single")
    ws.cell(i, idx["Création"]).number_format = "dd/mm/yyyy"
    for h in ("CA (€)", "Résultat net (€)"):
        ws.cell(i, idx[h]).number_format = '#,##0 €;[Red]-#,##0 €;"-"'
    ws.cell(i, idx["Entreprise"]).font = Font(name=FONT, size=9, bold=True)
    ws.row_dimensions[i].height = 78
    for h in ("Statut", "Date dernier contact", "Prochaine relance", "Notes d'appel"):
        ws.cell(i, idx[h]).fill = PatternFill("solid", fgColor="FFF2CC")
    for h in ("Date dernier contact", "Prochaine relance"):
        ws.cell(i, idx[h]).number_format = "dd/mm/yyyy"
last = len(rows) + 2
ws.freeze_panes = ws.cell(3, idx["Dirigeant(s)"])
ws.auto_filter.ref = f"A2:{L(len(COLS))}{last}"
# conditional formats
red, amb, grn = (PatternFill("solid", fgColor=c) for c in ("F8CBAD", "FFE699", "C6E0B4"))
nc = L(idx["Note"])
ws.conditional_formatting.add(f"{nc}3:{nc}{last}", CellIsRule(operator="equal", formula=['"A"'], fill=grn, font=Font(bold=True, color="006100")))
ws.conditional_formatting.add(f"{nc}3:{nc}{last}", CellIsRule(operator="equal", formula=['"B"'], fill=amb, font=Font(bold=True, color="7F6000")))
ws.conditional_formatting.add(f"{nc}3:{nc}{last}", CellIsRule(operator="equal", formula=['"C"'], fill=PatternFill("solid", fgColor="E7E6E6")))
sc = L(idx["Score SEO /100"])
ws.conditional_formatting.add(f"{sc}3:{sc}{last}", CellIsRule(operator="lessThan", formula=["80"], fill=red))
ws.conditional_formatting.add(f"{sc}3:{sc}{last}", CellIsRule(operator="between", formula=["80", "91"], fill=amb))
ws.conditional_formatting.add(f"{sc}3:{sc}{last}", CellIsRule(operator="greaterThanOrEqual", formula=["92"], fill=grn))
yn_cols = [h for h in COLS if h[0] in (3, 4)]
for c in yn_cols:
    col = L(idx[c[1]])
    ws.conditional_formatting.add(f"{col}3:{col}{last}", CellIsRule(operator="equal", formula=['"Non"'], font=Font(color="C00000", bold=True)))
    ws.conditional_formatting.add(f"{col}3:{col}{last}", CellIsRule(operator="equal", formula=['"Oui"'], font=Font(color="00703C")))
oc = L(idx["Score opportunité /100"])
from openpyxl.formatting.rule import DataBarRule
ws.conditional_formatting.add(f"{oc}3:{oc}{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=100, color="5B9BD5"))
dv = DataValidation(type="list", formula1='"À appeler,Appelé - pas joint,Appelé - rappeler,Email envoyé,RDV pris,Proposition envoyée,Gagné,Perdu / pas intéressé"', allow_blank=True)
ws.add_data_validation(dv)
dv.add(f"{L(idx['Statut'])}3:{L(idx['Statut'])}{last}")
ws.cell(2, idx["Score opportunité /100"]).comment = Comment("Potentiel commercial : faiblesses SEO + manques digitaux + joignabilité + capacité budgétaire. Barème : onglet Méthodologie.", "Claude")
ws.cell(2, idx["Note"]).comment = Comment("A ≥ 60 · B 45-59 · C < 45 (formule sur le score d'opportunité)", "Claude")

# ---------------- Dashboard ----------------
d = wb.create_sheet("Dashboard", 0)
d.sheet_view.showGridLines = False
P = "Prospects!"
rng = lambda h: f"{P}${L(idx[h])}$3:${L(idx[h])}${last}"
d["B2"] = "Prospection SEO — tableau de bord"
d["B2"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
d["B3"] = f"{len(rows)} prospects qualifiés · 2 vagues · données collectées le 02/12/2026"
d["B3"].font = Font(name=FONT, size=9, italic=True, color="7F7F7F")
kpis = [
    ("Prospects", f"=COUNTA({rng('ID')})", "0"),
    ("Note A", f'=COUNTIF({rng("Note")},"A")', "0"),
    ("Note B", f'=COUNTIF({rng("Note")},"B")', "0"),
    ("Avec téléphone", f'=COUNTIF({rng("Téléphone")},"?*")', "0"),
    ("Avec dirigeant", f'=COUNTIF({rng("Dirigeant(s)")},"?*")', "0"),
    ("Score SEO moyen", f"=AVERAGE({rng('Score SEO /100')})", "0.0"),
]
for k, (lab, f, fmt) in enumerate(kpis):
    col = 2 + k * 2
    d.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
    d.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
    a = d.cell(5, col, lab); a.font = Font(name=FONT, size=9, color="FFFFFF", bold=True); a.alignment = Alignment(horizontal="center")
    v = d.cell(6, col, f); v.font = Font(name=FONT, size=20, bold=True, color=NAVY); v.alignment = Alignment(horizontal="center"); v.number_format = fmt
    for cc in (col, col + 1):
        d.cell(5, cc).fill = PatternFill("solid", fgColor=NAVY)
        d.cell(6, cc).fill = PatternFill("solid", fgColor="DEEAF6")
d.row_dimensions[6].height = 34

def table(r0, title, header, lines, fmts):
    d.cell(r0, 2, title).font = Font(name=FONT, size=11, bold=True, color=NAVY)
    for j, h in enumerate(header):
        c = d.cell(r0 + 1, 2 + j, h)
        c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for k, line in enumerate(lines):
        for j, v in enumerate(line):
            c = d.cell(r0 + 2 + k, 2 + j, v)
            c.font = Font(name=FONT, size=9, bold=(j == 0))
            c.number_format = fmts[j]
            if k % 2: c.fill = PatternFill("solid", fgColor=GREY)
    return r0 + 2 + len(lines)

secteurs = sorted({r["secteur"] for r in rows})
row0 = 9
lines = []
for k, s in enumerate(secteurs):
    rr = row0 + 2 + k
    S = rng("Secteur")
    lines.append([s, f"=COUNTIF({S},B{rr})", f'=COUNTIFS({S},B{rr},{rng("Note")},"A")', f'=COUNTIFS({S},B{rr},{rng("Note")},"B")',
                  f"=AVERAGEIF({S},B{rr},{rng('Score SEO /100')})", f"=AVERAGEIF({S},B{rr},{rng('Score opportunité /100')})",
                  f'=COUNTIFS({S},B{rr},{rng("Téléphone")},"?*")', f'=COUNTIFS({S},B{rr},{rng("Instagram")},"Non")/C{rr}',
                  f'=COUNTIFS({S},B{rr},{rng("Outil de mesure")},"Non")/C{rr}', f'=COUNTIFS({S},B{rr},{rng("Avis clients affichés")},"Non")/C{rr}'])
end = table(row0, "Par secteur", ["Secteur", "Prospects", "Note A", "Note B", "Score SEO moy.", "Score opp. moy.", "Avec tél.", "% sans Instagram", "% sans mesure", "% sans avis"],
            lines, ["@", "0", "0", "0", "0.0", "0.0", "0", "0%", "0%", "0%"])
row1 = end + 2
gaps = [("Pas de Facebook", "Facebook", "Non"), ("Pas d'Instagram", "Instagram", "Non"), ("Pas de LinkedIn", "LinkedIn", "Non"),
        ("Aucun outil de mesure", "Outil de mesure", "Non"), ("Aucun avis affiché", "Avis clients affichés", "Non"),
        ("Pas de réservation / RDV en ligne", "Réservation / RDV en ligne", "Non"), ("Pas de blog", "Blog / conseils", "Non"),
        ("Ville absente du title", "Ville dans le title", "Non"), ("Pas de schema local", "Schema local", "Non"), ("Pas de HTTPS", "HTTPS", "Non"),
        ("Pas responsive mobile", "Mobile", "Non")]
lines = []
for k, (lab, h, v) in enumerate(gaps):
    rr = row1 + 2 + k
    lines.append([lab, f'=COUNTIF({rng(h)},"{v}")', f"=C{rr}/$B$6"])
end = table(row1, "Manques digitaux les plus fréquents", ["Manque", "Nb prospects", "% du fichier"], lines, ["@", "0", "0%"])
row2 = end + 2
villes = sorted({r["ville"] for r in rows})
lines = []
for k, v in enumerate(villes):
    rr = row2 + 2 + k
    lines.append([v, f"=COUNTIF({rng('Ville')},B{rr})", f'=COUNTIFS({rng("Ville")},B{rr},{rng("Note")},"A")'])
table(row2, "Par ville", ["Ville", "Prospects", "Note A"], lines, ["@", "0", "0"])
# pipeline
statuts = ["À appeler", "Appelé - pas joint", "Appelé - rappeler", "Email envoyé", "RDV pris", "Proposition envoyée", "Gagné", "Perdu / pas intéressé"]
lines = [[s, f'=COUNTIF({rng("Statut")},F{row1 + 2 + k})'] for k, s in enumerate(statuts)]
d.cell(row1, 6, "Pipeline (se met à jour avec la colonne Statut)").font = Font(name=FONT, size=11, bold=True, color=NAVY)
for j, h in enumerate(["Statut", "Nb"]):
    c = d.cell(row1 + 1, 6 + j, h); c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY)
for k, line in enumerate(lines):
    for j, v in enumerate(line):
        c = d.cell(row1 + 2 + k, 6 + j, v); c.font = Font(name=FONT, size=9, bold=j == 0)
d.column_dimensions["A"].width = 2
for col, w in zip("BCDEFGHIJKLM", [30, 11, 11, 11, 22, 11, 11, 12, 12, 12, 11, 11]):
    d.column_dimensions[col].width = w

# ---------------- Top 20 ----------------
t = wb.create_sheet("Top 20 à appeler", 1)
hdr = ["ID", "Note", "Score opp.", "Entreprise", "Secteur", "Ville", "Dirigeant", "Téléphone", "Diagnostic", "Accroche (1er point à dire)"]
t.append(hdr)
for c in t[1]:
    c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY); c.alignment = Alignment(wrap_text=True, vertical="center")
for k, r in enumerate(rows[:20]):
    i = k + 2
    src = k + 3
    t.append([f"=Prospects!{L(idx['ID'])}{src}", f"=Prospects!{L(idx['Note'])}{src}", f"=Prospects!{L(idx['Score opportunité /100'])}{src}",
              f"=Prospects!{L(idx['Entreprise'])}{src}", f"=Prospects!{L(idx['Secteur'])}{src}", f"=Prospects!{L(idx['Ville'])}{src}",
              f'=IF(Prospects!{L(idx["Dirigeant(s)"])}{src}="","",Prospects!{L(idx["Dirigeant(s)"])}{src})', f'=IF(Prospects!{L(idx["Téléphone"])}{src}="","",Prospects!{L(idx["Téléphone"])}{src})',
              f"=Prospects!{L(idx['Diagnostic'])}{src}", "• " + (talking_points(r)[1] if len(talking_points(r)) > 1 else talking_points(r)[0])])
    for c in t[i]:
        c.font = Font(name=FONT, size=9, color="008000" if c.column <= 9 else "000000"); c.alignment = Alignment(wrap_text=True, vertical="top")
    t.row_dimensions[i].height = 42
for col, w in zip("ABCDEFGHIJ", [6, 6, 8, 28, 11, 12, 26, 15, 40, 60]):
    t.column_dimensions[col].width = w
t.freeze_panes = "A2"

# ---------------- Audit détaillé ----------------
a = wb.create_sheet("Audit SEO détaillé")
a.append(["ID", "Entreprise", "Site", "Score SEO", "Problème", "Impact"])
IMPACT = {"HTTPS": "Critique", "NOINDEX": "Critique", "viewport": "Critique", "Aucun H1": "Fort", "Meta description absente": "Fort",
          "Balise title absente": "Fort", "Contenu faible": "Fort", "Schema": "Moyen", "lente": "Moyen", "Title": "Moyen",
          "Meta description mal": "Faible", "images sans alt": "Faible", "Sitemap": "Moyen", "robots": "Faible", "Canonical": "Faible",
          "Open Graph": "Faible", "balises H1": "Faible"}
for n, r in enumerate(rows, 1):
    for p in r["problemes"]:
        imp = next((v for k, v in IMPACT.items() if k in p), "Faible")
        a.append([f"P{n:03d}", nom(r), r["url"], r["score_seo"], p, imp])
for c in a[1]:
    c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY)
for row in a.iter_rows(min_row=2):
    for c in row:
        c.font = Font(name=FONT, size=9)
al = a.max_row
a.conditional_formatting.add(f"F2:F{al}", CellIsRule(operator="equal", formula=['"Critique"'], fill=red))
a.conditional_formatting.add(f"F2:F{al}", CellIsRule(operator="equal", formula=['"Fort"'], fill=amb))
a.auto_filter.ref = f"A1:F{al}"
a.freeze_panes = "A2"
for col, w in zip("ABCDEF", [7, 30, 36, 9, 45, 10]):
    a.column_dimensions[col].width = w

# ---------------- Script ----------------
s = wb.create_sheet("Script d'appel")
script = [
    ("1. Accroche (10 s)", "Bonjour [Dirigeant], [Prénom] de [Agence]. Je vous appelle parce que j'ai regardé comment [Entreprise] ressort sur Google à [Ville] : j'ai relevé 2-3 points précis, vous avez 2 minutes ?"),
    ("2. Constat (30 s)", "Lire les 2 premiers « Points à dire » de la ligne du prospect. Rester factuel, citer le chiffre (score SEO, © année, nb pages)."),
    ("3. Enjeu", "« Concrètement, chaque mois des clients qui tapent « [métier] [ville] » tombent sur vos concurrents. Combien vous rapporte un nouveau client ? »"),
    ("4. Question de qualification", "Qui gère votre site aujourd'hui ? Vous savez combien de demandes il vous amène par mois ? (→ si « non » : argument Outil de mesure)"),
    ("5. Objection", "Utiliser la colonne « Objection probable » / « Réponse à l'objection »."),
    ("6. Closing", "« Je vous propose un audit complet offert de 20 min en visio, je vous montre les 5 actions prioritaires. Mardi 10h ou jeudi 14h ? »"),
    ("7. Après l'appel", "Mettre à jour Statut + Date dernier contact + Prochaine relance (le Dashboard se met à jour)."),
    ("Email de suivi", "Objet : [Entreprise] sur Google — 3 points relevés\n\nBonjour [Dirigeant],\nSuite à notre échange, voici les 3 points relevés sur [site] :\n• [point 1]\n• [point 2]\n• [point 3]\nJe vous propose 20 min pour vous montrer comment les corriger. \n[Signature]\n\nPour ne plus recevoir de message : répondez STOP."),
]
s.append(["Étape", "Contenu"])
for line in script:
    s.append(list(line))
for row in s.iter_rows():
    for c in row:
        c.font = Font(name=FONT, size=10, bold=c.row == 1 or c.column == 1, color="FFFFFF" if c.row == 1 else "000000")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if c.row == 1: c.fill = PatternFill("solid", fgColor=NAVY)
s.column_dimensions["A"].width = 26
s.column_dimensions["B"].width = 110

# ---------------- Méthodo ----------------
m = wb.create_sheet("Méthodologie")
meth = [
    ("Sources", "Prospects trouvés par recherche web secteur × ville (annuaires exclus), 2 vagues. Sites crawlés le 02/12/2026. Données légales et financières : API officielle recherche-entreprises.api.gouv.fr (SIREN lu dans les mentions légales)."),
    ("Couverture", "Tous les prospects ont un site (ils ont été trouvés via leur site). Les entreprises SANS site ne sont pas dans ce fichier : elles demandent une autre source (annuaires, Google Maps)."),
    ("Score SEO /100", "100 − pénalités : noindex 25, HTTPS 15, title absent 12 / mal calibré 4-6, viewport 12, meta description absente 10 / mal calibrée 4, H1 absent 10 / multiple 4, contenu < 300 mots 8, Schema 6, réponse > 2,5 s 6, alt images 5, sitemap 5, robots 3, canonical 3, Open Graph 2. Audit on-page de la page d'accueil (pas de positions, backlinks ni Core Web Vitals réels)."),
    ("Score opportunité /100", "Écart SEO (100 − score) × 1,2 plafonné à 35 · Facebook absent +4 · Instagram absent (B2C) +5 · LinkedIn absent (avocat/immo/clinique) +3 · pas d'avis affichés +5 · pas de résa/RDV (resto, santé, coiffure, garage) +5 · aucune mesure +6 · pas de blog +4 · © ≤ 2023 +6 · pas de schema local +4 · ville absente du title +5 · < 15 pages indexables +5 · téléphone +4 · email +2 · dirigeant identifié +3 · capacité budgétaire : CA ≥ 1 M€ +8, ≥ 300 k€ +6, < 300 k€ +2, sinon effectif ≥ 10 +6, ≥ 3 +4, inconnu +3."),
    ("Note", "A ≥ 60 (prioritaire) · B 45-59 · C < 45."),
    ("Présence digitale", "Détectée via les liens présents sur le site (Facebook, Instagram, LinkedIn, YouTube, TikTok). « Non » = aucun lien depuis le site : le compte peut exister sans être relié — à vérifier avant l'appel. Avis : widgets Google/Trustpilot/Avis Vérifiés détectés. Outil de mesure : Google Analytics, GTM, Matomo, Meta Pixel, Hotjar."),
    ("Limites", "CA disponible uniquement si comptes publiés (beaucoup de TPE les rendent confidentiels). Fiche Google Business non vérifiable sans accès Google : seul le lien Google Maps depuis le site est relevé."),
    ("RGPD", "Coordonnées professionnelles publiées par les entreprises. Prospection B2B fondée sur l'intérêt légitime : message lié à l'activité, identification claire, droit d'opposition (STOP / désinscription) dans chaque email. Ne pas transmettre ce fichier à des tiers."),
    ("Colonnes à remplir", "Fond jaune (Statut, dates, notes). Statut = liste déroulante ; le Dashboard compte le pipeline automatiquement."),
]
m.append(["Élément", "Détail"])
for line in meth:
    m.append(list(line))
for row in m.iter_rows():
    for c in row:
        c.font = Font(name=FONT, size=10, bold=c.row == 1 or c.column == 1, color="FFFFFF" if c.row == 1 else "000000")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if c.row == 1: c.fill = PatternFill("solid", fgColor=NAVY)
m.column_dimensions["A"].width = 24
m.column_dimensions["B"].width = 120
wb.save(OUT)
print(len(rows), "rows")
