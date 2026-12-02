import json, sys
from urllib.parse import quote, urlparse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.table import Table, TableStyleInfo

rows = json.load(open(sys.argv[1]))
out = sys.argv[2]

EFF = {"NN": "Non renseigné", "00": "0 salarié", "01": "1-2", "02": "3-5", "03": "6-9", "11": "10-19",
       "12": "20-49", "21": "50-99", "22": "100-199", "31": "200-249", "32": "250-499"}

ANGLE = [
    ("NOINDEX", "Votre page d'accueil est invisible sur Google (noindex) : correctif urgent"),
    ("HTTPS", "Site non sécurisé (HTTP) : Chrome affiche 'Non sécurisé', perte de confiance + pénalité"),
    ("viewport", "Site non adapté mobile : >60% du trafic local est mobile, Google indexe en mobile-first"),
    ("Aucun H1", "Pas de titre H1 : Google ne comprend pas le sujet principal de la page"),
    ("Meta description absente", "Pas de meta description : Google invente l'extrait, CTR plus faible"),
    ("Contenu faible", "Contenu trop mince pour se positionner sur vos services/villes cibles"),
    ("Schema", "Pas de données structurées : pas d'étoiles/horaires/infos enrichies dans Google"),
    ("Title trop", "Balise title mal calibrée : titre tronqué dans les résultats Google"),
    ("lente", "Temps de réponse lent : impact Core Web Vitals et taux de rebond"),
    ("images sans alt", "Images non optimisées (alt manquants) : trafic Google Images perdu"),
    ("Sitemap", "Pas de sitemap XML : indexation des pages plus lente"),
]


def angle(issues):
    for k, a in ANGLE:
        if any(k in i for i in issues):
            return a
    return "Bonne base technique : axe contenu local + netlinking pour gagner des positions"


ok = [r for r in rows if "erreur" not in r]
ok.sort(key=lambda r: (r["score_seo"], -len(r["problemes"])))

wb = Workbook()
ws = wb.active
ws.title = "Prospects"
H = ["Priorité", "Score SEO /100", "Secteur", "Ville", "Entreprise", "Dirigeant(s)", "Email", "Téléphone",
     "LinkedIn (publié sur le site)", "Recherche LinkedIn", "Site web", "Nb problèmes", "Problèmes détectés",
     "Angle d'approche", "CMS", "Mots page d'accueil", "Temps réponse (s)", "SIREN", "Effectif", "Création"]
ws.append(H)
F = Font(name="Arial", size=10)
for r in ok:
    ent = r.get("raison_sociale") or r.get("nom_site") or urlparse(r["url"]).netloc
    dom = urlparse(r["url"]).netloc.replace("www.", "")
    q = quote(f"{ent.split('(')[0].strip()} {r['ville']}")
    ws.append([
        None, r["score_seo"], r["secteur"], r["ville"], ent,
        ", ".join(d for d in r.get("dirigeants", []) if d) or "",
        r["emails"][0] if r["emails"] else "",
        r["telephones"][0] if r["telephones"] else "",
        r["linkedin"][0] if r["linkedin"] else "",
        f"https://www.linkedin.com/search/results/all/?keywords={q}",
        r["url"], len(r["problemes"]), " • ".join(r["problemes"]), angle(r["problemes"]),
        r.get("cms", ""), r["mots"], r["temps_s"], (r.get("siren") or [""])[0],
        EFF.get(r.get("effectif") or "", r.get("effectif") or ""), r.get("creation") or "",
    ])
n = ws.max_row
for i in range(2, n + 1):
    ws[f"A{i}"] = f'=IF(B{i}<85,"Haute",IF(B{i}<92,"Moyenne","Basse"))'
    for c in ("I", "J", "K"):
        v = ws[f"{c}{i}"].value
        if v:
            ws[f"{c}{i}"].hyperlink = v
            ws[f"{c}{i}"].font = Font(name="Arial", size=10, color="0563C1", underline="single")
    if ws[f"J{i}"].value:
        ws[f"J{i}"].value = "Chercher"
for row in ws.iter_rows(min_row=2):
    for c in row:
        if c.column_letter not in ("I", "J", "K"):
            c.font = F
        c.alignment = Alignment(vertical="top", wrap_text=c.column_letter in ("M", "N", "F"))
hdr_fill = PatternFill("solid", fgColor="1F3864")
for c in ws[1]:
    c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    c.fill = hdr_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
widths = [10, 9, 11, 10, 30, 28, 32, 15, 30, 11, 34, 9, 60, 50, 14, 10, 10, 12, 12, 11]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = "F2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(H))}{n}"
ws.row_dimensions[1].height = 32
red = PatternFill("solid", fgColor="F8CBAD"); amb = PatternFill("solid", fgColor="FFE699"); grn = PatternFill("solid", fgColor="C6E0B4")
ws.conditional_formatting.add(f"B2:B{n}", CellIsRule(operator="lessThan", formula=["85"], fill=red))
ws.conditional_formatting.add(f"B2:B{n}", CellIsRule(operator="between", formula=["85", "91"], fill=amb))
ws.conditional_formatting.add(f"B2:B{n}", CellIsRule(operator="greaterThanOrEqual", formula=["92"], fill=grn))

# Synthèse
s = wb.create_sheet("Synthèse")
s.append(["Secteur", "Prospects", "Score moyen", "Priorité haute", "Priorité moyenne", "Avec email", "Avec téléphone", "Avec dirigeant"])
secteurs = sorted({r["secteur"] for r in ok})
for k, sec in enumerate(secteurs, 2):
    R = f"Prospects!$C$2:$C${n}"
    s.append([sec,
              f'=COUNTIF({R},A{k})',
              f'=AVERAGEIF({R},A{k},Prospects!$B$2:$B${n})',
              f'=COUNTIFS({R},A{k},Prospects!$A$2:$A${n},"Haute")',
              f'=COUNTIFS({R},A{k},Prospects!$A$2:$A${n},"Moyenne")',
              f'=COUNTIFS({R},A{k},Prospects!$G$2:$G${n},"?*")',
              f'=COUNTIFS({R},A{k},Prospects!$H$2:$H${n},"?*")',
              f'=COUNTIFS({R},A{k},Prospects!$F$2:$F${n},"?*")'])
t = s.max_row + 1
s.append(["TOTAL"] + [f"=SUM({c}2:{c}{t-1})" if c != "C" else f"=AVERAGE(Prospects!$B$2:$B${n})" for c in "BCDEFGH"])
for row in s.iter_rows():
    for c in row:
        c.font = Font(name="Arial", size=10, bold=(c.row in (1, t)))
        if c.column == 3 and c.row > 1:
            c.number_format = "0.0"
for c in s[1]:
    c.fill = hdr_fill; c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    c.alignment = Alignment(wrap_text=True, horizontal="center")
for col in "ABCDEFGH":
    s.column_dimensions[col].width = 15

# Méthodo
m = wb.create_sheet("Méthodologie")
lines = [
    ("Source des prospects", "Recherche web par secteur × ville (annuaires/comparateurs exclus) — décembre 2026"),
    ("Audit", "Page d'accueil + robots.txt + sitemap, crawl automatique. Audit on-page uniquement (pas de positions, backlinks ni Core Web Vitals réels)."),
    ("Score SEO", "100 − pénalités : HTTPS 15, noindex 25, title absent 12 / mal calibré 4-6, meta desc absente 10 / mal calibrée 4, H1 absent 10 / multiple 4, viewport 12, contenu <300 mots 8, Schema 6, lenteur >2,5s 6, alt images 5, sitemap 5, robots 3, canonical 3, OG 2."),
    ("Priorité", "Haute < 85 · Moyenne 85-91 · Basse ≥ 92 (formule colonne A)"),
    ("Contacts", "Uniquement les coordonnées publiées par l'entreprise sur son site (accueil, contact, mentions légales). Dirigeants : API officielle recherche-entreprises.api.gouv.fr via le SIREN des mentions légales."),
    ("LinkedIn", "Colonne I = lien LinkedIn publié sur le site. Colonne J = lien de recherche LinkedIn (aucun scraping LinkedIn)."),
    ("Biais", "Ces sites sortent en 1re page sur une requête générique : ils ont déjà une base SEO. Les vrais besoins sont plus forts sur les entreprises absentes de la 1re page."),
    ("RGPD", "Prospection B2B : intérêt légitime, message lié à l'activité pro, lien de désinscription obligatoire, ne pas réutiliser les emails perso (gmail…) hors de ce cadre."),
    ("Sites non audités", ", ".join(r["url"] for r in rows if "erreur" in r) or "aucun"),
]
m.append(["Élément", "Détail"])
for l in lines:
    m.append(list(l))
for row in m.iter_rows():
    for c in row:
        c.font = Font(name="Arial", size=10, bold=c.row == 1 or c.column == 1)
        c.alignment = Alignment(wrap_text=True, vertical="top")
m.column_dimensions["A"].width = 22
m.column_dimensions["B"].width = 110
wb.save(out)
print(n - 1, "prospects")
