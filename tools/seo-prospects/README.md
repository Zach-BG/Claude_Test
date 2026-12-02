# SEO prospects

- `urls.txt`: `secteur|ville|url` lines to audit
- `audit.py urls.txt res.json`: on-page SEO audit + publicly published contacts + company directors (recherche-entreprises.api.gouv.fr)
- `build.py res.json out.xlsx`: prioritized Excel (Prospects / Synthèse / Méthodologie)

Generated data (contacts) is git-ignored: this repo is public.
- `enrich.py res.json res2.json all.json`: social links, booking/reviews/tracking tools, copyright year, indexable pages, company finances
- `build_final.py all.json out.xlsx`: qualified workbook (Dashboard, Top 20, Prospects, Audit, Script, Méthodologie)
