# SEO tools for the public site (branch main)

- `gen_pages.py <factory_dir> <site_dir>`: writes a landing page `templates/<slug>.html` (+ `templates/img/<slug>.jpg`) for every
  published template in `catalog.json` that has no page yet, adds a card to `templates/index.html` and a URL to `sitemap.xml`.
  Needs the cover first: run `python3 -W ignore make.py <module>` in the factory dir (creates `out/<file_base>/cover.jpg`).
- `related.json`: template slug -> list of [guide slug, link text]. Shown as "Related guide" on the template page.
  Add an entry when a new guide is written, and add the guide link by hand to the template page if the page already exists.
- New guides: copy the structure of `guides/habit-tracker-spreadsheet.html` on main (same head, CSS, Article JSON-LD,
  nav, footer). Add the guide at the top of the list in `guides/index.html` and to `sitemap.xml`.

Published guides (do not duplicate topics):
- extract-table-from-website-to-excel, download-all-images-from-a-webpage, free-vs-paid-budget-spreadsheet,
  rental-property-spreadsheet, debt-snowball-vs-avalanche (29 Oct 2026)
- 52-week-savings-challenge-spreadsheet, rental-property-analysis-cash-flow-cap-rate, habit-tracker-spreadsheet,
  net-worth-tracker-spreadsheet (5 Nov 2026)
- import-table-from-website-to-google-sheets (6 Nov 2026)
- how-to-calculate-hours-worked-in-excel (10 Nov 2026)
- download-all-pdfs-from-a-webpage (13 Nov 2026)
- how-to-calculate-food-cost-percentage (17 Nov 2026)
- extract-all-links-from-webpage-to-excel (20 Nov 2026)
- how-to-calculate-weighted-grades-in-excel (24 Nov 2026)
- scrape-multiple-pages-into-excel (27 Nov 2026)
- mortgage-payoff-extra-payments-excel (1 Dec 2026)
- download-multiple-files-at-once-chrome (4 Dec 2026)
- sinking-funds-spreadsheet (8 Dec 2026)
- scrape-product-prices-from-website-to-spreadsheet (11 Dec 2026)
- reorder-point-formula-excel (15 Dec 2026)
- paste-data-from-website-into-excel-columns (18 Dec 2026)
