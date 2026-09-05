# Monthly Budget Planner — Etsy deliverable

Everything a buyer downloads, plus the script that builds it.

## What ships

| File | Purpose |
| --- | --- |
| `dist/Monthly-Budget-Planner-2026.xlsx` | The product. Empty and ready to use. |
| `dist/Monthly-Budget-Planner-2026-EXAMPLE.xlsx` | Same workbook filled with a year of demo data. Ship it as a bonus, or use it for listing photos. |

Both are plain `.xlsx` — no macros, no add-ins. They open in Microsoft Excel,
Google Sheets, LibreOffice Calc, Numbers and WPS.

## What is inside the workbook — 19 sheets

1. **Start Here** — quick start, colour legend, FAQ, licence note.
2. **Dashboard** — 8 KPI cards, a 12-month table and 4 charts, all pulled from the month tabs.
3. **Jan – Dec** — 15 income rows, 45 expense rows, a live month summary and budget-vs-actual for 18 categories.
4. **Annual Summary** — every category against every month, with totals, monthly averages, % of spend and a cumulative savings line.
5. **Savings Goals** — 12 goals with progress bars, months-to-goal and an auto status.
6. **Etsy Fees** — listing, transaction, payment processing, Offsite Ads and regulatory fees, net profit, margin and break-even price.
7. **Ad Tracker** — 30 campaigns with CTR, CPC, conversion rate, cost per order, ROAS, profit and a scale/cut verdict.
8. **Setup** — the category lists. Rename once here and every drop-down and formula follows.

## Design rules used

- Pastel lavender palette matching the shop's listing page: `#4A0E7E`, `#7B2FBE`, `#B57BEE`, `#E8D5F5`, `#F4EBFC`.
- Three cell states the buyer can read at a glance: pale lavender is an input, mid lavender is calculated, deep purple is a total.
- Gridlines hidden everywhere, print areas and A4 landscape page setup on every sheet, header repeat on long tables.
- No dynamic arrays, `XLOOKUP`, `LET` or macros, so nothing breaks when the file is opened in Google Sheets.

## Rebuilding

```
pip install xlsxwriter
python3 product/build_planner.py 2026
```

Pass any year as the argument. Both workbooks are written to `product/dist/`.

## Etsy delivery checklist

- Upload the `.xlsx` files as the digital download (Etsy allows up to 5 files, 20 MB each).
- Listing copy, tags and category are on the shop page in `index.html`.
- Use the example workbook for the listing photos: the Dashboard, a month tab, the Etsy Fees tab and the Savings Goals tab make the four strongest images.
- The workbook carries a personal-use licence note on the Start Here tab.
