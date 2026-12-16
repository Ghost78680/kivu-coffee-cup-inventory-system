# Kivu Coffee Cup Inventory & Business Intelligence

A 14-sheet Excel inventory system and a standalone browser dashboard preview for Kivu Coffee Cup.

## Project files

- `generate_inventory.py` builds the Excel inventory workbook.
- `KIVU_COFFEE_CUP_Inventory_System.xlsx` is the generated workbook, including sample items and ready-to-use transaction registers.
- `index.html` is the interactive dashboard preview.
- `.github/workflows/deploy-pages.yml` publishes the dashboard to GitHub Pages after each push to `main`.

## Run the workbook generator

From the project directory in PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe .\generate_inventory.py
```

The generator writes `KIVU_COFFEE_CUP_Inventory_System.xlsx` beside the script. Open the workbook in Excel or another compatible spreadsheet app; formulas recalculate when the workbook is opened.

## Preview

Open `index.html` in a browser to view the dashboard. It loads Tailwind CSS, Chart.js, Font Awesome, and Google Fonts from their public CDNs, so those presentation dependencies require an internet connection.

The dashboard starts with sample inventory and transactions. New transactions are held in browser memory only and are reset when the page is reloaded; this preview is not connected to a database or shared live inventory service.

Once GitHub Pages has completed its first deployment, the public preview will be available at:

`https://Ghost78680.github.io/kivu-coffee-cup-inventory-system/`
