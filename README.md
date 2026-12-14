# Power BI Doc Studio

Point it at Power BI files or the Power BI Service and get one Excel workbook that documents and health-checks everything: pages, visuals, measures, data sources, custom SQL, DAX problems and model-to-report-to-dashboard lineage.

**Overview deck:** [docs/overview.html](docs/overview.html) (open it in a browser, or turn on GitHub Pages for the `docs` folder).

## Quick start

```bash
pip install -r requirements.txt

python main.py "C:\Reports\Sales.pbix"                 # one .pbix
python main.py "C:\Reports"                            # every .pbix / PBIP under a folder -> one workbook
python main.py a.pbix b.pbix "C:\Projects\Finance"     # mix files and folders
python main.py "C:\Reports\*.pbix" --separate          # one workbook per report
python main.py --service --workspace "Finance"         # read the Power BI Service
```

Options: `-o out.xlsx`, `--csv` (one CSV per sheet), `--no-md`, `--no-dax-check`, `--strict` (exit code 1 when broken DAX is found, for CI pipelines).

## How it works

| Step | What happens |
|---|---|
| 1. Inputs | `.pbix` files, PBIP projects (`.Report` / `.SemanticModel` folders), whole folders, or the Power BI Service |
| 2. Read | Report layout (PBIR or legacy JSON), semantic model (TMDL, `model.bim`, or the `.pbix` data model via `pbixray`), Power Query (M), Power BI REST API |
| 3. Analyse | DAX health check, field usage, data sources and custom SQL, page → visual → measure map, lineage |
| 4. Output | Excel workbook (~30 sheets), optional CSVs, Markdown summary |

## Features

- **Full documentation** – pages, visuals, fields, filters, bookmarks; tables, columns, measures with DAX, relationships, hierarchies, calculation groups, RLS roles, Power Query.
- **Visual-to-measure map** (`Page_Visual_Measures`) – which page uses which visual, and which measures each visual uses, directly or through other measures.
- **DAX health check** (`DAX_Issues`) – unknown measures / columns / tables, syntax errors, circular references, measures that depend on broken ones, visuals pointing at deleted fields, unused measures and dead chains, unused calculated columns and variables, and best-practice notes (`/` instead of `DIVIDE`, `IFERROR`, `FILTER` over whole tables…). Each error shows how many visuals it breaks.
- **Data sources and custom SQL** (`Source_Inventory`, `Data_Sources`, `Custom_SQL`) – Snowflake, Oracle, SQL Server / Azure SQL / Fabric, Databricks, Excel, CSV, SharePoint, ODBC, APIs and more, with server, database, schema, table or file, parameters resolved and staging queries followed. Passwords, keys and tokens are masked as `****`.
- **Lineage** (`Model_Lineage`, `Report_Lineage`, `Dashboard_Tiles`) – semantic model → reports → dashboards → tiles, including thin reports and other workspaces.
- **Power BI Service** – works with a Pro licence, no Fabric: lists workspaces, semantic models, reports, dashboards and tiles, data sources and gateways, last refresh; downloads reports and analyses them; optional admin scan.

## Power BI Service sign-in

Pick one:

1. **Paste a token (no Azure setup)** – in PowerShell:
   ```powershell
   Install-Module MicrosoftPowerBIMgmt
   Connect-PowerBIServiceAccount
   (Get-PowerBIAccessToken).Authorization
   ```
   Set the result as the `PBI_ACCESS_TOKEN` environment variable (valid about an hour).
2. **Your own sign-in** – an Entra app registration with delegated read permissions (Report, Dataset, Dashboard, Workspace). Set `PBI_CLIENT_ID` and `PBI_TENANT_ID`; you sign in with a device code.
3. **Scheduled runs** – the same app with `PBI_CLIENT_SECRET`, added to the workspaces as Member or Contributor. A Power BI admin must allow service principals to use the APIs.

`--admin-scan` additionally reads semantic models that can't be downloaded; it needs a Power BI administrator and the tenant settings for detailed metadata and DAX / mashup expressions.

## Limitations

- **Static analysis** – DAX is read as text; queries are not run and values are not computed.
- **"Unused" is relative** – only the reports included in the scan count; Excel or other reports may still use a measure.
- **Download limits** – large models and reports created in the browser can't be exported from the Service; they're listed with the reason.
- **Admin scan gaps** – needs a Power BI admin and doesn't return relationships.
- **Old `.pbix` files** – connections in files saved before about 2019 are encrypted; re-save in current Power BI Desktop to read them.
- **Tiles and paginated reports** – a tile traces to its report and model, not to a specific visual; paginated reports are listed but not analysed.

## Assumptions

- Python 3.10+ with pandas, openpyxl and pbixray; msal and requests for the Service.
- A Pro licence is enough; Fabric, XMLA and Premium capacity are not used.
- Workspace Member / Contributor rights to export reports; build or write rights to read a model's data sources.
- "Gateway likely" is a guess from the host name: anything not on a known cloud domain counts as on-premises.
- Thin reports are matched to their semantic model through the dataset ID stored in the file.
- No credentials are stored by the tool; secrets found in M code are masked.

## Files

| File | Purpose |
|---|---|
| `main.py` | Master file – finds the inputs, runs every step, writes Excel / CSV / Markdown |
| `pbip_parsers.py` | Reads `.pbix`, PBIP report / model folders and the Power BI Service |
| `pbip_analysis.py` | Field usage, DAX health check, data sources, visual map and lineage |
| `docs/overview.html` | Overview deck as a standalone page |
| `docs/deck-source/` | Source files of the overview deck |
