#!/usr/bin/env python3
"""
main.py - Document Power BI files (.pbix and .pbip) and check their DAX.

Reads (any mix, any number)
  <Name>.pbix           read directly - no conversion needed (model needs: pip install pbixray)
  <Name>.Report         PBIP report: PBIR format (definition/pages/...) or legacy report.json
  <Name>.SemanticModel  PBIP model: TMDL format (definition/*.tmdl) or model.bim
  folders               scanned with all sub-folders for the above

Writes
  <Name>_documentation.xlsx  one sheet per object type (pages, visuals, fields,
                             filters, tables, columns, measures, relationships, ...)
  <Name>_documentation.md    readable summary (good for wikis, or to hand to an LLM)

Power BI Service (--service; Pro is enough, Fabric not needed)
  Signs in, lists every workspace you can access (or --workspace NAME), and reads semantic models,
  reports, dashboards and their tiles, model data sources / gateways and last refresh. Downloads each
  report's .pbix and analyses it like a local file. Thin reports are linked to the shared semantic model
  they use (also across workspaces), so unused-measure checks cover every report built on a model.
  --admin-scan (Power BI administrator) also reads models whose reports can't be downloaded.
    Model_Lineage     one row per semantic model: reports and dashboards connected to it, data
                      sources, refresh status, unused measures, broken DAX
    Report_Lineage    one row per report: its model, connection type, dashboards it feeds
    Dashboard_Tiles   every tile -> report -> semantic model
    Service_Inventory / Service_Data_Sources / Service_Access_Issues
  Sign-in options: see Part 5 at the top of pbip_parsers.py (PBI_ACCESS_TOKEN is the quickest).
  Local .pbix files downloaded from the Service are linked to their models the same way.

Data sources (read from each table's Power Query / M code)
  Source_Inventory  one row per distinct connection (Snowflake account, Oracle host, Excel file,
                    SharePoint site ...): tables loaded from it, storage mode, cloud vs on-premises,
                    whether a gateway is likely needed
  Data_Sources      one row per table / query: source type, server, database, schema, table or sheet,
                    file path or URL, options, parameters used, staging query it comes through
  Custom_SQL        every native / custom SQL statement (Query=..., Value.NativeQuery, Odbc.Query, ...)
  Tables sheet      gets source_type, source and has_custom_sql columns
  Passwords, keys and tokens found in M or connection strings are masked as ****.

DAX health check (DAX_Issues sheet)
  Broken  (Error)   references to measures / columns / tables that don't exist,
                    syntax problems (unbalanced brackets, unterminated strings,
                    VAR without RETURN), circular dependencies, measures that
                    depend on broken measures, visuals/filters pointing at fields
                    that no longer exist. Shows how many visuals each one breaks.
  Unused  (Warning) measures not used anywhere, measures only used by other unused
                    measures (dead chains), unused calculated columns, unused
                    variables, inactive relationships never used by USERELATIONSHIP.
  Risky   (Info)    "/" instead of DIVIDE, IFERROR/ISERROR, FILTER(whole table) in
                    CALCULATE, EARLIER, Table[Measure], unqualified [Column] refs,
                    SUMMARIZE with expressions, constant/placeholder measures, ...
  The DAX_Dependencies sheet lists what every measure/column/table depends on.

Usage
  python main.py "C:\\Reports\\Sales.pbix"                 # one .pbix
  python main.py "C:\\Reports\\MyProject"                  # a PBIP project folder
  python main.py "C:\\Reports"                             # every .pbix / PBIP under a folder -> one workbook
  python main.py a.pbix b.pbix "C:\\Projects\\Finance"       # mix files and folders
  python main.py "C:\\Reports\\*.pbix" --separate          # one workbook per report
  python main.py "C:\\Reports" -o "C:\\Docs\\all.xlsx" --csv
  python main.py "C:\\Reports" --strict                    # exit code 1 if broken DAX (for CI)

  python main.py --service                                 # whole Power BI Service you can access
  python main.py --service --workspace "Finance" --workspace "Sales Ops"
  python main.py --service --admin-scan -o "C:\\Docs\\tenant.xlsx"
  python main.py --service --no-download                   # inventory + lineage only (fast)

Requires: pip install pandas openpyxl pbixray msal requests

Files (keep all three in the same folder; run main.py)
  main.py            master file - finds the files, runs every step, writes Excel/CSV/Markdown
  pbip_parsers.py    reads .pbix files and PBIP report / model folders
  pbip_analysis.py   field usage, DAX health check, page -> visual -> measure map
"""

import argparse
import glob
import json
import sys
import zipfile
from collections import defaultdict
from pathlib import Path

try:
    import pandas as pd
except ImportError:
    sys.exit("pandas is required:  pip install pandas openpyxl")

# --- make sure the two helper files sit next to main.py --------------------
_HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(_HERE))
_missing = [f for f in ("pbip_parsers.py", "pbip_analysis.py") if not (_HERE / f).is_file()]
if _missing:
    found = sorted(p.name for p in _HERE.iterdir() if p.is_file() and "pbip" in p.name.lower())
    msg = [f"Missing file(s) in {_HERE}:"] + [f"  - {f}" for f in _missing]
    msg += ["", "Files with 'pbip' in the name that ARE in that folder:"]
    msg += [f"  - {f}" for f in found] or ["  (none)"]
    for f in _missing:
        stem = f[:-3].lower()
        for g in found:
            if g != f and g.lower().startswith(stem):
                msg += ["", f"Looks like {f} was saved as '{g}'. Fix it with:", f'  Rename-Item "{_HERE / g}" {f}']
    msg += ["", "All three files (main.py, pbip_parsers.py, pbip_analysis.py) must be in the same folder."]
    sys.exit("\n".join(msg))

from pbip_analysis import (build_lineage, build_page_visual_measures, build_usage, run_data_sources,  # noqa: E402
                           run_dax_checks)
from pbip_parsers import (WARNINGS, add_scanned_model, model_name, parse_model, parse_model_pbix,  # noqa: E402
                          parse_report, parse_report_pbix, read_pbix_ids, warn)     # noqa: E402


# ===========================================================================
# OUTPUT - EXCEL / CSV / MARKDOWN
# ===========================================================================
# --------------------------------------------------------------------------- #
# Output
# --------------------------------------------------------------------------- #
SHEETS = [
    ("Overview", "overview"), ("Model_Lineage", "model_lineage"), ("Report_Lineage", "report_lineage"),
    ("Dashboard_Tiles", "dashboard_tiles"), ("Source_Inventory", "source_inventory"), ("DAX_Issues", "dax_issues"),
    ("Pages", "pages"), ("Visuals", "visuals"),
    ("Page_Visual_Measures", "page_visual_measures"),
    ("Visual_Fields", "visual_fields"), ("Filters", "filters"), ("Bookmarks", "bookmarks"),
    ("Tables", "tables"), ("Data_Sources", "data_source_rows"), ("Custom_SQL", "custom_sql"),
    ("Columns", "columns"), ("Measures", "measures"),
    ("Relationships", "relationships"), ("Hierarchies", "hierarchies"),
    ("Calc_Items", "calc_items"), ("Partitions", "partitions"), ("Roles_RLS", "roles"),
    ("Power_Query", "expressions"), ("Legacy_Data_Sources", "data_sources"), ("Field_Usage", "field_usage"),
    ("DAX_Dependencies", "dax_deps"), ("Service_Inventory", "service_inventory"),
    ("Service_Data_Sources", "service_datasources"), ("Service_Access_Issues", "service_errors"),
]
SEV_FILL = {"Error": "F8D7DA", "Warning": "FFF3CD", "Info": "E7F1FF"}


def write_excel(R, out):
    try:
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        warn("openpyxl not installed; writing CSV files instead (pip install openpyxl)")
        return False

    def clean(v):
        if isinstance(v, str):
            v = ILLEGAL_CHARACTERS_RE.sub("", v)
            return v if len(v) < 32000 else v[:32000] + " ...[truncated]"
        return v

    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for sheet, key in SHEETS:
            rows = R[key]
            df = pd.DataFrame(rows) if rows else pd.DataFrame({"info": ["(none found)"]})
            df = df.apply(lambda col: col.map(clean))
            df.to_excel(xw, sheet_name=sheet, index=False)
            ws = xw.sheets[sheet]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for idx, col in enumerate(df.columns, 1):
                sample = [str(col)] + [str(v).split("\n")[0] for v in df[col].head(300)]
                ws.column_dimensions[get_column_letter(idx)].width = min(max(len(x) for x in sample) + 2, 60)
                if col in ("expression", "source", "filter_expression", "text", "condition", "dax_expression",
                           "custom_sql", "m_expression", "tables", "connection_string"):
                    ws.column_dimensions[get_column_letter(idx)].width = 80
                    for cell in ws[get_column_letter(idx)][1:]:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")
            if sheet == "DAX_Issues" and rows:
                for cell in ws["A"][1:]:
                    color = SEV_FILL.get(cell.value)
                    if color:
                        cell.fill = PatternFill("solid", start_color=color, end_color=color)
                        cell.font = Font(bold=cell.value == "Error")
    return True


def write_csv(R, folder):
    folder.mkdir(parents=True, exist_ok=True)
    for sheet, key in SHEETS:
        if R[key]:
            pd.DataFrame(R[key]).to_csv(folder / f"{sheet}.csv", index=False, encoding="utf-8-sig")


def write_markdown(R, out):
    L = ["# Power BI documentation", ""]
    for o in R["overview"]:
        bits = ", ".join(f"{k}: {v}" for k, v in o.items() if k not in ("type", "name") and v not in ("", None))
        L.append(f"- **{o['type']} - {o['name']}** ({bits})")
    L.append("")

    def cell(v):
        return str(v if v is not None else "").replace("|", "/").replace("\n", " ")

    if R.get("source_inventory"):
        L += ["## Data sources", "",
              "| Source type | Server / file | Database | Location | Gateway likely | Tables | Custom SQL queries |",
              "|---|---|---|---|---|---|---|"]
        for s in R["source_inventory"]:
            L.append(f"| {cell(s['source_type'])} | {cell(s['server'] or s['file_or_url'])} | {cell(s['database'])} | "
                     f"{cell(s['location'])} | {cell(s['gateway_likely'])} | {s['tables_loaded']} | "
                     f"{s['queries_with_custom_sql']} |")
        L.append("")
        if R.get("custom_sql"):
            L += ["### Custom SQL", ""]
            for c in R["custom_sql"]:
                L += [f"**{cell(c['model'])} / {cell(c['table'])}** ({cell(c['source_type'])}"
                      f"{' - ' + cell(c['server']) if c['server'] else ''})", "", "```sql", c["custom_sql"], "```", ""]

    if "dax_issues" in R:
        iss = R["dax_issues"]
        n = {s: sum(1 for x in iss if x["severity"] == s) for s in ("Error", "Warning", "Info")}
        L += ["## DAX health check", "",
              f"**{n['Error']} errors** (broken - will not work) | **{n['Warning']} warnings** "
              f"(unused or possibly broken) | {n['Info']} best-practice notes", ""]
        for sev, heading in (("Error", "Broken DAX"), ("Warning", "Unused / possibly broken")):
            rows = [x for x in iss if x["severity"] == sev]
            if not rows:
                continue
            L += [f"### {heading}", "", "| Object | Type | Issue | Detail | Visuals affected |", "|---|---|---|---|---|"]
            for x in rows[:500]:
                obj = f"{x['table']}[{x['object']}]" if x["table"] and x["object_type"] in (
                    "Measure", "Report measure", "Calculated column") else (
                    x["object"] if x["object_type"] == "Relationship" else f"{x['table']} {x['object']}".strip())
                L.append(f"| {cell(obj)} | {cell(x['object_type'])} | {cell(x['issue'])} | "
                         f"{cell(x['detail'])} | {cell(x['visuals_affected'])} |")
            if len(rows) > 500:
                L.append(f"| ... {len(rows) - 500} more - see the DAX_Issues sheet | | | | |")
            L.append("")
        info = [x for x in iss if x["severity"] == "Info" and x["rule"] != "DAX100"]
        if info:
            counts = defaultdict(int)
            for x in info:
                counts[(x["rule"], x["issue"] if x["rule"] not in ("DAX201",) else "")] += 1
            by_rule = defaultdict(lambda: [0, ""])
            for (rule, msg), c in counts.items():
                by_rule[rule][0] += c
                by_rule[rule][1] = by_rule[rule][1] or msg
            L += ["### Best-practice notes", "", "| Rule | Example issue | Count |", "|---|---|---|"]
            for rule, (c, msg) in sorted(by_rule.items()):
                L.append(f"| {rule} | {cell(msg)} | {c} |")
            L.append("")

    fields_by_visual = defaultdict(list)
    for f in R["visual_fields"]:
        label = f"{f['table']}[{f['field']}]" + (f" ({f['aggregation']})" if f["aggregation"] else "")
        fields_by_visual[(f["report"], f["page"], f["visual_id"])].append(f"{f['role']}: {label}")
    filters_by = defaultdict(list)
    for f in R["filters"]:
        if f["field"]:
            filters_by[(f["report"], f["level"], f["page"], f["visual_id"])].append(
                f"{f['table']}[{f['field']}] {f['condition']}".strip())

    for rep in [o["name"] for o in R["overview"] if o["type"] == "Report"]:
        L += [f"## Report: {rep}", ""]
        rf = filters_by.get((rep, "Report", "", ""))
        if rf:
            L += ["**Report-level filters:** " + "; ".join(rf), ""]
        for p in [p for p in R["pages"] if p["report"] == rep]:
            flags = ", ".join(x for x in (p["page_type"], "hidden" if p["hidden"] else "") if x)
            L += [f"### Page: {p['page']}" + (f" ({flags})" if flags else ""), ""]
            pf = filters_by.get((rep, "Page", p["page"], ""))
            if pf:
                L += ["Page filters: " + "; ".join(pf), ""]
            vis = [v for v in R["visuals"] if v["report"] == rep and v["page"] == p["page"]]
            vis.sort(key=lambda v: ((v["y"] or 0), (v["x"] or 0)))
            if vis:
                L += ["| Visual | Title | Fields | Filters |", "|---|---|---|---|"]
                for v in vis:
                    flds = "<br>".join(fields_by_visual.get((rep, v["page"], v["visual_id"]), []))
                    vf = "<br>".join(filters_by.get((rep, "Visual", v["page"], v["visual_id"]), []))
                    title = (v["title"] or v["text"] or "").replace("\n", " ").replace("|", "\\|")[:120]
                    L.append(f"| {v['visual_type']} | {title} | {flds.replace('|', '/')} | {vf.replace('|', '/')} |")
                L.append("")

    for model in [o["name"] for o in R["overview"] if o["type"] == "Semantic model"]:
        L += [f"## Semantic model: {model}", "", "### Tables", ""]
        L += ["| Table | Type | Storage | Columns | Measures | Description |", "|---|---|---|---|---|---|"]
        for t in [t for t in R["tables"] if t["model"] == model]:
            L.append(f"| {t['table']} | {t['table_type']} | {t['storage_mode']} | {t['columns']} | "
                     f"{t['measures']} | {(t['description'] or '').replace(chr(10), ' ')} |")
        rels = [r for r in R["relationships"] if r["model"] == model]
        if rels:
            L += ["", "### Relationships", ""]
            for r in rels:
                L.append(f"- {r['from_table']}[{r['from_column']}] -> {r['to_table']}[{r['to_column']}] "
                         f"({r['cardinality']}, {r['cross_filter']}{'' if r['active'] else ', INACTIVE'})")
        ms = [m for m in R["measures"] if m["model"] == model]
        if ms:
            L += ["", "### Measures", ""]
            for tbl in sorted({m["table"] for m in ms}):
                L += [f"#### {tbl}", ""]
                for m in [m for m in ms if m["table"] == tbl]:
                    meta = ", ".join(x for x in (m["display_folder"] and f"folder: {m['display_folder']}",
                                                 m["format_string"] and f"format: {m['format_string']}",
                                                 "hidden" if m["hidden"] else "") if x)
                    L.append(f"**{m['measure']}**" + (f" ({meta})" if meta else ""))
                    if m["description"]:
                        L.append(f"> {m['description']}")
                    L += ["```dax", m["expression"], "```", ""]
        rl = [r for r in R["roles"] if r["model"] == model]
        if rl:
            L += ["### Row-level security", ""]
            for r in rl:
                L.append(f"- {r['role']}: {r['table']} -> `{r['filter_expression']}`")
            L.append("")

    unused = [u for u in R["field_usage"] if u["status"] in ("Not used by any report", "Only used by unused DAX")]
    if unused:
        L += ["## Possibly unused fields", "",
              "_Not found in any visual, filter, live DAX expression, relationship, sort-by or hierarchy "
              "in the reports scanned. Other reports on the same model may still use them._", ""]
        for u in unused:
            L.append(f"- {u['kind']}: {u['table']}[{u['field']}] - {u['status'].lower()}")
    out.write_text("\n".join(L), encoding="utf-8")


# ===========================================================================
# MAIN
# ===========================================================================
def unique_name(base, used, folder=None):
    """'Sales' -> 'Sales (FolderName)' -> 'Sales (2)' ... so two files with the same name never collide."""
    name = base
    if name.lower() in used and folder:
        name = f"{base} ({folder})"
    n = 2
    while name.lower() in used:
        name = f"{base} ({n})"
        n += 1
    used.add(name.lower())
    return name


def pbir_model_link(rdir):
    """Where a PBIP report's model lives: ('path', Path) | ('connection', str) | (None, None)."""
    pbir = rdir / "definition.pbir"
    if not pbir.exists():
        return None, None
    try:
        ds = json.loads(pbir.read_text(encoding="utf-8-sig")).get("datasetReference") or {}
    except (OSError, json.JSONDecodeError):
        return None, None
    path = (ds.get("byPath") or {}).get("path")
    if path:
        return "path", (rdir / path).resolve()
    conn = (ds.get("byConnection") or {}).get("connectionString")
    return ("connection", conn) if conn else (None, None)


def gather(paths):
    """Turn command-line inputs (files, folders, wildcards) into .Report / .SemanticModel folders and .pbix files."""
    reports, models, pbix = {}, {}, {}

    def add_folder(root, recursive=True):
        it = root.rglob("*") if recursive else root.iterdir()
        for p in it:
            if p.is_dir() and p.name.endswith(".Report"):
                reports[p.resolve()] = None
            elif p.is_dir() and p.name.endswith((".SemanticModel", ".Dataset")):
                models[p.resolve()] = None
            elif p.is_file() and p.suffix.lower() == ".pbix":
                pbix[p.resolve()] = None

    for raw in paths:
        matches = glob.glob(raw, recursive=True) if any(c in raw for c in "*?[") else [raw]
        if not matches:
            warn(f"Nothing matches {raw}")
        for m in matches:
            p = Path(m).expanduser().resolve()
            if not p.exists():
                warn(f"Path not found: {p}")
            elif p.is_dir() and p.name.endswith(".Report"):
                reports[p] = None
            elif p.is_dir() and p.name.endswith((".SemanticModel", ".Dataset")):
                models[p] = None
            elif p.is_dir():
                add_folder(p)
            elif p.suffix.lower() == ".pbix":
                pbix[p] = None
            elif p.suffix.lower() == ".pbip":
                found = False
                for cand in (p.with_name(p.stem + ".Report"), p.with_name(p.stem + ".SemanticModel")):
                    if cand.is_dir():
                        (reports if cand.name.endswith(".Report") else models)[cand.resolve()] = None
                        found = True
                if not found:
                    add_folder(p.parent, recursive=False)
            else:
                warn(f"Skipped {p.name} - only .pbix, .pbip and project folders are supported")

    for f in list(pbix):
        if not zipfile.is_zipfile(f):
            warn(f"{f.name} is not a valid .pbix file (damaged, or still downloading/syncing) - skipped")
            del pbix[f]

    # if the same report exists as both .pbix and PBIP in one folder, use the PBIP (it has more detail)
    pbip_stems = {(r.parent, r.name[:-len(".Report")].lower()) for r in reports}
    for f in list(pbix):
        if (f.parent, f.stem.lower()) in pbip_stems:
            print(f"Note: {f.name} skipped - the PBIP version of the same report is in that folder")
            del pbix[f]
    return sorted(reports), sorted(models), sorted(pbix)


def make_units(reports, models, pbix):
    """Group inputs into 'units' = one report + its model (or a model on its own)."""
    units, linked = [], set()
    for rdir in reports:
        kind, target = pbir_model_link(rdir)
        model = None
        if kind == "path" and target.exists():
            model = target
        elif kind is None and len(models) == 1:
            model = models[0]
        elif kind is None:
            same = rdir.with_name(rdir.name[:-len(".Report")] + ".SemanticModel")
            model = same.resolve() if same.is_dir() else None
        if model:
            linked.add(model)
        units.append({"kind": "pbip", "report": rdir, "model": model,
                      "external": target if kind == "connection" or (kind == "path" and not target.exists()) else None})
    for mdir in models:
        if mdir not in linked:
            units.append({"kind": "model", "report": None, "model": mdir, "external": None})
    for f in pbix:
        units.append({"kind": "pbix", "path": f})
    return units


def run(units, args, out, service=None):
    """Parse every unit into one result set, analyse it, write the outputs. Returns number of broken-DAX errors."""
    WARNINGS.clear()
    R = defaultdict(list)
    report_model = {}
    report_ds, model_ds, report_ids = {}, {}, {}      # Service ids: report -> model it uses, model -> its id
    used_reports, used_models, model_names = set(), set(), {}

    def model_for(mdir):
        if mdir not in model_names:
            model_names[mdir] = unique_name(model_name(mdir), used_models, mdir.parent.name)
            parse_model(mdir, R, model_names[mdir])
        return model_names[mdir]

    n_reports = 0
    for u in units:
        if u["kind"] == "pbix":
            f = u["path"]
            rname = unique_name(u.get("name") or f.stem, used_reports, f.parent.name)
            n_reports += 1
            ids = read_pbix_ids(f)
            report_ids[rname] = u.get("report_id") or ids["report_id"]
            report_ds[rname] = u.get("dataset_id") or ids["live_dataset_id"] or ids["dataset_id"]
            where = parse_report_pbix(f, rname, R)
            report_model[rname] = None
            if where == "embedded":
                mname = unique_name(u.get("model_name") or rname, used_models)
                if parse_model_pbix(f, mname, R):
                    report_model[rname] = mname
                    model_ds[mname] = u.get("dataset_id") or ids["dataset_id"]
        elif u["kind"] == "pbip":
            rdir = u["report"]
            base = rdir.name[:-len(".Report")]
            rname = unique_name(base, used_reports, rdir.parent.name)
            n_reports += 1
            parse_report(rdir, R, rname)
            report_model[rname] = model_for(u["model"]) if u["model"] else None
            if report_model[rname] is None and u["external"]:
                warn(f"Report '{rname}' connects to a model outside the scanned files - its fields can't be validated")
        else:
            model_for(u["model"])

    # semantic models that could not be downloaded: read them from the admin scan
    ds_model = {}
    for mname, dsid in model_ds.items():
        if dsid:
            ds_model.setdefault(dsid, mname)
    scan = (service or {}).get("scan") or {}
    for dsid, ds in sorted((scan.get("datasets") or {}).items(), key=lambda kv: (kv[1]["workspace"], kv[1]["name"])):
        if dsid not in ds_model:
            mname = unique_name(f"{ds['workspace']} / {ds['name']}", used_models)
            print(f"Semantic model: {mname}  (from admin scan)")
            add_scanned_model(R, mname, ds)
            ds_model[dsid], model_ds[mname] = mname, dsid
    # thin reports (live connection to a published model) -> link them to that model by its id
    for rname, dsid in report_ds.items():
        if report_model.get(rname) is None and dsid in ds_model:
            report_model[rname] = ds_model[dsid]
            print(f"Linked report '{rname}' to semantic model '{ds_model[dsid]}'")
    for rname, dsid in report_ds.items():
        if report_model.get(rname) is None and dsid:
            warn(f"Report '{rname}' uses a published semantic model ({dsid}) that wasn't included - its fields "
                 "can't be validated. Include that model's .pbix, its workspace, or use --admin-scan.")
    R["_lineage_ids"] = {"report_ds": report_ds, "model_ds": model_ds, "report_ids": report_ids,
                         "report_model": report_model}

    # report-level measures (thin reports) join the measure list
    for rm in R.pop("report_measures", []):
        R["measures"].append({
            "model": report_model.get(rm["report"]) or f"(report: {rm['report']})",
            "table": rm["table"], "measure": rm["measure"], "expression": rm["expression"],
            "format_string": rm["format_string"], "display_folder": "", "hidden": False,
            "description": rm["description"], "defined_in": f"Report: {rm['report']}",
        })
    build_usage(R, has_reports=n_reports > 0)
    run_data_sources(R)
    if not args.no_dax_check:
        run_dax_checks(R, report_model)
    if n_reports:
        build_page_visual_measures(R, report_model)
    build_lineage(R, service)

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    if write_excel(R, out):
        print(f"\nExcel written:    {out}")
    else:
        args.csv = True
    if args.csv:
        write_csv(R, out.with_suffix(""))
        print(f"CSV folder:       {out.with_suffix('')}")
    if not args.no_md:
        md = out.with_suffix(".md")
        write_markdown(R, md)
        print(f"Markdown written: {md}")

    print(f"\n{n_reports} report(s): {len(R['pages'])} pages, {len(R['visuals'])} visuals, "
          f"{len(R['visual_fields'])} field uses, {len(R['filters'])} filters | "
          f"{sum(1 for o in R['overview'] if o['type'] == 'Semantic model')} model(s): "
          f"{len(R['tables'])} tables, {len(R['columns'])} columns, "
          f"{len(R['measures'])} measures, {len(R['relationships'])} relationships")
    inv = R.get("source_inventory", [])
    if inv:
        kinds = defaultdict(int)
        for s in inv:
            kinds[s["source_type"]] += 1
        print(f"Data sources: {len(inv)} distinct connection(s) - "
              + ", ".join(f"{k} {v}" for k, v in sorted(kinds.items(), key=lambda kv: -kv[1]))
              + f" | {len(R.get('custom_sql', []))} quer(ies) with custom SQL -> see Source_Inventory / Data_Sources")
    n_err = 0
    if "dax_issues" in R:
        iss = R["dax_issues"]
        n_err = sum(1 for x in iss if x["severity"] == "Error")
        n_warn = sum(1 for x in iss if x["severity"] == "Warning")
        n_info = sum(1 for x in iss if x["severity"] == "Info")
        print(f"DAX health: {n_err} errors (broken), {n_warn} warnings (unused / possibly broken), "
              f"{n_info} best-practice notes -> see the DAX_Issues sheet")
        for x in [x for x in iss if x["severity"] == "Error"][:15]:
            print(f"  ERROR {x['rule']}  {x['model']} / {x['table']} / {x['object']}: {x['issue']}  {x['detail']}")
        if n_err > 15:
            print(f"  ... and {n_err - 15} more")
    if WARNINGS:
        print(f"{len(WARNINGS)} warning(s) - see above.")
    return n_err


def unit_label(u):
    if u["kind"] == "pbix":
        return u["path"].stem, u["path"].parent
    d = u["report"] or u["model"]
    return model_name(d) if u["kind"] == "model" else d.name[:-len(".Report")], d.parent


def main():
    ap = argparse.ArgumentParser(
        description="Document Power BI files (.pbix and .pbip) and the Power BI Service, and check their DAX.",
        epilog='Examples:  main.py "C:\\Reports"   main.py a.pbix b.pbix   main.py --service --workspace "Finance"')
    ap.add_argument("paths", nargs="*",
                    help="One or more .pbix files, .pbip files, project folders, or folders to scan "
                         "(sub-folders included). Wildcards like *.pbix work. Optional with --service.")
    ap.add_argument("-o", "--output", help="Excel output path (default: next to the input)")
    ap.add_argument("--separate", action="store_true",
                    help="One workbook per report instead of one combined workbook (local files only)")
    ap.add_argument("--csv", action="store_true", help="Also write one CSV per sheet")
    ap.add_argument("--no-md", action="store_true", help="Skip the Markdown summary")
    ap.add_argument("--no-dax-check", action="store_true", help="Skip the DAX health check")
    ap.add_argument("--strict", action="store_true", help="Exit with code 1 if any broken DAX is found (for CI)")
    svc = ap.add_argument_group("Power BI Service (sign-in: see the top of pbip_parsers.py, Part 5)")
    svc.add_argument("--service", action="store_true",
                     help="Read the Power BI Service: workspaces, semantic models, reports, dashboards and tiles; "
                          "downloads the reports and analyses them")
    svc.add_argument("--workspace", action="append", metavar="NAME_OR_ID",
                     help="Only this workspace (repeat for several). Default: every workspace you can access")
    svc.add_argument("--no-download", action="store_true",
                     help="Inventory and lineage only - don't download the .pbix files")
    svc.add_argument("--download-dir", help="Where to save downloaded .pbix files (default: a dated folder here)")
    svc.add_argument("--admin-scan", action="store_true",
                     help="Also use the admin scanner API to read semantic models that can't be downloaded "
                          "(needs a Power BI administrator)")
    svc.add_argument("--tenant", help="Tenant id or domain (or set PBI_TENANT_ID)")
    svc.add_argument("--client-id", help="Entra app (client) id for sign-in (or set PBI_CLIENT_ID)")
    args = ap.parse_args()
    if not args.paths and not args.service:
        ap.error("give one or more files / folders, or --service")

    service = None
    if args.service:
        from pbip_parsers import PowerBIClient, collect_service, service_token_provider
        client = PowerBIClient(service_token_provider(args.tenant, args.client_id))
        service = collect_service(client, args.workspace, args.download_dir, export=not args.no_download,
                                  admin_scan=args.admin_scan)
        if args.separate:
            print("Note: --separate is ignored with --service (lineage needs everything in one workbook)")
            args.separate = False

    reports, models, pbix = gather(args.paths) if args.paths else ([], [], [])
    units = make_units(reports, models, pbix)
    for f in (service or {}).get("files", []):
        units.append({"kind": "pbix", "path": Path(f["path"]), "name": f"{f['workspace']} / {f['report']}",
                      "report_id": f["report_id"], "dataset_id": f["dataset_id"],
                      "model_name": next((f"{d['workspace']} / {d['dataset']}" for d in service["datasets"]
                                          if d["dataset_id"] == f["dataset_id"]), None)})
    if not units and not service:
        sys.exit("No Power BI files found. Point me at .pbix files, .pbip files or folders that contain them.")
    print(f"\nFound {len(pbix)} local .pbix file(s), {len(reports)} PBIP report(s), {len(models)} PBIP model(s)"
          + (f", {len(service['files'])} report(s) downloaded from the Service" if service else "") + "\n")

    total_err = 0
    if args.separate:
        out_dir = Path(args.output) if args.output else None
        if out_dir:
            out_dir.mkdir(parents=True, exist_ok=True)
        for u in units:
            name, folder = unit_label(u)
            print(f"\n=== {name} ===")
            total_err += run([u], args, (out_dir or folder) / f"{name}_documentation.xlsx")
    else:
        if args.output:
            out = Path(args.output)
        elif service:
            out = Path(service["download_dir"] or Path.cwd()) / "PowerBI_Service_documentation.xlsx"
        elif len(args.paths) == 1 and Path(args.paths[0]).exists():
            first = Path(args.paths[0]).expanduser().resolve()
            if first.is_file():
                out = first.with_name(f"{first.stem}_documentation.xlsx")
            else:
                base = first.name.replace(".Report", "").replace(".SemanticModel", "")
                out = first.parent / f"{base}_documentation.xlsx"
        else:
            out = Path.cwd() / "PowerBI_documentation.xlsx"
        total_err = run(units, args, out, service)
    if args.strict and total_err:
        sys.exit(1)


if __name__ == "__main__":
    main()
