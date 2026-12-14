"""
pbip_parsers.py - reads Power BI files.

  Part 1  Shared helpers (warnings, JSON loading, name clean-up)
  Part 2  Report parser  (pages, visuals, fields, filters, bookmarks, report measures)
  Part 3  Model parser   (TMDL / model.bim: tables, columns, measures, relationships, RLS, Power Query)
  Part 4  PBIX reader    (.pbix files directly - report JSON + embedded model via 'pip install pbixray')
  Part 5  Power BI Service reader (REST API: workspaces, models, reports, dashboards, tiles, downloads,
          optional admin scan) - works with Pro, Fabric not needed
"""
import json
import re
import textwrap
from collections import defaultdict
from pathlib import Path


# ===========================================================================
# PART 1 - SHARED HELPERS
# ===========================================================================
WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print(f"  ! {msg}")


def read_text(p):
    return Path(p).read_text(encoding="utf-8-sig")


def load_json(p):
    try:
        return json.loads(read_text(p))
    except Exception as e:  # noqa: BLE001
        warn(f"Could not parse {p}: {e}")
        return {}


def maybe_json(s):
    """Legacy report.json stores many objects as JSON-encoded strings."""
    if isinstance(s, str):
        try:
            return json.loads(s)
        except Exception:  # noqa: BLE001
            return {}
    return s if s is not None else {}


def literal(v):
    """'East' -> East ; 123L -> 123 ; leaves other values alone."""
    if isinstance(v, str):
        if len(v) >= 2 and v[0] == "'" and v[-1] == "'":
            return v[1:-1].replace("''", "'")
        m = re.fullmatch(r"(-?\d+)L", v)
        if m:
            return m.group(1)
        m = re.fullmatch(r"(-?\d+(?:\.\d+)?)D", v)
        if m:
            return m.group(1)
    return v


def unquote(name):
    name = (name or "").strip()
    if len(name) >= 2 and name[0] == "'" and name[-1] == "'":
        return name[1:-1].replace("''", "'")
    return name


# Power BI semantic-query aggregate function codes
AGG_FUNCS = {0: "Sum", 1: "Average", 2: "Count (Distinct)", 3: "Min", 4: "Max",
             5: "Count", 6: "Median", 7: "StdDev", 8: "Variance"}
CMP_OPS = {0: "=", 1: ">", 2: ">=", 3: "<", 4: "<="}


# ===========================================================================
# PART 2 - REPORT PARSER
# ===========================================================================
def find_entity(expr, aliases=None):
    if not isinstance(expr, dict):
        return None
    sr = expr.get("SourceRef")
    if isinstance(sr, dict):
        if "Entity" in sr:
            return sr["Entity"]
        if "Source" in sr:
            return (aliases or {}).get(sr["Source"], sr["Source"])
    for v in expr.values():
        if isinstance(v, dict):
            e = find_entity(v, aliases)
            if e:
                return e
    return None


def field_ref(f, aliases=None):
    """Turn a PBIR field expression into {kind, agg, table, field} or None."""
    if not isinstance(f, dict):
        return None
    if "Measure" in f and isinstance(f["Measure"], dict):
        n = f["Measure"]
        return {"kind": "Measure", "agg": "",
                "table": find_entity(n.get("Expression", {}), aliases),
                "field": n.get("Property")}
    if "Column" in f and isinstance(f["Column"], dict):
        n = f["Column"]
        return {"kind": "Column", "agg": "",
                "table": find_entity(n.get("Expression", {}), aliases),
                "field": n.get("Property")}
    if "Aggregation" in f and isinstance(f["Aggregation"], dict):
        n = f["Aggregation"]
        inner = field_ref(n.get("Expression", {}), aliases)
        if inner:
            fn = n.get("Function")
            inner["agg"] = AGG_FUNCS.get(fn, f"Function {fn}")
            return inner
        return None
    if "HierarchyLevel" in f and isinstance(f["HierarchyLevel"], dict):
        n = f["HierarchyLevel"]
        h = (n.get("Expression") or {}).get("Hierarchy") or {}
        level = n.get("Level")
        pvs = (h.get("Expression") or {}).get("PropertyVariationSource")
        if pvs:  # auto date/time hierarchy on a date column
            return {"kind": "Column", "agg": f"Date hierarchy: {level}",
                    "table": find_entity(h, aliases), "field": pvs.get("Property")}
        return {"kind": "HierarchyLevel", "agg": "",
                "table": find_entity(h, aliases),
                "field": f"{h.get('Hierarchy')}.{level}"}
    return None


def walk_fields(obj, aliases=None):
    """Yield every field reference found anywhere in a JSON blob."""
    if isinstance(obj, dict):
        frm = obj.get("From")
        if isinstance(frm, list):          # nested query (e.g. slicer saved selection) with its own aliases
            aliases = dict(aliases or {})
            aliases.update({f.get("Name"): f.get("Entity") for f in frm
                            if isinstance(f, dict) and f.get("Name") and f.get("Entity")})
        r = field_ref(obj, aliases)
        if r:
            yield r
            return
        for v in obj.values():
            yield from walk_fields(v, aliases)
    elif isinstance(obj, list):
        for v in obj:
            yield from walk_fields(v, aliases)


def cond_text(c, aliases=None):
    if not isinstance(c, dict):
        return ""
    if "In" in c:
        vals = [literal((v.get("Literal") or {}).get("Value"))
                for row in c["In"].get("Values", []) or [] for v in row]
        return "IN (" + ", ".join(str(v) for v in vals) + ")"
    if "Not" in c:
        return "NOT " + cond_text(c["Not"].get("Expression", {}), aliases)
    if "And" in c:
        return f"({cond_text(c['And'].get('Left'), aliases)}) AND ({cond_text(c['And'].get('Right'), aliases)})"
    if "Or" in c:
        return f"({cond_text(c['Or'].get('Left'), aliases)}) OR ({cond_text(c['Or'].get('Right'), aliases)})"
    if "Comparison" in c:
        cmp_ = c["Comparison"]
        right = cmp_.get("Right", {})
        if "Literal" in right:
            val = literal(right["Literal"].get("Value"))
        elif "DateSpan" in right:
            val = literal(((right["DateSpan"].get("Expression") or {}).get("Literal") or {}).get("Value"))
        else:
            val = json.dumps(right)[:120]
        return f"{CMP_OPS.get(cmp_.get('ComparisonKind'), '?')} {val}"
    for op in ("Contains", "StartsWith", "EndsWith"):
        if op in c:
            return f"{op} {literal(((c[op].get('Right') or {}).get('Literal') or {}).get('Value'))}"
    return json.dumps(c)[:300]


def summarize_condition(flt, aliases=None):
    if not flt:
        return ""
    parts = [cond_text(w.get("Condition", {}), aliases) for w in flt.get("Where", []) or []]
    s = " AND ".join(p for p in parts if p)
    return s or json.dumps(flt)[:500]


def visual_title(vis):
    for container in (vis.get("visualContainerObjects"), vis.get("vcObjects"), vis.get("objects")):
        for item in (container or {}).get("title", []) or []:
            t = (((((item.get("properties") or {}).get("text") or {}).get("expr") or {})
                  .get("Literal") or {}).get("Value"))
            if t:
                return literal(t)
    return ""


def textbox_text(vis):
    out = []
    for g in (vis.get("objects") or {}).get("general", []) or []:
        for para in (g.get("properties") or {}).get("paragraphs", []) or []:
            out.append("".join(r.get("value", "") for r in para.get("textRuns", []) or []))
    return "\n".join(x for x in out if x)


def add_filter(R, report, level, page, visual_id, f, aliases=None):
    ref = field_ref(f.get("field") or f.get("expression") or {}, aliases) or {}
    R["filters"].append({
        "report": report, "level": level, "page": page, "visual_id": visual_id,
        "filter_name": f.get("name", ""), "filter_type": f.get("type", ""),
        "kind": ref.get("kind"), "table": ref.get("table"), "field": ref.get("field"),
        "aggregation": ref.get("agg"),
        "condition": summarize_condition(f.get("filter"), aliases),
        "hidden": bool(f.get("isHiddenInViewMode") or f.get("hidden")),
        "locked": bool(f.get("isLockedInViewMode") or f.get("locked")),
    })


def add_field_row(R, report, page, vid, vtype, role, ref, query_ref="", display_name=""):
    R["visual_fields"].append({
        "report": report, "page": page, "visual_id": vid, "visual_type": vtype,
        "role": role, "kind": ref["kind"], "table": ref["table"], "field": ref["field"],
        "aggregation": ref["agg"], "query_ref": query_ref, "display_name": display_name,
    })


def add_report_measures(R, report, entities):
    for e in entities or []:
        for ms in e.get("measures", []) or []:
            expr = ms.get("expression", "")
            R["report_measures"].append({
                "report": report, "table": e.get("name", ""), "measure": ms.get("name", ""),
                "expression": "\n".join(expr) if isinstance(expr, list) else (expr or ""),
                "format_string": ms.get("formatString", ""),
                "description": ms.get("description", ""),
            })


def parse_report_pbir(report, defn, R):
    rep = load_json(defn / "report.json")
    theme = ((rep.get("themeCollection") or {}).get("customTheme") or
             (rep.get("themeCollection") or {}).get("baseTheme") or {}).get("name", "")
    for f in (rep.get("filterConfig") or {}).get("filters", []) or []:
        add_filter(R, report, "Report", "", "", f)

    pages_dir = defn / "pages"
    meta = load_json(pages_dir / "pages.json") if (pages_dir / "pages.json").exists() else {}
    order = meta.get("pageOrder", []) or []
    page_dirs = [d for d in pages_dir.iterdir() if d.is_dir()] if pages_dir.exists() else []
    page_dirs.sort(key=lambda d: order.index(d.name) if d.name in order else 10_000)

    n_vis = 0
    for pdir in page_dirs:
        pj = load_json(pdir / "page.json")
        pid = pj.get("name", pdir.name)
        pname = pj.get("displayName", pid)
        vcount = 0
        vdir = pdir / "visuals"
        for vd in sorted(vdir.iterdir()) if vdir.exists() else []:
            vfile = vd / "visual.json"
            if not vfile.exists():
                continue
            vj = load_json(vfile)
            vis = vj.get("visual") or {}
            vid = vj.get("name", vd.name)
            vtype = vis.get("visualType") or ("group" if "visualGroup" in vj else "")
            pos = vj.get("position") or {}
            title = visual_title(vis) or (vj.get("visualGroup") or {}).get("displayName", "")

            seen, nfields = set(), 0
            qs = (vis.get("query") or {}).get("queryState") or {}
            for role, proj in qs.items():
                for p in (proj or {}).get("projections", []) or []:
                    ref = field_ref(p.get("field", {}))
                    if not ref:
                        continue
                    seen.add((ref["kind"], ref["table"], ref["field"]))
                    add_field_row(R, report, pname, vid, vtype, role, ref,
                                  p.get("queryRef", ""), p.get("displayName", ""))
                    nfields += 1
            # fields used only in formatting (conditional formatting, dynamic titles...)
            for blob in (vis.get("objects"), vis.get("visualContainerObjects")):
                for ref in walk_fields(blob or {}):
                    k = (ref["kind"], ref["table"], ref["field"])
                    if k not in seen:
                        seen.add(k)
                        add_field_row(R, report, pname, vid, vtype, "(formatting)", ref)
                        nfields += 1

            for f in (vj.get("filterConfig") or {}).get("filters", []) or []:
                add_filter(R, report, "Visual", pname, vid, f)

            R["visuals"].append({
                "report": report, "page": pname, "visual_id": vid, "visual_type": vtype,
                "title": title, "text": textbox_text(vis) if vtype == "textbox" else "",
                "x": pos.get("x"), "y": pos.get("y"), "width": pos.get("width"),
                "height": pos.get("height"), "z": pos.get("z"), "tab_order": pos.get("tabOrder"),
                "hidden": bool(vj.get("isHidden")), "group": vj.get("parentGroupName", ""),
                "field_count": nfields,
            })
            vcount += 1

        for f in (pj.get("filterConfig") or {}).get("filters", []) or []:
            add_filter(R, report, "Page", pname, "", f)

        R["pages"].append({
            "report": report, "order": (order.index(pid) + 1) if pid in order else None,
            "page_id": pid, "page": pname,
            "page_type": (pj.get("pageBinding") or {}).get("type", pj.get("type", "")),
            "hidden": pj.get("visibility") == "HiddenInViewMode",
            "width": pj.get("width"), "height": pj.get("height"),
            "display_option": pj.get("displayOption", ""), "visual_count": vcount,
            "is_default_page": pid == meta.get("activePageName"),
        })
        n_vis += vcount

    ext = defn / "reportExtensions.json"   # report-level (thin report) measures
    if ext.exists():
        add_report_measures(R, report, load_json(ext).get("entities", []))

    bdir = defn / "bookmarks"
    for bf in sorted(bdir.glob("*.bookmark.json")) if bdir.exists() else []:
        b = load_json(bf)
        R["bookmarks"].append({
            "report": report, "bookmark": b.get("displayName", b.get("name")),
            "bookmark_id": b.get("name"),
            "target_page": (b.get("explorationState") or {}).get("activeSection", ""),
        })
    return {"format": "PBIR", "theme": theme, "pages": len(page_dirs), "visuals": n_vis}


def parse_report_legacy(report, rep, R):
    cfg = maybe_json(rep.get("config"))
    theme = ((cfg.get("themeCollection") or {}).get("customTheme") or
             (cfg.get("themeCollection") or {}).get("baseTheme") or {}).get("name", "")
    for f in maybe_json(rep.get("filters")) or []:
        add_filter(R, report, "Report", "", "", f)

    sections = sorted(rep.get("sections", []) or [], key=lambda s: s.get("ordinal", 0))
    n_vis = 0
    for idx, sec in enumerate(sections, 1):
        pname = sec.get("displayName", sec.get("name"))
        sconf = maybe_json(sec.get("config"))
        vcount = 0
        for vc in sec.get("visualContainers", []) or []:
            vcfg = maybe_json(vc.get("config"))
            sv = vcfg.get("singleVisual") or {}
            vid = vcfg.get("name", "")
            vtype = sv.get("visualType") or ("group" if "singleVisualGroup" in vcfg else "")
            pq = sv.get("prototypeQuery") or {}
            aliases = {f.get("Name"): f.get("Entity") for f in pq.get("From", []) or []}
            select = {s.get("Name"): field_ref(s, aliases) for s in pq.get("Select", []) or []}

            seen, nfields = set(), 0
            for role, projs in (sv.get("projections") or {}).items():
                for p in projs or []:
                    ref = select.get(p.get("queryRef"))
                    if not ref:
                        continue
                    seen.add((ref["kind"], ref["table"], ref["field"]))
                    add_field_row(R, report, pname, vid, vtype, role, dict(ref), p.get("queryRef", ""))
                    nfields += 1
            for blob in (sv.get("objects"), sv.get("vcObjects")):
                for ref in walk_fields(blob or {}, aliases):
                    k = (ref["kind"], ref["table"], ref["field"])
                    if k not in seen:
                        seen.add(k)
                        add_field_row(R, report, pname, vid, vtype, "(formatting)", ref)
                        nfields += 1
            for f in maybe_json(vc.get("filters")) or []:
                add_filter(R, report, "Visual", pname, vid, f)

            title = visual_title(sv) or (vcfg.get("singleVisualGroup") or {}).get("displayName", "")
            R["visuals"].append({
                "report": report, "page": pname, "visual_id": vid, "visual_type": vtype,
                "title": title, "text": textbox_text(sv) if vtype == "textbox" else "",
                "x": vc.get("x"), "y": vc.get("y"), "width": vc.get("width"),
                "height": vc.get("height"), "z": vc.get("z"), "tab_order": vc.get("tabOrder"),
                "hidden": bool(sv.get("display", {}).get("mode") == "hidden"),
                "group": vcfg.get("parentGroupName", ""), "field_count": nfields,
            })
            vcount += 1

        for f in maybe_json(sec.get("filters")) or []:
            add_filter(R, report, "Page", pname, "", f)
        R["pages"].append({
            "report": report, "order": idx, "page_id": sec.get("name"), "page": pname,
            "page_type": "", "hidden": sconf.get("visibility") == 1,
            "width": sec.get("width"), "height": sec.get("height"),
            "display_option": sec.get("displayOption", ""), "visual_count": vcount,
            "is_default_page": False,
        })
        n_vis += vcount

    def walk_bm(items, group=""):
        for b in items or []:
            if b.get("children"):
                walk_bm(b["children"], b.get("displayName", ""))
            else:
                R["bookmarks"].append({
                    "report": report, "bookmark": b.get("displayName", b.get("name")),
                    "bookmark_id": b.get("name"), "group": group,
                    "target_page": (b.get("explorationState") or {}).get("activeSection", ""),
                })
    walk_bm(cfg.get("bookmarks"))
    for ext in cfg.get("modelExtensions", []) or []:
        add_report_measures(R, report, ext.get("entities", []))
    return {"format": "Legacy (report.json)", "theme": theme, "pages": len(sections), "visuals": n_vis}


def parse_report(rdir, R, name=None):
    report = name or (rdir.name[:-len(".Report")] if rdir.name.endswith(".Report") else rdir.name)
    print(f"Report: {report}")
    model_ref = ""
    pbir = rdir / "definition.pbir"
    if pbir.exists():
        ds = load_json(pbir).get("datasetReference") or {}
        model_ref = ((ds.get("byPath") or {}).get("path")
                     or (ds.get("byConnection") or {}).get("connectionString", "") or "")
    if (rdir / "definition" / "report.json").exists():
        info = parse_report_pbir(report, rdir / "definition", R)
    elif (rdir / "report.json").exists():
        info = parse_report_legacy(report, load_json(rdir / "report.json"), R)
    else:
        warn(f"No report.json found in {rdir}")
        info = {"format": "unknown", "theme": "", "pages": 0, "visuals": 0}
    R["overview"].append({"type": "Report", "name": report, "format": info["format"],
                          "semantic_model": model_ref, "theme": info["theme"],
                          "pages": info["pages"], "visuals": info["visuals"], "source_file": str(rdir)})
    return model_ref


# ===========================================================================
# PART 3 - SEMANTIC MODEL PARSER
# ===========================================================================
OBJECT_KEYWORDS = {
    "model", "database", "table", "column", "measure", "hierarchy", "level", "partition",
    "relationship", "role", "tablePermission", "columnPermission", "member", "expression",
    "calculationGroup", "calculationItem", "perspective", "perspectiveTable",
    "perspectiveColumn", "perspectiveMeasure", "perspectiveHierarchy", "culture",
    "linguisticMetadata", "annotation", "extendedProperty", "dataSource", "queryGroup",
    "ref", "variation", "refreshPolicy", "calendar", "function",
}


class TNode:
    def __init__(self, kind, name, indent, parent=None):
        self.kind, self.name, self.indent, self.parent = kind, name, indent, parent
        self.expr, self.props, self.children, self.desc = None, {}, [], ""

    def kids(self, kind):
        return [c for c in self.children if c.kind == kind]


def indent_of(line):
    tabs = len(line) - len(line.lstrip("\t"))
    rest = line[tabs:]
    spaces = len(rest) - len(rest.lstrip(" "))
    return tabs + spaces // 4


def split_name(rest):
    rest = rest.strip()
    if rest.startswith("'"):
        i, buf = 1, []
        while i < len(rest):
            ch = rest[i]
            if ch == "'":
                if i + 1 < len(rest) and rest[i + 1] == "'":
                    buf.append("'")
                    i += 2
                    continue
                i += 1
                break
            buf.append(ch)
            i += 1
        name, after = "".join(buf), rest[i:].strip()
    else:
        name, eq, after = rest.partition("=")
        name, after = name.strip(), ("=" + after) if eq else ""
    if after.startswith("="):
        return name, True, after[1:].strip()
    return name, False, ""


def read_expr(lines, i, inline, base):
    """Collect a (possibly multi-line) expression. Continuation lines have indent > base."""
    if inline.startswith("```"):
        first = inline[3:]
        if first.rstrip().endswith("```") and first.strip() != "":
            return first.rstrip()[:-3].strip(), i
        parts = [first] if first.strip() else []
        while i < len(lines):
            line = lines[i]
            i += 1
            if line.strip().endswith("```"):
                parts.append(line.rstrip()[:-3])
                break
            parts.append(line)
        return textwrap.dedent("\n".join(parts)).strip(), i

    cont = []
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            j = i
            while j < len(lines) and not lines[j].strip():
                j += 1
            if j < len(lines) and indent_of(lines[j]) > base:
                cont.extend([""] * (j - i))
                i = j
                continue
            break
        if indent_of(line) > base:
            cont.append(line.replace("\t", "    "))
            i += 1
        else:
            break
    body = textwrap.dedent("\n".join(cont)).strip()
    return "\n".join(x for x in (inline, body) if x).strip(), i


PROP_RE = re.compile(r"^([A-Za-z_]\w*)\s*(:|=)\s*(.*)$")
FLAG_RE = re.compile(r"^[A-Za-z_]\w*$")


def parse_tmdl(text):
    root = TNode("root", "", -1)
    stack = [root]
    lines = text.splitlines()
    i, pending = 0, []
    while i < len(lines):
        raw = lines[i]
        s = raw.strip()
        if not s:
            i += 1
            continue
        ind = indent_of(raw)
        if s.startswith("///"):
            pending.append(s[3:].strip())
            i += 1
            continue
        if s.startswith("//"):
            i += 1
            continue
        while stack[-1].indent >= ind:
            stack.pop()
        parent = stack[-1]
        kw, _, rest = s.partition(" ")
        nameless = kw in ("calculationGroup", "refreshPolicy", "formatStringDefinition") and not rest
        if nameless:
            node = TNode(kw, "", ind, parent)
            parent.children.append(node)
            stack.append(node)
            pending = []
            i += 1
            continue
        if kw == "formatStringDefinition" and rest.lstrip().startswith("="):
            parent.props[kw], i = read_expr(lines, i + 1, rest.lstrip()[1:].strip(), ind)
            pending = []
            continue
        if kw in OBJECT_KEYWORDS and rest and not rest.lstrip().startswith(("=", ":")):
            name, has_eq, inline = split_name(rest)
            node = TNode(kw, name, ind, parent)
            node.desc = "\n".join(pending)
            pending = []
            parent.children.append(node)
            stack.append(node)
            i += 1
            if has_eq:
                node.expr, i = read_expr(lines, i, inline, ind + 1)
            continue
        pending = []
        m = PROP_RE.match(s)
        if m:
            key, sep, val = m.groups()
            i += 1
            if sep == ":":
                parent.props[key] = val.strip()
            else:
                parent.props[key], i = read_expr(lines, i, val.strip(), ind)
            continue
        if FLAG_RE.match(s):
            parent.props[s] = True
        i += 1
    return root


def iter_nodes(node, kind):
    for c in node.children:
        if c.kind == kind:
            yield c
        yield from iter_nodes(c, kind)


def split_table_col(s):
    s = (s or "").strip()
    if s.startswith("'"):
        j, buf = 1, []
        while j < len(s):
            if s[j] == "'":
                if j + 1 < len(s) and s[j + 1] == "'":
                    buf.append("'")
                    j += 2
                    continue
                break
            buf.append(s[j])
            j += 1
        return "".join(buf), unquote(s[j + 2:])
    table, _, col = s.partition(".")
    return table, unquote(col)


def flag(props, key):
    v = props.get(key)
    return v is True or str(v).lower() == "true"


def parse_model_tmdl(model, defn, R):
    counts = defaultdict(int)
    for f in sorted(defn.rglob("*.tmdl")):
        if "cultures" in f.parts:  # linguistic metadata, not useful here
            continue
        try:
            root = parse_tmdl(read_text(f))
        except Exception as e:  # noqa: BLE001
            warn(f"Could not parse {f}: {e}")
            continue

        for t in iter_nodes(root, "table"):
            parts = t.kids("partition")
            calc_group = t.kids("calculationGroup")
            R["tables"].append({
                "model": model, "table": t.name, "description": t.desc,
                "hidden": flag(t.props, "isHidden"),
                "table_type": ("Calculation group" if calc_group else
                               "Calculated table" if any((p.expr or "").lower() == "calculated" for p in parts)
                               else "Data table"),
                "storage_mode": parts[0].props.get("mode", "") if parts else "",
                "columns": len(t.kids("column")), "measures": len(t.kids("measure")),
                "data_category": t.props.get("dataCategory", ""),
            })
            counts["tables"] += 1
            for c in t.kids("column"):
                R["columns"].append({
                    "model": model, "table": t.name, "column": c.name,
                    "data_type": c.props.get("dataType", ""),
                    "calculated": c.expr is not None,
                    "hidden": flag(c.props, "isHidden"),
                    "format_string": c.props.get("formatString", ""),
                    "display_folder": c.props.get("displayFolder", ""),
                    "source_column": c.props.get("sourceColumn", ""),
                    "summarize_by": c.props.get("summarizeBy", ""),
                    "sort_by_column": c.props.get("sortByColumn", ""),
                    "data_category": c.props.get("dataCategory", ""),
                    "is_key": flag(c.props, "isKey"),
                    "description": c.desc, "expression": c.expr or "",
                })
                counts["columns"] += 1
            for m in t.kids("measure"):
                fsd = m.kids("formatStringDefinition")
                R["measures"].append({
                    "model": model, "table": t.name, "measure": m.name,
                    "expression": m.expr or "",
                    "format_string": m.props.get("formatString", "")
                    or m.props.get("formatStringDefinition", "")
                    or (fsd[0].expr if fsd else ""),
                    "display_folder": m.props.get("displayFolder", ""),
                    "hidden": flag(m.props, "isHidden"), "description": m.desc,
                    "defined_in": "Semantic model",
                })
                counts["measures"] += 1
            for p in parts:
                R["partitions"].append({
                    "model": model, "table": t.name, "partition": p.name,
                    "kind": p.expr or "", "mode": p.props.get("mode", ""),
                    "source": next((p.props[k] for k in ("source", "query") if isinstance(p.props.get(k), str)), ""),
                    "data_source": unquote(str(p.props.get("dataSource", ""))),
                    "entity_name": unquote(str(p.props.get("entityName", ""))),
                    "schema_name": unquote(str(p.props.get("schemaName", ""))),
                    "expression_source": unquote(str(p.props.get("expressionSource", ""))),
                })
            for h in t.kids("hierarchy"):
                R["hierarchies"].append({
                    "model": model, "table": t.name, "hierarchy": h.name,
                    "levels": " > ".join(f"{lv.name} [{lv.props.get('column', '')}]" for lv in h.kids("level")),
                    "hidden": flag(h.props, "isHidden"),
                })
            for cg in calc_group:
                for ci in cg.kids("calculationItem"):
                    fsd = ci.kids("formatStringDefinition")
                    R["calc_items"].append({
                        "model": model, "table": t.name, "item": ci.name,
                        "ordinal": ci.props.get("ordinal", ""), "expression": ci.expr or "",
                        "format_string_expression": ci.props.get("formatStringDefinition", "")
                        or (fsd[0].expr if fsd else ""),
                        "description": ci.desc,
                    })

        for r in iter_nodes(root, "relationship"):
            ft, fc = split_table_col(r.props.get("fromColumn", ""))
            tt, tc = split_table_col(r.props.get("toColumn", ""))
            R["relationships"].append({
                "model": model, "from_table": ft, "from_column": fc,
                "to_table": tt, "to_column": tc,
                "cardinality": f"{r.props.get('fromCardinality', 'many')}-to-{r.props.get('toCardinality', 'one')}",
                "cross_filter": r.props.get("crossFilteringBehavior", "oneDirection"),
                "active": str(r.props.get("isActive", "true")).lower() != "false",
                "security_filtering": r.props.get("securityFilteringBehavior", ""),
                "relationship_id": r.name,
            })
            counts["relationships"] += 1

        for ro in iter_nodes(root, "role"):
            perms = ro.kids("tablePermission")
            if not perms:
                R["roles"].append({"model": model, "role": ro.name,
                                   "permission": ro.props.get("modelPermission", ""),
                                   "table": "", "filter_expression": ""})
            for tp in perms:
                R["roles"].append({"model": model, "role": ro.name,
                                   "permission": ro.props.get("modelPermission", ""),
                                   "table": tp.name, "filter_expression": tp.expr or ""})

        for ex in root.kids("expression"):
            R["expressions"].append({
                "model": model, "name": ex.name, "kind": ex.props.get("kind", ""),
                "query_group": ex.props.get("queryGroup", ""),
                "description": ex.desc, "expression": ex.expr or "",
            })
        for ds in iter_nodes(root, "dataSource"):  # legacy (provider) data sources
            R["data_sources"].append({"model": model, "name": ds.name,
                                      "connection_string": str(ds.props.get("connectionString", "")),
                                      "provider": str(ds.props.get("provider", ""))})
        for fn in iter_nodes(root, "function"):   # DAX user-defined functions
            R["udfs"].append({"model": model, "name": fn.name, "expression": fn.expr or ""})
    return counts


def parse_model_bim(model, bim, R):
    m = load_json(bim).get("model", {})
    j = lambda x: "\n".join(x) if isinstance(x, list) else (x or "")  # noqa: E731
    counts = defaultdict(int)
    for t in m.get("tables", []) or []:
        parts = t.get("partitions", []) or []
        R["tables"].append({
            "model": model, "table": t.get("name"), "description": j(t.get("description")),
            "hidden": bool(t.get("isHidden")),
            "table_type": ("Calculation group" if t.get("calculationGroup") else
                           "Calculated table" if any((p.get("source") or {}).get("type") == "calculated" for p in parts)
                           else "Data table"),
            "storage_mode": parts[0].get("mode", "") if parts else "",
            "columns": len(t.get("columns", []) or []), "measures": len(t.get("measures", []) or []),
            "data_category": t.get("dataCategory", ""),
        })
        counts["tables"] += 1
        for c in t.get("columns", []) or []:
            if c.get("type") == "rowNumber":
                continue
            R["columns"].append({
                "model": model, "table": t.get("name"), "column": c.get("name"),
                "data_type": c.get("dataType", ""), "calculated": c.get("type") == "calculated",
                "hidden": bool(c.get("isHidden")), "format_string": c.get("formatString", ""),
                "display_folder": c.get("displayFolder", ""), "source_column": c.get("sourceColumn", ""),
                "summarize_by": c.get("summarizeBy", ""), "sort_by_column": c.get("sortByColumn", ""),
                "data_category": c.get("dataCategory", ""), "is_key": bool(c.get("isKey")),
                "description": j(c.get("description")), "expression": j(c.get("expression")),
            })
            counts["columns"] += 1
        for ms in t.get("measures", []) or []:
            R["measures"].append({
                "model": model, "table": t.get("name"), "measure": ms.get("name"),
                "expression": j(ms.get("expression")),
                "format_string": ms.get("formatString", "")
                or j((ms.get("formatStringDefinition") or {}).get("expression")),
                "display_folder": ms.get("displayFolder", ""), "hidden": bool(ms.get("isHidden")),
                "description": j(ms.get("description")), "defined_in": "Semantic model",
            })
            counts["measures"] += 1
        for p in parts:
            src = p.get("source") or {}
            R["partitions"].append({
                "model": model, "table": t.get("name"), "partition": p.get("name"),
                "kind": src.get("type", ""), "mode": p.get("mode", ""),
                "source": j(src.get("expression") or src.get("query")),
                "data_source": src.get("dataSource", ""), "entity_name": src.get("entityName", ""),
                "schema_name": src.get("schemaName", ""), "expression_source": src.get("expressionSource", ""),
            })
        for h in t.get("hierarchies", []) or []:
            R["hierarchies"].append({
                "model": model, "table": t.get("name"), "hierarchy": h.get("name"),
                "levels": " > ".join(f"{lv.get('name')} [{lv.get('column')}]" for lv in h.get("levels", []) or []),
                "hidden": bool(h.get("isHidden")),
            })
        for ci in (t.get("calculationGroup") or {}).get("calculationItems", []) or []:
            R["calc_items"].append({
                "model": model, "table": t.get("name"), "item": ci.get("name"),
                "ordinal": ci.get("ordinal", ""), "expression": j(ci.get("expression")),
                "format_string_expression": j((ci.get("formatStringDefinition") or {}).get("expression")),
                "description": j(ci.get("description")),
            })
    for r in m.get("relationships", []) or []:
        R["relationships"].append({
            "model": model, "from_table": r.get("fromTable"), "from_column": r.get("fromColumn"),
            "to_table": r.get("toTable"), "to_column": r.get("toColumn"),
            "cardinality": f"{r.get('fromCardinality', 'many')}-to-{r.get('toCardinality', 'one')}",
            "cross_filter": r.get("crossFilteringBehavior", "oneDirection"),
            "active": r.get("isActive", True) is not False,
            "security_filtering": r.get("securityFilteringBehavior", ""),
            "relationship_id": r.get("name"),
        })
        counts["relationships"] += 1
    for ro in m.get("roles", []) or []:
        tps = ro.get("tablePermissions", []) or [{}]
        for tp in tps:
            R["roles"].append({"model": model, "role": ro.get("name"),
                               "permission": ro.get("modelPermission", ""),
                               "table": tp.get("name", ""),
                               "filter_expression": j(tp.get("filterExpression"))})
    for ex in m.get("expressions", []) or []:
        R["expressions"].append({
            "model": model, "name": ex.get("name"), "kind": ex.get("kind", ""),
            "query_group": ex.get("queryGroup", ""), "description": j(ex.get("description")),
            "expression": j(ex.get("expression")),
        })
    for ds in m.get("dataSources", []) or []:
        R["data_sources"].append({"model": model, "name": ds.get("name", ""),
                                  "connection_string": ds.get("connectionString", "")
                                  or json.dumps(ds.get("connectionDetails") or {}),
                                  "provider": ds.get("provider", "")})
    for fn in m.get("functions", []) or []:
        R["udfs"].append({"model": model, "name": fn.get("name"), "expression": j(fn.get("expression"))})
    return counts


def model_name(mdir):
    for suffix in (".SemanticModel", ".Dataset"):
        if mdir.name.endswith(suffix):
            return mdir.name[:-len(suffix)]
    return mdir.name


def parse_model(mdir, R, name=None):
    model = name or model_name(mdir)
    print(f"Semantic model: {model}")
    defn = mdir / "definition"
    if defn.exists() and any(defn.rglob("*.tmdl")):
        fmt, counts = "TMDL", parse_model_tmdl(model, defn, R)
    elif (mdir / "model.bim").exists():
        fmt, counts = "model.bim (TMSL)", parse_model_bim(model, mdir / "model.bim", R)
    else:
        warn(f"No TMDL or model.bim found in {mdir}")
        fmt, counts = "unknown", {}
    R["overview"].append({"type": "Semantic model", "name": model, "format": fmt,
                          "tables": counts.get("tables", 0), "columns": counts.get("columns", 0),
                          "measures": counts.get("measures", 0),
                          "relationships": counts.get("relationships", 0), "source_file": str(mdir)})


# ===========================================================================
# PART 4 - PBIX READER (no conversion needed)
# ===========================================================================
# A .pbix is a zip file:
#   Report/Layout or Report/definition/...  -> the report (same JSON as PBIP, read by Part 2)
#   DataModel                                -> compressed model; decoded with the free
#                                               'pbixray' library (pip install pbixray)
# Live-connected reports have no DataModel; only the report side can be documented.

PBIX_DATATYPE = {2: "string", 6: "int64", 8: "double", 9: "dateTime", 10: "decimal",
                 11: "boolean", 17: "binary", 19: "unknown", 20: "variant"}
PBIX_SUMMARIZE = {1: "default", 2: "none", 3: "sum", 4: "min", 5: "max", 6: "count",
                  7: "average", 8: "distinctCount"}
PBIX_PART_KIND = {1: "query", 2: "calculated", 3: "none", 4: "m", 5: "entity",
                  6: "policyRange", 7: "calculationGroup", 8: "inferred"}
PBIX_MODE = {0: "import", 1: "directQuery", 2: "default", 3: "push", 4: "dual", 5: "directLake"}
PBIX_CARD = {1: "one", 2: "many"}
PBIX_XFILTER = {1: "oneDirection", 2: "bothDirections", 3: "automatic"}
PBIX_SECFILTER = {1: "oneDirection", 2: "bothDirections", 3: "none"}
PBIX_PERMISSION = {1: "none", 2: "read", 3: "readRefresh", 4: "refresh", 5: "administrator"}
AUTO_DATE_PREFIXES = ("LocalDateTable_", "DateTableTemplate_")


def _clean(v):
    """None / NaN -> '' ; numpy numbers -> python numbers."""
    if v is None:
        return ""
    if isinstance(v, float) and v != v:
        return ""
    if hasattr(v, "item"):
        try:
            return v.item()
        except Exception:  # noqa: BLE001
            return v
    return v


def _int(v, default=0):
    v = _clean(v)
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _records(db, table):
    """All rows of one raw metadata table as dicts ([] if the table doesn't exist in this file version)."""
    try:
        df = db.query(f"SELECT * FROM [{table}]")
    except Exception:  # noqa: BLE001
        return []
    if df is None or not len(df):
        return []
    return [{k: _clean(v) for k, v in row.items()} for row in df.to_dict("records")]


def _safe_extract(z, members, dest):
    dest = Path(dest).resolve()
    for m in members:
        target = (dest / m).resolve()
        if dest not in target.parents:          # ignore zip entries that try to escape the folder
            continue
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(z.read(m))


def parse_report_pbix(path, name, R):
    """Report side of a .pbix. Returns 'embedded', 'live' or 'none' (where the model is)."""
    import tempfile
    import zipfile
    print(f"Report: {name}  ({Path(path).name})")
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        warn(f"{path} is not a valid .pbix (zip) file - skipped")
        return "none"
    with z:
        names = z.namelist()
        has_model = "DataModel" in names
        conn = ""
        if "Connections" in names:
            try:
                cj = json.loads(z.read("Connections").decode("utf-8-sig"))
                c = (cj.get("Connections") or [{}])[0]
                conn = c.get("ConnectionString", "") or c.get("PbiModelDatabaseName", "")
            except Exception:  # noqa: BLE001
                conn = "(connection info unreadable)"
        if any(n.startswith("Report/definition/") for n in names):
            with tempfile.TemporaryDirectory() as tmp:
                _safe_extract(z, [n for n in names if n.startswith("Report/definition/") and not n.endswith("/")], tmp)
                info = parse_report_pbir(name, Path(tmp) / "Report" / "definition", R)
            fmt = "PBIX (PBIR report)"
        elif "Report/Layout" in names:
            raw = z.read("Report/Layout")
            try:
                text = raw.decode("utf-16-le")
            except UnicodeDecodeError:
                text = raw.decode("utf-8", errors="replace")
            try:
                rep = json.loads(text.lstrip("﻿"))
            except json.JSONDecodeError as e:
                warn(f"Could not read the report layout in {path}: {e}")
                rep = {}
            info = parse_report_legacy(name, rep, R)
            fmt = "PBIX (legacy layout)"
        else:
            warn(f"No report layout found in {path}")
            info, fmt = {"theme": "", "pages": 0, "visuals": 0}, "PBIX (no report)"
    where = "embedded" if has_model else ("live" if conn else "none")
    R["overview"].append({
        "type": "Report", "name": name, "format": fmt,
        "semantic_model": "(embedded in the .pbix)" if has_model else (f"Live connection: {conn}" if conn else ""),
        "theme": info["theme"], "pages": info["pages"], "visuals": info["visuals"], "source_file": str(path)})
    return where


def parse_model_pbix(path, name, R):
    """Model side of a .pbix (needs pbixray). Returns True if the model was read."""
    try:
        from pbixray import PBIXRay
    except ImportError:
        warn("Install the free 'pbixray' library to read models inside .pbix files:  pip install pbixray  "
             "(the report side was still documented)")
        return False
    print(f"Semantic model: {name}  (embedded in {Path(path).name})")
    try:
        px = PBIXRay(str(path))
    except Exception as e:  # noqa: BLE001
        warn(f"pbixray could not open the model in {path}: {type(e).__name__}: {e}")
        return False
    db = getattr(getattr(getattr(px, "_metadata", None), "source", None), "_db", None)
    if db is None or not hasattr(db, "query"):
        counts = _parse_model_pbix_simple(px, name, R)
        fmt = "PBIX (embedded model, basic)"
    else:
        counts = _parse_model_pbix_raw(db, name, R)
        fmt = "PBIX (embedded model)"
    try:
        px.close()
    except Exception:  # noqa: BLE001
        pass
    R["overview"].append({"type": "Semantic model", "name": name, "format": fmt,
                          "tables": counts["tables"], "columns": counts["columns"],
                          "measures": counts["measures"], "relationships": counts["relationships"],
                          "source_file": str(path)})
    return True


def _parse_model_pbix_raw(db, model, R):
    """Full detail straight from the model's metadata tables (same fields as TMDL)."""
    counts = defaultdict(int)
    tables = _records(db, "Table")
    skip = {t["ID"] for t in tables
            if str(t.get("Name", "")).startswith(AUTO_DATE_PREFIXES)    # hidden auto date/time tables
            or _int(t.get("SystemFlags")) & 1                           # engine-internal H$ / R$ / U$ tables
            or re.match(r"^[HRU]\$", str(t.get("Name", "")))}
    tname = {t["ID"]: t["Name"] for t in tables}
    cols = _records(db, "Column")
    cname = {c["ID"]: (c.get("ExplicitName") or c.get("InferredName") or "") for c in cols}
    ctable = {c["ID"]: c.get("TableID") for c in cols}
    parts = _records(db, "Partition")
    fsd = {f["ID"]: f.get("Expression", "") for f in _records(db, "FormatStringDefinition")}
    ds_name = {}
    for ds in _records(db, "DataSource"):              # legacy (provider) data sources
        ds_name[_int(ds.get("ID"))] = ds.get("Name", "")
        cs = str(ds.get("ConnectionString", ""))
        if re.fullmatch(r"[A-Za-z0-9+/=\s]{200,}", cs):   # Power BI encrypts these in older files
            cs = "(encrypted by Power BI - open and re-save the file in a current Power BI Desktop)"
        R["data_sources"].append({"model": model, "name": ds.get("Name", ""), "connection_string": cs,
                                  "provider": ds.get("Provider", "")})
    parts_by_table = defaultdict(list)
    for p in parts:
        parts_by_table[p.get("TableID")].append(p)

    cols_by_table = defaultdict(list)
    for c in cols:
        if _int(c.get("Type")) != 3 and not _int(c.get("SystemFlags")) & 1:   # skip RowNumber / internal columns
            cols_by_table[c.get("TableID")].append(c)
    measures = _records(db, "Measure")
    meas_by_table = defaultdict(list)
    for m in measures:
        meas_by_table[m.get("TableID")].append(m)

    for t in tables:
        tid = t["ID"]
        if tid in skip:
            continue
        tparts = parts_by_table.get(tid, [])
        kinds = {_int(p.get("Type")) for p in tparts}
        R["tables"].append({
            "model": model, "table": t["Name"], "description": t.get("Description", ""),
            "hidden": bool(_int(t.get("IsHidden"))),
            "table_type": ("Calculation group" if _int(t.get("CalculationGroupID")) or 7 in kinds else
                           "Calculated table" if 2 in kinds else "Data table"),
            "storage_mode": PBIX_MODE.get(_int(tparts[0].get("Mode"), -1), "") if tparts else "",
            "columns": len(cols_by_table.get(tid, [])), "measures": len(meas_by_table.get(tid, [])),
            "data_category": t.get("DataCategory", ""),
        })
        counts["tables"] += 1
        for c in cols_by_table.get(tid, []):
            dt = _int(c.get("ExplicitDataType"), 1)
            if dt == 1:                                     # 1 = automatic -> use the inferred type
                dt = _int(c.get("InferredDataType"), 1)
            sort_id = _int(c.get("SortByColumnID"))
            R["columns"].append({
                "model": model, "table": t["Name"], "column": cname[c["ID"]],
                "data_type": PBIX_DATATYPE.get(dt, str(dt)),
                "calculated": _int(c.get("Type")) == 2,
                "hidden": bool(_int(c.get("IsHidden"))),
                "format_string": c.get("FormatString", ""), "display_folder": c.get("DisplayFolder", ""),
                "source_column": c.get("SourceColumn", ""),
                "summarize_by": PBIX_SUMMARIZE.get(_int(c.get("SummarizeBy")), ""),
                "sort_by_column": cname.get(sort_id, "") if sort_id else "",
                "data_category": c.get("DataCategory", ""), "is_key": bool(_int(c.get("IsKey"))),
                "description": c.get("Description", ""),
                "expression": c.get("Expression", "") if _int(c.get("Type")) == 2 else "",
            })
            counts["columns"] += 1
        for m in meas_by_table.get(tid, []):
            R["measures"].append({
                "model": model, "table": t["Name"], "measure": m.get("Name", ""),
                "expression": m.get("Expression", ""),
                "format_string": m.get("FormatString", "") or fsd.get(_int(m.get("FormatStringDefinitionID")), ""),
                "display_folder": m.get("DisplayFolder", ""), "hidden": bool(_int(m.get("IsHidden"))),
                "description": m.get("Description", ""), "defined_in": "Semantic model",
            })
            counts["measures"] += 1
        for p in tparts:
            kind = PBIX_PART_KIND.get(_int(p.get("Type")), "")
            R["partitions"].append({
                "model": model, "table": t["Name"], "partition": p.get("Name", ""), "kind": kind,
                "mode": PBIX_MODE.get(_int(p.get("Mode"), -1), ""),
                "source": p.get("QueryDefinition", ""),
                "data_source": ds_name.get(_int(p.get("DataSourceID")), ""),
                "entity_name": "", "schema_name": "", "expression_source": "",
            })

    levels_by_h = defaultdict(list)
    for lv in _records(db, "Level"):
        levels_by_h[lv.get("HierarchyID")].append(lv)
    for h in _records(db, "Hierarchy"):
        if h.get("TableID") in skip:
            continue
        lv = sorted(levels_by_h.get(h["ID"], []), key=lambda x: _int(x.get("Ordinal")))
        R["hierarchies"].append({
            "model": model, "table": tname.get(h.get("TableID"), ""), "hierarchy": h.get("Name", ""),
            "levels": " > ".join(f"{x.get('Name')} [{cname.get(x.get('ColumnID'), '')}]" for x in lv),
            "hidden": bool(_int(h.get("IsHidden"))),
        })

    cg_table = {t.get("CalculationGroupID"): t for t in tables if _int(t.get("CalculationGroupID"))}
    for cg in _records(db, "CalculationGroup"):        # newer files link group -> table here
        if cg.get("TableID") in tname:
            cg_table.setdefault(cg["ID"], {"Name": tname[cg["TableID"]]})
    for ci in sorted(_records(db, "CalculationItem"), key=lambda x: _int(x.get("Ordinal"))):
        t = cg_table.get(ci.get("CalculationGroupID"), {})
        R["calc_items"].append({
            "model": model, "table": t.get("Name", ""), "item": ci.get("Name", ""),
            "ordinal": ci.get("Ordinal", ""), "expression": ci.get("Expression", ""),
            "format_string_expression": fsd.get(_int(ci.get("FormatStringDefinitionID")), ""),
            "description": ci.get("Description", ""),
        })

    for r in _records(db, "Relationship"):
        fc, tc = r.get("FromColumnID"), r.get("ToColumnID")
        if ctable.get(fc) in skip or ctable.get(tc) in skip:
            continue                                        # links to hidden auto date tables
        R["relationships"].append({
            "model": model, "from_table": tname.get(ctable.get(fc), ""), "from_column": cname.get(fc, ""),
            "to_table": tname.get(ctable.get(tc), ""), "to_column": cname.get(tc, ""),
            "cardinality": f"{PBIX_CARD.get(_int(r.get('FromCardinality')), 'many')}-to-"
                           f"{PBIX_CARD.get(_int(r.get('ToCardinality')), 'one')}",
            "cross_filter": PBIX_XFILTER.get(_int(r.get("CrossFilteringBehavior")), "oneDirection"),
            "active": bool(_int(r.get("IsActive"), 1)),
            "security_filtering": PBIX_SECFILTER.get(_int(r.get("SecurityFilteringBehavior")), ""),
            "relationship_id": r.get("Name", ""),
        })
        counts["relationships"] += 1

    perms = defaultdict(list)
    for tp in _records(db, "TablePermission"):
        perms[tp.get("RoleID")].append(tp)
    for ro in _records(db, "Role"):
        perm = PBIX_PERMISSION.get(_int(ro.get("ModelPermission")), "")
        rows = perms.get(ro["ID"]) or [{}]
        for tp in rows:
            R["roles"].append({"model": model, "role": ro.get("Name", ""), "permission": perm,
                               "table": tname.get(tp.get("TableID"), ""),
                               "filter_expression": tp.get("FilterExpression", "")})

    for ex in _records(db, "Expression"):
        R["expressions"].append({
            "model": model, "name": ex.get("Name", ""), "kind": {0: "m", 1: "dax"}.get(_int(ex.get("Kind")), ""),
            "query_group": "", "description": ex.get("Description", ""), "expression": ex.get("Expression", ""),
        })
    for fn in _records(db, "Function"):
        R["udfs"].append({"model": model, "name": fn.get("Name", ""), "expression": fn.get("Expression", "")})
    return counts


def _parse_model_pbix_simple(px, model, R):
    """Fallback using pbixray's public tables only (no hidden flags / format strings)."""
    counts = defaultdict(int)

    def recs(attr):
        try:
            df = getattr(px, attr)
            return [{k: _clean(v) for k, v in r.items()} for r in df.to_dict("records")] if len(df) else []
        except Exception:  # noqa: BLE001
            return []
    calc_cols = {(c["TableName"], c["ColumnName"]): c["Expression"] for c in recs("dax_columns")}
    calc_tables = {t["TableName"]: t["Expression"] for t in recs("dax_tables")}
    schema = [s for s in recs("schema") if not str(s["TableName"]).startswith(AUTO_DATE_PREFIXES)]
    measures = recs("dax_measures")
    for tbl in sorted({s["TableName"] for s in schema} | {m["TableName"] for m in measures}):
        R["tables"].append({"model": model, "table": tbl, "description": "", "hidden": False,
                            "table_type": "Calculated table" if tbl in calc_tables else "Data table",
                            "storage_mode": "", "columns": sum(1 for s in schema if s["TableName"] == tbl),
                            "measures": sum(1 for m in measures if m["TableName"] == tbl), "data_category": ""})
        counts["tables"] += 1
    for s in schema:
        expr = calc_cols.get((s["TableName"], s["ColumnName"]), "")
        R["columns"].append({"model": model, "table": s["TableName"], "column": s["ColumnName"],
                             "data_type": s.get("PandasDataType", ""), "calculated": bool(expr), "hidden": False,
                             "format_string": "", "display_folder": "", "source_column": "", "summarize_by": "",
                             "sort_by_column": "", "data_category": "", "is_key": False, "description": "",
                             "expression": expr})
        counts["columns"] += 1
    for m in measures:
        R["measures"].append({"model": model, "table": m["TableName"], "measure": m["Name"],
                              "expression": m["Expression"], "format_string": "",
                              "display_folder": m.get("DisplayFolder", ""), "hidden": False,
                              "description": m.get("Description", ""), "defined_in": "Semantic model"})
        counts["measures"] += 1
    for t, e in calc_tables.items():
        R["partitions"].append({"model": model, "table": t, "partition": t, "kind": "calculated", "mode": "", "source": e})
    for q in recs("power_query"):
        R["partitions"].append({"model": model, "table": q["TableName"], "partition": q["TableName"],
                                "kind": "m", "mode": "", "source": q["Expression"]})
    card = {"M": "many", "1": "one"}
    for r in recs("relationships"):
        if str(r["ToTableName"]).startswith(AUTO_DATE_PREFIXES):
            continue
        a, _, b = str(r.get("Cardinality", "M:1")).partition(":")
        R["relationships"].append({"model": model, "from_table": r["FromTableName"], "from_column": r["FromColumnName"],
                                   "to_table": r["ToTableName"], "to_column": r["ToColumnName"],
                                   "cardinality": f"{card.get(a, 'many')}-to-{card.get(b, 'one')}",
                                   "cross_filter": "bothDirections" if r.get("CrossFilteringBehavior") == "Both" else "oneDirection",
                                   "active": bool(_int(r.get("IsActive"), 1)), "security_filtering": "",
                                   "relationship_id": ""})
        counts["relationships"] += 1
    for r in recs("rls"):
        R["roles"].append({"model": model, "role": r.get("RoleName", ""), "permission": "read",
                           "table": r.get("TableName", ""), "filter_expression": r.get("FilterExpression", "")})
    return counts


# ===========================================================================
# PART 5 - POWER BI SERVICE READER (REST API - works with Pro, no Fabric needed)
# ===========================================================================
# Sign-in, in order of preference:
#   1. PBI_ACCESS_TOKEN env var  - paste a token from PowerShell (no Azure app registration needed):
#        Install-Module MicrosoftPowerBIMgmt ; Connect-PowerBIServiceAccount
#        (Get-PowerBIAccessToken).Authorization            -> copy the "Bearer eyJ..." value
#   2. PBI_CLIENT_ID (+ PBI_TENANT_ID)                      - your own sign-in via a device code
#   3. PBI_CLIENT_ID + PBI_CLIENT_SECRET + PBI_TENANT_ID    - service principal, for scheduled runs
PBI_API = "https://api.powerbi.com/v1.0/myorg"
PBI_SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]
GUID_RE = re.compile(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}")


def read_pbix_ids(path):
    """Service ids stored in a .pbix: the model it was published as, or the model it connects to live."""
    import zipfile
    out = {"dataset_id": "", "report_id": "", "live_dataset_id": ""}
    try:
        with zipfile.ZipFile(path) as z:
            if "Connections" not in z.namelist():
                return out
            cj = json.loads(z.read("Connections").decode("utf-8-sig"))
    except Exception:  # noqa: BLE001
        return out
    ra = (cj.get("RemoteArtifacts") or [{}])[0]
    out["dataset_id"] = (ra.get("DatasetId") or "").lower()
    out["report_id"] = (ra.get("ReportId") or "").lower()
    for c in cj.get("Connections") or []:
        cand = c.get("PbiModelDatabaseName") or ""
        if not GUID_RE.fullmatch(cand):
            m = GUID_RE.search(c.get("ConnectionString", "") or "")
            cand = m.group(0) if m else ""
        if cand:
            out["live_dataset_id"] = cand.lower()
            break
    return out


def service_token_provider(tenant=None, client_id=None, cache_file=None):
    """Returns get_token(force_refresh=False) -> access token string."""
    import os
    token = os.environ.get("PBI_ACCESS_TOKEN", "").strip()
    if token:
        token = token[7:].strip() if token.lower().startswith("bearer ") else token
        print("Power BI sign-in: using the token in PBI_ACCESS_TOKEN (valid about 1 hour)")
        return lambda force=False: token
    tenant = tenant or os.environ.get("PBI_TENANT_ID") or "organizations"
    client_id = client_id or os.environ.get("PBI_CLIENT_ID")
    secret = os.environ.get("PBI_CLIENT_SECRET")
    if not client_id:
        raise SystemExit(
            "No Power BI sign-in configured. Either:\n"
            "  a) paste a token:  set PBI_ACCESS_TOKEN (see 'Get-PowerBIAccessToken' in the MicrosoftPowerBIMgmt "
            "PowerShell module), or\n"
            "  b) set PBI_CLIENT_ID (and PBI_TENANT_ID) to an Entra app registration - add PBI_CLIENT_SECRET to sign in "
            "as a service principal.")
    try:
        import msal
    except ImportError:
        raise SystemExit("Signing in needs the msal library:  pip install msal requests")
    authority = f"https://login.microsoftonline.com/{tenant}"
    if secret:
        if tenant == "organizations":
            raise SystemExit("A service principal needs PBI_TENANT_ID as well.")
        app = msal.ConfidentialClientApplication(client_id, authority=authority, client_credential=secret)
        print("Power BI sign-in: service principal")

        def get_sp(force=False):
            res = app.acquire_token_for_client(scopes=PBI_SCOPE)
            if "access_token" not in res:
                raise SystemExit(f"Sign-in failed: {res.get('error')}: {res.get('error_description')}")
            return res["access_token"]
        return get_sp
    cache = msal.SerializableTokenCache()
    cache_path = Path(cache_file or Path.home() / ".pbi_analyser_token_cache.json")
    if cache_path.exists():
        try:
            cache.deserialize(cache_path.read_text())
        except Exception:  # noqa: BLE001
            pass
    app = msal.PublicClientApplication(client_id, authority=authority, token_cache=cache)

    def get_user(force=False):
        res = None
        accounts = app.get_accounts()
        if accounts:
            res = app.acquire_token_silent(PBI_SCOPE, account=accounts[0], force_refresh=force)
        if not res:
            flow = app.initiate_device_flow(scopes=PBI_SCOPE)
            if "user_code" not in flow:
                raise SystemExit(f"Could not start sign-in: {flow.get('error_description', flow)}")
            print("\n" + flow["message"] + "\n")
            res = app.acquire_token_by_device_flow(flow)
        if "access_token" not in res:
            raise SystemExit(f"Sign-in failed: {res.get('error')}: {res.get('error_description')}")
        if cache.has_state_changed:
            try:
                cache_path.write_text(cache.serialize())
            except OSError:
                pass
        return res["access_token"]
    return get_user


class PowerBIClient:
    """Small Power BI REST client: retries, throttling (429 Retry-After) and token refresh."""

    def __init__(self, get_token, session=None, base=PBI_API, max_wait=120):
        if session is None:
            import requests
            session = requests.Session()
        self.s, self.get_token, self.base, self.max_wait = session, get_token, base, max_wait
        self._token = None

    def call(self, method, path, params=None, json_body=None, stream=False, timeout=300):
        import time
        url = path if path.startswith("http") else self.base + path
        for attempt in range(6):
            if self._token is None:
                self._token = self.get_token()
            r = self.s.request(method, url, params=params, json=json_body, stream=stream, timeout=timeout,
                               headers={"Authorization": f"Bearer {self._token}"})
            if r.status_code == 401 and attempt == 0:
                self._token = self.get_token(True)
                continue
            if r.status_code == 429 or r.status_code >= 500:
                wait = min(int(r.headers.get("Retry-After", 2 ** (attempt + 1)) or 5), self.max_wait)
                print(f"  ... Power BI asked to slow down ({r.status_code}); waiting {wait}s")
                time.sleep(wait)
                continue
            return r
        return r

    def get_json(self, path, params=None):
        r = self.call("GET", path, params=params)
        if r.status_code >= 400:
            raise PowerBIError(r.status_code, _api_error(r), path)
        return r.json() if r.content else {}

    def get_list(self, path, params=None):
        out, data = [], self.get_json(path, params)
        out.extend(data.get("value", []))
        nxt = data.get("@odata.nextLink")
        while nxt:
            data = self.get_json(nxt)
            out.extend(data.get("value", []))
            nxt = data.get("@odata.nextLink")
        return out


class PowerBIError(Exception):
    def __init__(self, status, message, path=""):
        super().__init__(f"{status} {message}")
        self.status, self.message, self.path = status, message, path


def _api_error(r):
    try:
        e = r.json().get("error", {})
        return e.get("message") or e.get("code") or r.text[:200]
    except Exception:  # noqa: BLE001
        return (r.text or "")[:200]


def _safe_filename(name):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")[:120] or "item"


def collect_service(client, workspaces=None, download_dir=None, export=True, admin_scan=False, log=print):
    """Inventory of the Power BI Service: workspaces, semantic models, reports, dashboards, tiles,
    data sources and last refresh. Downloads report .pbix files; with admin_scan, also runs the
    admin scanner to read semantic models that can't be downloaded."""
    from datetime import datetime
    want = [w.lower() for w in (workspaces or [])]
    groups = client.get_list("/groups", params={"$top": 5000})
    if want:
        groups = [g for g in groups if g["name"].lower() in want or g["id"].lower() in want]
        missing = set(want) - {g["name"].lower() for g in groups} - {g["id"].lower() for g in groups}
        for m in sorted(missing):
            warn(f"Workspace '{m}' not found or you don't have access to it")
    log(f"Power BI Service: {len(groups)} workspace(s)")
    out = {"workspaces": [], "datasets": [], "reports": [], "dashboards": [], "tiles": [], "datasources": [],
           "files": [], "errors": [], "scan": None, "download_dir": ""}
    if export:
        download_dir = Path(download_dir or Path.cwd() / f"pbi_service_download_{datetime.now():%Y%m%d_%H%M}")
        download_dir.mkdir(parents=True, exist_ok=True)
        out["download_dir"] = str(download_dir)

    def safe_list(path, what, ws):
        try:
            return client.get_list(path)
        except PowerBIError as e:
            out["errors"].append({"workspace": ws, "item": what, "error": f"{e.status} {e.message}"})
            return []

    for g in groups:
        gid, ws = g["id"], g["name"]
        log(f"  {ws}")
        out["workspaces"].append({"workspace": ws, "workspace_id": gid,
                                  "on_dedicated_capacity": g.get("isOnDedicatedCapacity", False),
                                  "read_only": g.get("isReadOnly", False)})
        for d in safe_list(f"/groups/{gid}/datasets", "semantic models", ws):
            row = {"workspace": ws, "workspace_id": gid, "dataset": d.get("name", ""), "dataset_id": d["id"].lower(),
                   "configured_by": d.get("configuredBy", ""), "created": d.get("createdDate", ""),
                   "is_refreshable": d.get("isRefreshable", ""), "storage_mode": d.get("targetStorageMode", ""),
                   "web_url": d.get("webUrl", ""), "last_refresh_status": "", "last_refresh_end": "",
                   "last_refresh_type": ""}
            if d.get("isRefreshable"):
                try:
                    hist = client.get_list(f"/groups/{gid}/datasets/{d['id']}/refreshes", params={"$top": 1})
                    if hist:
                        row.update(last_refresh_status=hist[0].get("status", ""),
                                   last_refresh_end=hist[0].get("endTime", ""),
                                   last_refresh_type=hist[0].get("refreshType", ""))
                except PowerBIError as e:
                    row["last_refresh_status"] = f"(not readable: {e.status})"
            out["datasets"].append(row)
            try:
                for s in client.get_list(f"/groups/{gid}/datasets/{d['id']}/datasources"):
                    cd = s.get("connectionDetails") or {}
                    out["datasources"].append({
                        "workspace": ws, "dataset": d.get("name", ""), "dataset_id": d["id"].lower(),
                        "datasource_type": s.get("datasourceType", ""), "server": cd.get("server", ""),
                        "database": cd.get("database", ""), "url": cd.get("url", ""), "path": cd.get("path", ""),
                        "kind": cd.get("kind", ""), "account": cd.get("account", ""),
                        "gateway_id": s.get("gatewayId", ""), "datasource_id": s.get("datasourceId", "")})
            except PowerBIError as e:
                out["errors"].append({"workspace": ws, "item": f"data sources of {d.get('name')}",
                                      "error": f"{e.status} {e.message} (needs build/write permission on the model)"})
        for r in safe_list(f"/groups/{gid}/reports", "reports", ws):
            row = {"workspace": ws, "workspace_id": gid, "report": r.get("name", ""), "report_id": r["id"].lower(),
                   "report_type": r.get("reportType", "PowerBIReport"), "dataset_id": (r.get("datasetId") or "").lower(),
                   "dataset_workspace_id": (r.get("datasetWorkspaceId") or gid).lower(),
                   "web_url": r.get("webUrl", ""), "export_status": "", "file": ""}
            if export and row["report_type"] != "PaginatedReport":
                target = download_dir / _safe_filename(ws) / f"{_safe_filename(row['report'])}.pbix"
                target.parent.mkdir(parents=True, exist_ok=True)
                try:
                    resp = client.call("GET", f"/groups/{gid}/reports/{r['id']}/Export",
                                       params={"preferClientRouting": "true"}, stream=True, timeout=900)
                    if resp.status_code >= 400:
                        raise PowerBIError(resp.status_code, _api_error(resp))
                    with open(target, "wb") as fh:
                        for chunk in resp.iter_content(1024 * 1024):
                            fh.write(chunk)
                    row.update(export_status="Downloaded", file=str(target))
                    out["files"].append({"path": str(target), "workspace": ws, "report": row["report"],
                                         "report_id": row["report_id"], "dataset_id": row["dataset_id"]})
                except PowerBIError as e:
                    row["export_status"] = f"Not downloadable: {e.status} {e.message}"
            elif row["report_type"] == "PaginatedReport":
                row["export_status"] = "Paginated report (not analysed)"
            out["reports"].append(row)
        for db in safe_list(f"/groups/{gid}/dashboards", "dashboards", ws):
            out["dashboards"].append({"workspace": ws, "workspace_id": gid, "dashboard": db.get("displayName", ""),
                                      "dashboard_id": db["id"].lower(), "read_only": db.get("isReadOnly", False),
                                      "web_url": db.get("webUrl", "")})
            for t in safe_list(f"/groups/{gid}/dashboards/{db['id']}/tiles", f"tiles of {db.get('displayName')}", ws):
                out["tiles"].append({"workspace": ws, "dashboard": db.get("displayName", ""),
                                     "dashboard_id": db["id"].lower(), "tile": t.get("title") or "(no title)",
                                     "tile_id": t.get("id", ""), "report_id": (t.get("reportId") or "").lower(),
                                     "dataset_id": (t.get("datasetId") or "").lower()})
    if admin_scan:
        out["scan"] = scan_service(client, [g["id"] for g in groups], log)
    return out


def scan_service(client, workspace_ids, log=print):
    """Admin scanner (needs a Power BI / Fabric administrator or an allowed service principal).
    Returns {'datasets': {dataset_id: dataset_json + workspace}, 'reports': {...}, 'datasources': {...}}."""
    import time
    res = {"datasets": {}, "reports": {}, "datasources": {}}
    for i in range(0, len(workspace_ids), 100):
        batch = workspace_ids[i:i + 100]
        r = client.call("POST", "/admin/workspaces/getInfo",
                        params={"lineage": "True", "datasourceDetails": "True", "datasetSchema": "True",
                                "datasetExpressions": "True"}, json_body={"workspaces": batch})
        if r.status_code >= 400:
            warn(f"Admin scan not available ({r.status_code} {_api_error(r)}) - it needs a Power BI administrator "
                 "and the tenant settings for detailed metadata and DAX/mashup expressions")
            return res
        scan_id = r.json()["id"]
        for _ in range(120):
            st = client.get_json(f"/admin/workspaces/scanStatus/{scan_id}")
            if st.get("status") == "Succeeded":
                break
            if st.get("status") == "Failed":
                warn(f"Admin scan {scan_id} failed")
                break
            time.sleep(5)
        data = client.get_json(f"/admin/workspaces/scanResult/{scan_id}")
        for w in data.get("workspaces", []):
            for d in w.get("datasets", []) or []:
                res["datasets"][d["id"].lower()] = dict(d, workspace=w.get("name", ""))
            for rp in w.get("reports", []) or []:
                res["reports"][rp["id"].lower()] = dict(rp, workspace=w.get("name", ""))
        for s in data.get("datasourceInstances", []) or []:
            res["datasources"][s.get("datasourceId", "").lower()] = s
        log(f"  admin scan: {len(res['datasets'])} semantic model(s) read")
    return res


def add_scanned_model(R, model, ds):
    """Semantic model rows from an admin-scan result (tables, columns, measures, M sources, roles)."""
    counts = defaultdict(int)
    for t in ds.get("tables", []) or []:
        cols = [c for c in t.get("columns", []) or [] if not str(c.get("name", "")).startswith("RowNumber-")]
        src = [s.get("expression", "") for s in t.get("source", []) or [] if s.get("expression")]
        is_calc = bool(src) and not any(re.search(r"\blet\b|\w+\.\w+\s*\(", s) for s in src)
        R["tables"].append({"model": model, "table": t["name"], "description": t.get("description", ""),
                            "hidden": bool(t.get("isHidden")), "storage_mode": t.get("storageMode", ""),
                            "table_type": "Calculated table" if is_calc else "Data table",
                            "columns": len(cols), "measures": len(t.get("measures", []) or []), "data_category": ""})
        counts["tables"] += 1
        for c in cols:
            R["columns"].append({"model": model, "table": t["name"], "column": c.get("name", ""),
                                 "data_type": c.get("dataType", ""), "calculated": c.get("columnType") == "Calculated",
                                 "hidden": bool(c.get("isHidden")), "format_string": c.get("formatString", ""),
                                 "display_folder": "", "source_column": "", "summarize_by": c.get("summarizeBy", ""),
                                 "sort_by_column": c.get("sortByColumn", ""), "data_category": c.get("dataCategory", ""),
                                 "is_key": False, "description": c.get("description", ""),
                                 "expression": c.get("expression", "")})
            counts["columns"] += 1
        for m in t.get("measures", []) or []:
            R["measures"].append({"model": model, "table": t["name"], "measure": m.get("name", ""),
                                  "expression": m.get("expression", ""), "format_string": m.get("formatString", ""),
                                  "display_folder": "", "hidden": bool(m.get("isHidden")),
                                  "description": m.get("description", ""), "defined_in": "Semantic model"})
            counts["measures"] += 1
        for s in src:
            R["partitions"].append({"model": model, "table": t["name"], "partition": t["name"],
                                    "kind": "calculated" if is_calc else "m", "mode": "", "source": s,
                                    "data_source": "", "entity_name": "", "schema_name": "", "expression_source": ""})
    for r in ds.get("relationships", []) or []:
        R["relationships"].append({"model": model, "from_table": r.get("fromTable", ""),
                                   "from_column": r.get("fromColumn", ""), "to_table": r.get("toTable", ""),
                                   "to_column": r.get("toColumn", ""), "cardinality": r.get("cardinality", ""),
                                   "cross_filter": r.get("crossFilteringBehavior", ""), "active": True,
                                   "security_filtering": "", "relationship_id": r.get("name", "")})
        counts["relationships"] += 1
    for e in ds.get("expressions", []) or []:
        R["expressions"].append({"model": model, "name": e.get("name", ""), "kind": "m", "query_group": "",
                                 "description": e.get("description", ""), "expression": e.get("expression", "")})
    for ro in ds.get("roles", []) or []:
        for tp in ro.get("tablePermissions", []) or [{}]:
            R["roles"].append({"model": model, "role": ro.get("name", ""), "permission": ro.get("modelPermission", ""),
                               "table": tp.get("name", ""), "filter_expression": tp.get("filterExpression", "")})
    R["overview"].append({"type": "Semantic model", "name": model, "format": "Power BI Service (admin scan)",
                          "tables": counts["tables"], "columns": counts["columns"], "measures": counts["measures"],
                          "relationships": counts["relationships"], "source_file": ds.get("workspace", "")})
    return counts
