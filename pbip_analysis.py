"""
pbip_analysis.py - analyses what the parsers extracted.

  Part 1  Field usage           (Field_Usage sheet)
  Part 2  DAX health check      (DAX_Issues and DAX_Dependencies sheets)
  Part 3  Page -> visual -> DAX (Page_Visual_Measures sheet)
"""
import re
from collections import defaultdict

from pbip_parsers import unquote


# ===========================================================================
# PART 1 - FIELD USAGE
# ===========================================================================
def build_usage(R, has_reports):
    vis_use = defaultdict(set)    # key -> {(report, page, visual_id)}
    page_use = defaultdict(set)
    filt_use = defaultdict(int)
    for f in R["visual_fields"]:
        key = (f["kind"], (f["table"] or "").lower(), (f["field"] or "").lower())
        vis_use[key].add((f["report"], f["page"], f["visual_id"]))
        page_use[key].add(f"{f['report']} / {f['page']}")
    for f in R["filters"]:
        if f["kind"]:
            filt_use[(f["kind"], (f["table"] or "").lower(), (f["field"] or "").lower())] += 1

    dax = ([(f"measure {m['measure']}", m["expression"]) for m in R["measures"]] +
           [(f"column {c['table']}[{c['column']}]", c["expression"]) for c in R["columns"] if c["expression"]] +
           [(f"calc item {c['item']}", c["expression"]) for c in R["calc_items"]] +
           [(f"RLS {r['role']}", r["filter_expression"]) for r in R["roles"] if r["filter_expression"]] +
           [(f"table {p['table']}", p["source"]) for p in R["partitions"] if p["kind"] == "calculated"])

    rel_cols = set()
    for r in R["relationships"]:
        rel_cols.add(((r["from_table"] or "").lower(), (r["from_column"] or "").lower()))
        rel_cols.add(((r["to_table"] or "").lower(), (r["to_column"] or "").lower()))
    sort_cols = {(c["table"].lower(), unquote(c["sort_by_column"]).lower())
                 for c in R["columns"] if c["sort_by_column"]}
    hier_cols = set()
    for h in R["hierarchies"]:
        for col in re.findall(r"\[([^\]]*)\]", h["levels"]):
            hier_cols.add((h["table"].lower(), col.lower()))

    def status(n_vis, n_filt, n_dax, structural=False):
        if n_vis:
            return "Used in visuals"
        if n_filt:
            return "Used in filters only"
        if n_dax:
            return "Used by other DAX only"
        if structural:
            return "Model structure only"
        return "Not used by any report" if has_reports else "No report found"

    for m in R["measures"]:
        key = ("Measure", m["table"].lower(), m["measure"].lower())
        pat = re.compile(r"\[" + re.escape(m["measure"]) + r"\]", re.I)
        refs = [who for who, expr in dax if who != f"measure {m['measure']}" and expr and pat.search(expr)]
        R["field_usage"].append({
            "model": m["model"], "kind": "Measure", "table": m["table"], "field": m["measure"],
            "hidden": m["hidden"], "visuals_using": len(vis_use[key]),
            "pages": "; ".join(sorted(page_use[key])), "filters_using": filt_use[key],
            "referenced_by_dax": "; ".join(refs[:20]) + (" ..." if len(refs) > 20 else ""),
            "status": status(len(vis_use[key]), filt_use[key], len(refs)),
        })

    for c in R["columns"]:
        key = ("Column", c["table"].lower(), c["column"].lower())
        tbl = re.escape(c["table"])
        pat = re.compile(r"(?:'" + tbl + r"'|\b" + tbl + r")\s*\[" + re.escape(c["column"]) + r"\]", re.I)
        refs = [who for who, expr in dax if expr and pat.search(expr)
                and who != f"column {c['table']}[{c['column']}]"]
        tk = (c["table"].lower(), c["column"].lower())
        structural = tk in rel_cols or tk in sort_cols or tk in hier_cols
        R["field_usage"].append({
            "model": c["model"], "kind": "Column", "table": c["table"], "field": c["column"],
            "hidden": c["hidden"], "visuals_using": len(vis_use[key]),
            "pages": "; ".join(sorted(page_use[key])), "filters_using": filt_use[key],
            "referenced_by_dax": "; ".join(refs[:20]) + (" ..." if len(refs) > 20 else ""),
            "in_relationship": tk in rel_cols, "sort_by_for_other": tk in sort_cols,
            "in_hierarchy": tk in hier_cols,
            "status": status(len(vis_use[key]), filt_use[key], len(refs), structural),
        })


# ===========================================================================
# PART 2 - DAX HEALTH CHECK
# ===========================================================================
DAX_FUNCTIONS = set("""
ABS ACCRINT ACCRINTM ACOS ACOSH ACOT ACOTH ADDCOLUMNS ADDMISSINGITEMS ALL ALLCROSSFILTERED ALLEXCEPT
ALLNOBLANKROW ALLSELECTED AMORDEGRC AMORLINC AND APPROXIMATEDISTINCTCOUNT ASIN ASINH ATAN ATANH AVERAGE
AVERAGEA AVERAGEX BETA.DIST BETA.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BLANK CALCULATE
CALCULATETABLE CALENDAR CALENDARAUTO CEILING CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT
CLOSINGBALANCEMONTH CLOSINGBALANCEQUARTER CLOSINGBALANCEWEEK CLOSINGBALANCEYEAR COALESCE COLLAPSE
COLLAPSEALL COLUMNSTATISTICS COMBIN COMBINA COMBINEVALUES CONCATENATE CONCATENATEX CONFIDENCE.NORM
CONFIDENCE.T CONTAINS CONTAINSROW CONTAINSSTRING CONTAINSSTRINGEXACT CONVERT COS COSH COT COTH COUNT
COUNTA COUNTAX COUNTBLANK COUNTROWS COUNTX COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD
CROSSFILTER CROSSJOIN CUMIPMT CUMPRINC CURRENCY CURRENTGROUP CUSTOMDATA DATATABLE DATE DATEADD DATEDIFF
DATESBETWEEN DATESINPERIOD DATESMTD DATESQTD DATESWTD DATESYTD DATEVALUE DAY DB DDB DEGREES DETAILROWS
DISC DISTINCT DISTINCTCOUNT DISTINCTCOUNTNOBLANK DIVIDE DOLLARDE DOLLARFR DURATION EARLIER EARLIEST
EDATE EFFECT ENDOFMONTH ENDOFQUARTER ENDOFWEEK ENDOFYEAR EOMONTH ERROR EVALUATEANDLOG EVEN EXACT EXCEPT
EXP EXPON.DIST EXPAND EXPANDALL EXTERNALMEASURE FACT FALSE FILTER FILTERS FIND FIRST FIRSTDATE
FIRSTNONBLANK FIRSTNONBLANKVALUE FIXED FLOOR FORMAT FV GCD GENERATE GENERATEALL GENERATESERIES GEOMEAN
GEOMEANX GROUPBY HASONEFILTER HASONEVALUE HOUR IF IF.EAGER IFERROR IGNORE INDEX INT INTERSECT INTRATE
IPMT ISAFTER ISATLEVEL ISBLANK ISCROSSFILTERED ISEMPTY ISERROR ISEVEN ISFILTERED ISINSCOPE ISLOGICAL
ISNONTEXT ISNUMBER ISO.CEILING ISODD ISONORAFTER ISPMT ISSELECTEDMEASURE ISSUBTOTAL ISTEXT KEEPFILTERS
KEYWORDMATCH LAST LASTDATE LASTNONBLANK LASTNONBLANKVALUE LCM LEFT LEN LINEST LINESTX LN LOG LOG10
LOOKUP LOOKUPVALUE LOOKUPWITHTOTALS LOWER MATCHBY MAX MAXA MAXX MDURATION MEDIAN MEDIANX MID MIN MINA
MINUTE MINX MOD MONTH MOVINGAVERAGE MROUND NAMEOF NATURALINNERJOIN NATURALLEFTOUTERJOIN NETWORKDAYS
NEXT NEXTDAY NEXTMONTH NEXTQUARTER NEXTWEEK NEXTYEAR NOMINAL NONVISUAL NORM.DIST NORM.INV NORM.S.DIST
NORM.S.INV NOT NOW NPER ODD ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OPENINGBALANCEMONTH
OPENINGBALANCEQUARTER OPENINGBALANCEWEEK OPENINGBALANCEYEAR OR ORDERBY PARALLELPERIOD PARTITIONBY
PATH PATHCONTAINS PATHITEM PATHITEMREVERSE PATHLENGTH PDURATION PERCENTILE.EXC PERCENTILE.INC
PERCENTILEX.EXC PERCENTILEX.INC PERMUT PI PMT POISSON.DIST POWER PPMT PREVIOUS PREVIOUSDAY
PREVIOUSMONTH PREVIOUSQUARTER PREVIOUSWEEK PREVIOUSYEAR PRICE PRICEDISC PRICEMAT PRODUCT PRODUCTX PV
QUARTER QUOTIENT RADIANS RAND RANDBETWEEN RANGE RANK RANK.EQ RANKX RATE RECEIVED RELATED RELATEDTABLE
REMOVEFILTERS REPLACE REPT RIGHT ROLLUP ROLLUPADDISSUBTOTAL ROLLUPGROUP ROLLUPISSUBTOTAL ROUND
ROUNDDOWN ROUNDUP ROW ROWNUMBER RRI RUNNINGSUM SAMEPERIODLASTYEAR SAMPLE SAMPLEAXISWITHLOCALMINMAX
SEARCH SECOND SELECTCOLUMNS SELECTEDMEASURE SELECTEDMEASUREFORMATSTRING SELECTEDMEASURENAME
SELECTEDVALUE SIGN SIN SINH SLN SQRT SQRTPI STARTOFMONTH STARTOFQUARTER STARTOFWEEK STARTOFYEAR STDEV.P
STDEV.S STDEVX.P STDEVX.S SUBSTITUTE SUBSTITUTEWITHINDEX SUM SUMMARIZE SUMMARIZECOLUMNS SUMX SWITCH SYD
T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T TABLEOF TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TIME TIMEVALUE
TOCSV TODAY TOJSON TOPN TOPNPERLEVEL TOPNSKIP TOTALMTD TOTALQTD TOTALWTD TOTALYTD TREATAS TRIM TRUE
TRUNC UNICHAR UNICODE UNION UPPER USERCULTURE USERELATIONSHIP USERNAME USEROBJECTID USERPRINCIPALNAME
UTCNOW UTCTODAY VALUE VALUES VAR.P VAR.S VARX.P VARX.S VDB WEEKDAY WEEKNUM WINDOW XIRR XNPV YEAR
YEARFRAC YIELD YIELDDISC YIELDMAT
""".split())

# bare words that are legal in DAX without being tables (keywords and enum arguments)
DAX_KEYWORDS = set("""
VAR RETURN TRUE FALSE IN NOT AND OR ASC DESC DEFINE EVALUATE MEASURE COLUMN TABLE FUNCTION ORDER BY
START AT DAY MONTH QUARTER YEAR WEEK HOUR MINUTE SECOND BOTH NONE ONEWAY ONEWAY_RIGHTFILTERSLEFT
ONEWAY_LEFTFILTERSRIGHT SKIP DENSE ABS REL INTEGER INT64 DOUBLE STRING BOOLEAN CURRENCY DATETIME
DECIMAL VARIANT BLANKS FIRST LAST KEEP DEFAULT ROWS COLUMNS HIGHESTPARENT LOWESTPARENT ANYVAL ANYREF
SCALAR VAL EXPR WITH
""".split())

# functions that make a measure "real" even though it references no column/measure
NONDATA_FUNCS = {"SELECTEDMEASURE", "SELECTEDMEASURENAME", "SELECTEDMEASUREFORMATSTRING", "USERNAME",
                 "USERPRINCIPALNAME", "USEROBJECTID", "CUSTOMDATA", "USERCULTURE", "NOW", "TODAY",
                 "UTCNOW", "UTCTODAY", "RAND", "RANDBETWEEN", "EXTERNALMEASURE"}

DAX_TOKEN_RE = re.compile(r"""
    (?P<ws>\s+)
  | (?P<comment>//[^\n]*|--[^\n]*|/\*.*?\*/)
  | (?P<badcomment>/\*)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<qname>'(?:[^']|'')*')
  | (?P<bracket>\[(?:[^\]]|\]\])*\])
  | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<ident>[^\W\d][\w.]*)
  | (?P<op>:=|<=|>=|<>|==|&&|\|\||[-+*/^&=<>(),{};!:.@])
""", re.X | re.S)

RULES = {
    # Broken - the DAX cannot work as written
    "DAX001": ("Error", "Broken"), "DAX002": ("Error", "Broken"), "DAX003": ("Error", "Broken"),
    "DAX004": ("Error", "Broken"), "DAX010": ("Error", "Broken"), "DAX011": ("Error", "Broken"),
    "DAX012": ("Error", "Broken"), "DAX013": ("Error", "Broken"), "DAX014": ("Error", "Broken"),
    "VIS001": ("Error", "Broken"), "VIS002": ("Error", "Broken"),
    # Possibly broken
    "DAX010W": ("Warning", "Possibly broken"), "DAX020": ("Warning", "Possibly broken"),
    # Unused / dead
    "DAX100": ("Info", "Unused"), "DAX101": ("Warning", "Unused"), "DAX102": ("Warning", "Unused"),
    "DAX103": ("Warning", "Unused"), "DAX201": ("Warning", "Unused"), "REL001": ("Warning", "Unused"),
    # Best practice / risky
    "DAX301": ("Info", "Best practice"), "DAX302": ("Info", "Best practice"),
    "DAX303": ("Info", "Best practice"), "DAX304": ("Info", "Best practice"),
    "DAX305": ("Info", "Best practice"), "DAX306": ("Info", "Best practice"),
    "DAX307": ("Info", "Best practice"), "DAX308": ("Info", "Best practice"),
    "DAX309": ("Info", "Best practice"), "DAX310": ("Info", "Best practice"),
}
SEV_ORDER = {"Error": 0, "Warning": 1, "Info": 2}


def dax_tokenize(expr):
    """Return (tokens, error, error_pos). Tokens are (kind, text, pos); whitespace/comments dropped."""
    toks, pos, n = [], 0, len(expr)
    while pos < n:
        m = DAX_TOKEN_RE.match(expr, pos)
        if not m or m.lastgroup == "badcomment":
            ch = expr[pos]
            msg = {'"': "Unterminated string (missing closing \")",
                   "'": "Unterminated quoted table name (missing closing ')",
                   "[": "Unterminated [name] (missing closing ])"}.get(ch)
            if m and m.lastgroup == "badcomment":
                msg = "Unterminated /* comment"
            return toks, msg or f"Unexpected character {ch!r}", pos
        if m.lastgroup not in ("ws", "comment"):
            toks.append((m.lastgroup, m.group(), pos))
        pos = m.end()
    return toks, None, None


def build_symbols(R):
    S = {}

    def get(model):
        return S.setdefault(model, {"tables": {}, "columns": defaultdict(set),
                                    "measures": {}, "udfs": set()})
    for t in R["tables"]:
        get(t["model"])["tables"][t["table"].lower()] = t["table"]
    for c in R["columns"]:
        get(c["model"])["columns"][c["table"].lower()].add(c["column"].lower())
    for m in R["measures"]:
        get(m["model"])["measures"].setdefault(m["measure"].lower(), m["table"])
    for u in R["udfs"]:
        get(u["model"])["udfs"].add((u["name"] or "").lower())
    return S


def analyze_expression(obj, S):
    """Analyse one DAX expression. Returns (issues, deps, userelationship_columns)."""
    expr = obj["expression"] or ""
    issues, deps, userel = [], [], set()
    seen_issue = set()

    def add(rule, msg, detail="", pos=None, fix=""):
        key = (rule, msg, detail)
        if key in seen_issue:
            return
        seen_issue.add(key)
        issues.append({"rule": rule, "issue": msg, "detail": detail,
                       "line": (expr.count("\n", 0, pos) + 1) if pos is not None else "",
                       "suggestion": fix})

    if not expr.strip():
        add("DAX001", "Expression is empty", fix="Write the expression or delete the object.")
        return issues, deps, userel

    toks, err, epos = dax_tokenize(expr)
    if err:
        add("DAX002", err, expr[epos:epos + 40].strip(), epos, "Fix the syntax - this expression cannot run.")

    have_model = bool(S and S["tables"])
    otype = obj["type"]
    own_table = (obj.get("table") or "").lower()
    NONE = (None, None, None)

    def tok(j):
        return toks[j] if 0 <= j < len(toks) else NONE

    var_defs = {}
    for i, (k, t, p) in enumerate(toks):
        if k == "ident" and t.upper() == "VAR" and tok(i + 1)[0] == "ident":
            var_defs.setdefault(toks[i + 1][1].lower(), (toks[i + 1][1], toks[i + 1][2]))
    strings = {t[1:-1].replace('""', '"').lower() for k, t, _ in toks if k == "str"}

    var_used, funcs, unqualified, pending_unknown = set(), [], [], []
    stack, consumed, bracket_err, userel_args = [], set(), False, []

    def table_ref(name, pos, i, quoted=False):
        tl = name.lower()
        known = have_model and tl in S["tables"]
        if have_model and not known and (quoted or not err):   # after a syntax error bare words are noise
            add("DAX011", f"Unknown table '{name}'", name, pos,
                "This table does not exist in the model (renamed or deleted?).")
        nk, nt, npos = tok(i + 1)
        if nk == "bracket":
            consumed.add(i + 1)
            col = nt[1:-1].replace("]]", "]")
            cl = col.lower()
            if stack and stack[-1] == "USERELATIONSHIP":
                userel_args.append((tl, cl))
            if not known:
                return
            if cl in S["columns"].get(tl, ()):
                deps.append(("Column", S["tables"][tl], col))
            elif cl in S["measures"]:
                deps.append(("Measure", S["measures"][cl], col))
                add("DAX304", "Measure referenced with a table prefix", f"{name}[{col}]", npos,
                    "Write measures as [Measure] and columns as Table[Column] so they are easy to tell apart.")
            else:
                add("DAX012", f"Unknown column {name}[{col}]", f"'{S['tables'][tl]}'[{col}]", npos,
                    f"Column '{col}' does not exist in table '{S['tables'][tl]}' (renamed or deleted?).")
        elif known:
            deps.append(("Table", S["tables"][tl], ""))

    for i, (k, t, p) in enumerate(toks):
        if i in consumed:
            continue
        if k == "op":
            if t == "(":
                pk, pt, _ = tok(i - 1)
                stack.append(pt.upper() if pk == "ident" else "(")
            elif t == "{":
                stack.append("{")
            elif t in ")}":
                is_brace = bool(stack) and stack[-1] == "{"
                if not stack or is_brace != (t == "}"):
                    if not bracket_err:
                        add("DAX003", f"Unbalanced brackets: unexpected '{t}'",
                            expr[max(0, p - 30):p + 1].strip().replace("\n", " "), p,
                            "Check that every ( and { has a matching ) and }.")
                        bracket_err = True
                    if stack:
                        stack.pop()
                else:
                    if stack.pop() == "USERELATIONSHIP" and userel_args:
                        userel.add(frozenset(userel_args))
                        userel_args.clear()
            elif t == "/" and tok(i + 1)[0] != "num":
                add("DAX301", "Division with '/' fails on zero or blank denominators",
                    expr[max(0, p - 25):p + 25].strip().replace("\n", " "), p,
                    "Use DIVIDE(numerator, denominator [, alternate]) for safe division.")
            continue
        if k == "str":
            if stack and stack[-1] == "SUMMARIZE":
                funcs.append(("SUMMARIZE+NAME", p))
            continue
        if k == "ident":
            u, low = t.upper(), t.lower()
            pk, pt, _ = tok(i - 1)
            if pk == "ident" and pt.upper() == "VAR":
                continue                                  # variable definition
            nk, nt, _ = tok(i + 1)
            if nk == "op" and nt == "(":
                funcs.append((u, p))
                if u == "FILTER" and stack and stack[-1] in ("CALCULATE", "CALCULATETABLE") and have_model:
                    ak, at, _ = tok(i + 2)
                    if ak in ("ident", "qname") and tok(i + 3)[1] == ",":
                        tn = unquote(at) if ak == "qname" else at
                        if tn.lower() in S["tables"]:
                            add("DAX303", "FILTER over a whole table inside CALCULATE", f"FILTER({at}, ...)", p,
                                "Filter columns instead, e.g. KEEPFILTERS(Table[Col] = x) or "
                                "FILTER(ALL(Table[Col]), ...). Whole-table filters are slow and can change results.")
                continue
            if low in var_defs:
                var_used.add(low)
                if nk == "bracket":
                    consumed.add(i + 1)                   # column of a table variable
                continue
            if u in DAX_KEYWORDS:
                continue
            table_ref(t, p, i)
            continue
        if k == "qname":
            table_ref(unquote(t), p, i, quoted=True)
            continue
        if k == "bracket":
            name = t[1:-1].replace("]]", "]")
            nl = name.lower()
            if tok(i - 1)[1] == ".":
                continue                                  # date variation: 'Date'[Date].[Year]
            if not have_model:
                continue
            if nl in S["measures"]:
                deps.append(("Measure", S["measures"][nl], name))
            elif otype in ("Calculated column", "RLS filter") and nl in S["columns"].get(own_table, ()):
                deps.append(("Column", S["tables"].get(own_table, obj["table"]), name))
            else:
                hits = [tb for tb, cols in S["columns"].items() if nl in cols]
                if hits:
                    for tb in hits:
                        deps.append(("Column", S["tables"].get(tb, tb), name))
                    if otype in ("Measure", "Report measure", "Calculation item"):
                        unqualified.append(name)
                else:
                    pending_unknown.append((name, p))

    if stack and not bracket_err and not err:
        add("DAX003", f"Unbalanced brackets: {len(stack)} unclosed '(' or '{{'", "", None,
            "Check that every ( and { has a matching ) and }.")

    calls = {u for u, _ in funcs}
    has_table_ctor = any(k == "op" and t == "{" for k, t, _ in toks)
    for name, p in pending_unknown:
        nl = name.lower()
        if nl in strings:
            continue                                      # column created by ADDCOLUMNS / SUMMARIZECOLUMNS etc.
        if re.fullmatch(r"value\d*", nl) and (has_table_ctor or "GENERATESERIES" in calls):
            continue
        if nl == "date" and calls & {"CALENDAR", "CALENDARAUTO"}:
            continue
        if var_defs or calls & {"DATATABLE", "SELECTCOLUMNS", "ADDCOLUMNS", "SUMMARIZECOLUMNS", "GROUPBY"}:
            add("DAX010W", f"Unknown name [{name}]", f"[{name}]", p,
                "Not a measure or model column. Fine if it is a column of a variable/virtual table; "
                "otherwise it was renamed or deleted.")
        else:
            add("DAX010", f"Unknown measure or column [{name}]", f"[{name}]", p,
                "No measure or column with this name exists (renamed or deleted?).")

    if var_defs and not any(k == "ident" and t.upper() == "RETURN" for k, t, _ in toks):
        add("DAX004", "VAR without RETURN", "", None, "Every VAR block must end with RETURN <expression>.")
    for low, (orig, p) in var_defs.items():
        if low not in var_used:
            add("DAX201", f"Variable '{orig}' is declared but never used", orig, p, "Remove the unused variable.")

    for u, p in funcs:
        if u == "SUMMARIZE+NAME":
            add("DAX306", "SUMMARIZE used to add calculated columns", "SUMMARIZE(..., \"Name\", ...)", p,
                "Use ADDCOLUMNS(SUMMARIZE(...), ...) or SUMMARIZECOLUMNS; SUMMARIZE with expressions can return wrong results.")
        elif u not in DAX_FUNCTIONS and not u.startswith("INFO.") and not (S and u.lower() in S["udfs"]):
            add("DAX020", f"Unrecognised function {u}()", f"{u}(", p,
                "Check the spelling. It may also be a newer DAX function or a user-defined function.")
        elif u in ("EARLIER", "EARLIEST"):
            add("DAX305", f"{u}() is hard to read and slow", f"{u}(", p, "Use a VAR to capture the outer row value instead.")
        elif u in ("IFERROR", "ISERROR"):
            add("DAX302", f"{u}() forces slower evaluation", f"{u}(", p,
                "Avoid the error instead (DIVIDE, ISBLANK, defensive logic).")
        elif u == "USERNAME" and otype == "RLS filter":
            add("DAX307", "USERNAME() in a security role", "USERNAME(", p,
                "Use USERPRINCIPALNAME() - it returns the same e-mail style login in Desktop and the Service.")
    if {"IF", "HASONEVALUE", "VALUES"} <= calls:
        add("DAX308", "IF(HASONEVALUE(...), VALUES(...)) pattern", "", None, "Use SELECTEDVALUE(column, alternate).")
    if unqualified:
        uniq = sorted(set(unqualified), key=str.lower)
        add("DAX310", "Column referenced without its table name", ", ".join(f"[{c}]" for c in uniq), None,
            "Write Table[Column] so columns can't be confused with measures.")
    if otype in ("Measure", "Report measure") and not deps and not (calls & NONDATA_FUNCS) and not err \
            and not any(x["rule"] in ("DAX010", "DAX010W", "DAX011", "DAX012") for x in issues):
        add("DAX309", "Measure does not reference any data (constant or placeholder)",
            expr.strip().replace("\n", " ")[:60], None, "Delete it if it is a leftover placeholder.")
    return issues, deps, userel


def dax_objects(R):
    objs = []
    for m in R["measures"]:
        rep = str(m.get("defined_in", "")).startswith("Report")
        objs.append({"type": "Report measure" if rep else "Measure", "model": m["model"],
                     "table": m["table"], "name": m["measure"], "expression": m["expression"],
                     "key": ("M", m["model"], m["measure"].lower())})
    for c in R["columns"]:
        if c["expression"]:
            objs.append({"type": "Calculated column", "model": c["model"], "table": c["table"],
                         "name": c["column"], "expression": c["expression"],
                         "key": ("C", c["model"], c["table"].lower(), c["column"].lower())})
    for ci in R["calc_items"]:
        objs.append({"type": "Calculation item", "model": ci["model"], "table": ci["table"],
                     "name": ci["item"], "expression": ci["expression"],
                     "key": ("X", ci["model"], "ci", ci["table"], ci["item"])})
    for p in R["partitions"]:
        if str(p["kind"]).lower() == "calculated":
            objs.append({"type": "Calculated table", "model": p["model"], "table": p["table"],
                         "name": p["table"], "expression": p["source"],
                         "key": ("X", p["model"], "ct", p["table"])})
    for r in R["roles"]:
        if r["filter_expression"]:
            objs.append({"type": "RLS filter", "model": r["model"], "table": r["table"],
                         "name": f"{r['role']} ({r['table']})", "expression": r["filter_expression"],
                         "key": ("X", r["model"], "rls", r["role"], r["table"])})
    return objs


def dep_node(model, kind, table, name):
    if kind == "Measure":
        return ("M", model, (name or "").lower())
    if kind == "Column":
        return ("C", model, (table or "").lower(), (name or "").lower())
    return None


def strongly_connected(nodes, edges):
    """Tarjan's algorithm (iterative). Returns list of SCCs."""
    index, low, on, st, out, counter = {}, {}, set(), [], [], [0]
    for root in nodes:
        if root in index:
            continue
        work = [(root, iter(edges.get(root, ())))]
        index[root] = low[root] = counter[0]
        counter[0] += 1
        st.append(root)
        on.add(root)
        while work:
            v, it = work[-1]
            advanced = False
            for w in it:
                if w not in nodes:
                    continue
                if w not in index:
                    index[w] = low[w] = counter[0]
                    counter[0] += 1
                    st.append(w)
                    on.add(w)
                    work.append((w, iter(edges.get(w, ()))))
                    advanced = True
                    break
                if w in on:
                    low[v] = min(low[v], index[w])
            if advanced:
                continue
            work.pop()
            if work:
                low[work[-1][0]] = min(low[work[-1][0]], low[v])
            if low[v] == index[v]:
                comp = []
                while True:
                    w = st.pop()
                    on.discard(w)
                    comp.append(w)
                    if w == v:
                        break
                out.append(comp)
    return out


def run_dax_checks(R, report_model):
    S = build_symbols(R)
    objs = dax_objects(R)
    label = {o["key"]: o for o in objs}
    edges, rev = defaultdict(set), defaultdict(set)
    userel = defaultdict(set)
    broken, issues = set(), []
    vis_meta = {(v["report"], v["page"], v["visual_id"]): v for v in R["visuals"]}

    def row(rule, model, otype, table, obj, msg, detail="", line="", fix="", affected=""):
        sev, cat = RULES[rule]
        issues.append({"severity": sev, "category": cat, "rule": rule.rstrip("W"), "model": model,
                       "object_type": otype, "table": table, "object": obj, "issue": msg,
                       "detail": detail, "line": line, "visuals_affected": affected, "suggestion": fix})

    # 1. analyse every DAX expression
    dep_seen = set()
    for o in objs:
        iss, deps, ur = analyze_expression(o, S.get(o["model"]))
        userel[o["model"]] |= ur
        for kind, dt, dn in deps:
            dk = (o["key"], kind, dt, dn)
            if dk not in dep_seen:
                dep_seen.add(dk)
                R["dax_deps"].append({"model": o["model"], "object_type": o["type"], "table": o["table"],
                                      "object": o["name"], "depends_on_type": kind,
                                      "depends_on_table": dt, "depends_on": dn})
            n = dep_node(o["model"], kind, dt, dn)
            if n:
                edges[o["key"]].add(n)
                rev[n].add(o["key"])
        for x in iss:
            if RULES[x["rule"]][0] == "Error":
                broken.add(o["key"])
            row(x["rule"], o["model"], o["type"], o["table"], o["name"], x["issue"], x["detail"],
                x["line"], x["suggestion"])

    # 2. circular dependencies
    dax_nodes = {k for k in label if k[0] in ("M", "C")}
    for comp in strongly_connected(dax_nodes, edges):
        if len(comp) == 1 and comp[0] not in edges.get(comp[0], ()):
            continue
        # describe the loop in reference order, starting from the alphabetically first member (repeatable)
        members = set(comp)
        start = min(comp, key=lambda c: label[c]["name"].lower())
        order, cur = [start], start
        while True:
            nxt = sorted((n for n in edges.get(cur, ()) if n in members), key=lambda c: label[c]["name"].lower())
            nxt = [n for n in nxt if n not in order] or [n for n in nxt if n == start]
            if not nxt or nxt[0] == start:
                break
            cur = nxt[0]
            order.append(cur)
        order += [c for c in sorted(comp, key=lambda c: label[c]["name"].lower()) if c not in order]
        names = [label[c]["name"] for c in order]
        cycle = " -> ".join(names + [names[0]])
        for c in comp:
            broken.add(c)
            o = label[c]
            row("DAX014", o["model"], o["type"], o["table"], o["name"], "Circular dependency", cycle, "",
                "Break the loop - one of these must not reference the other.")

    # 3. what the reports actually use (roots) + broken fields in visuals / filters
    roots, vis_by_node = set(), defaultdict(set)
    models_with_reports = {m for m in report_model.values() if m}

    def exists(s, kind, table, field):
        t, f = (table or "").lower(), (field or "").lower()
        if kind == "Measure":
            return f in s["measures"]
        if kind == "Column":
            return t in s["tables"] and f in s["columns"].get(t, ())
        return t in s["tables"]

    for src, rule in ((R["visual_fields"], "VIS001"), (R["filters"], "VIS002")):
        for f in src:
            model = report_model.get(f["report"])
            if not model or not f.get("kind"):
                continue
            vkey = (f["report"], f["page"], f["visual_id"]) if f.get("visual_id") \
                else (f["report"], f["page"] or "(all pages)", f"{f.get('level', '')} filter")
            n = dep_node(model, f["kind"], f["table"], f["field"])
            if n:
                roots.add(n)
                vis_by_node[n].add(vkey)
            s = S.get(model)
            if s and s["tables"] and not exists(s, f["kind"], f["table"], f["field"]):
                v = vis_meta.get(vkey, {})
                where = (f"{v.get('visual_type', '')} '{v.get('title') or f['visual_id']}'"
                         if f.get("visual_id") else f"{f.get('level', '')}-level filter")
                row(rule, model, "Visual" if rule == "VIS001" else "Filter", f"{f['report']} / {f['page'] or '-'}",
                    where, f"{'Visual' if rule == 'VIS001' else 'Filter'} uses a {f['kind'].lower()} that no longer exists",
                    f"{f['table']}[{f['field']}]", "", "Re-point it to an existing field or remove it - it shows an error.", 1)

    for k in label:
        if k[0] == "X":
            roots.add(k)                                   # RLS, calc items, calc tables always run
    for r in R["relationships"]:
        roots.add(("C", r["model"], (r["from_table"] or "").lower(), (r["from_column"] or "").lower()))
        roots.add(("C", r["model"], (r["to_table"] or "").lower(), (r["to_column"] or "").lower()))
    for c in R["columns"]:
        if c["sort_by_column"]:
            roots.add(("C", c["model"], c["table"].lower(), unquote(c["sort_by_column"]).lower()))
    for h in R["hierarchies"]:
        for col in re.findall(r"\[([^\]]*)\]", h["levels"]):
            roots.add(("C", h["model"], h["table"].lower(), col.lower()))

    live, todo = set(), list(roots)
    while todo:
        n = todo.pop()
        if n not in live:
            live.add(n)
            todo.extend(edges.get(n, ()))

    def downstream(n):
        seen, todo = set(), [n]
        while todo:
            x = todo.pop()
            for y in rev.get(x, ()):
                if y not in seen:
                    seen.add(y)
                    todo.append(y)
        seen.discard(n)
        return seen

    # 4. broken propagation + impact (visuals that will show an error)
    inherited = defaultdict(set)
    impact = {}
    for b in broken:
        down = downstream(b)
        impact[b] = len(set().union(vis_by_node.get(b, set()), *(vis_by_node.get(d, set()) for d in down)))
        for d in down:
            if d not in broken:
                inherited[d].add(label[b]["name"])
    for d, names in inherited.items():
        o = label[d]
        impact[d] = len(set().union(vis_by_node.get(d, set()), *(vis_by_node.get(x, set()) for x in downstream(d))))
        row("DAX013", o["model"], o["type"], o["table"], o["name"], "Depends on broken DAX",
            ", ".join(sorted(names)), "", "Fix the broken object(s) it references.")
    for x in issues:
        if x["severity"] == "Error" and x["object_type"] not in ("Visual", "Filter"):
            key = next((k for k, o in label.items() if o["model"] == x["model"] and o["name"] == x["object"]
                        and o["type"] == x["object_type"]), None)
            if key in impact:
                x["visuals_affected"] = impact[key]

    # 5. unused / dead DAX
    for model in sorted({o["model"] for o in objs} - models_with_reports):
        if S.get(model, {}).get("tables"):
            row("DAX100", model, "Model", "", model, "Unused-DAX checks skipped",
                "No report in the scanned folder uses this model.", "",
                "Scan a folder that contains the reports built on this model.")
    for k, o in label.items():
        if o["model"] not in models_with_reports or k[0] == "X" or k in live:
            continue
        users = sorted({label[s]["name"] for s in rev.get(k, ()) if s != k and s in label})
        if o["type"] in ("Measure", "Report measure"):
            if users:
                row("DAX102", o["model"], o["type"], o["table"], o["name"],
                    "Only used by other DAX that is itself unused", "Used by: " + ", ".join(users), "",
                    "Dead chain - safe to remove together with the measures that use it.")
            else:
                row("DAX101", o["model"], o["type"], o["table"], o["name"],
                    "Not used in any visual, filter or other DAX", "", "",
                    "Remove it, or hide it if other reports/Analyze in Excel use it.")
        elif o["type"] == "Calculated column":
            row("DAX103", o["model"], o["type"], o["table"], o["name"],
                "Calculated column is only used by other DAX that is itself unused" if users
                else "Calculated column is not used anywhere",
                ("Used by: " + ", ".join(users)) if users else "", "",
                "Remove it to save memory and refresh time.")

    for r in R["relationships"]:
        if r["active"] or r["model"] not in S:
            continue
        a = ((r["from_table"] or "").lower(), (r["from_column"] or "").lower())
        b = ((r["to_table"] or "").lower(), (r["to_column"] or "").lower())
        if not any({a, b} <= pair for pair in userel[r["model"]]):
            row("REL001", r["model"], "Relationship", r["from_table"],
                f"{r['from_table']}[{r['from_column']}] -> {r['to_table']}[{r['to_column']}]",
                "Inactive relationship is never activated with USERELATIONSHIP", "", "",
                "Delete it, or use it in a measure via USERELATIONSHIP.")

    # 6. make Field_Usage aware of dead chains
    for u in R["field_usage"]:
        if u["model"] not in models_with_reports:
            continue
        n = dep_node(u["model"], u["kind"], u["table"], u["field"])
        u["live"] = n in live
        if u["status"] == "Used by other DAX only" and n not in live:
            u["status"] = "Only used by unused DAX"

    issues.sort(key=lambda x: (SEV_ORDER[x["severity"]], x["rule"], str(x["model"]), str(x["table"]), str(x["object"])))
    R["dax_issues"] = issues


# ===========================================================================
# PART 3 - PAGE / VISUAL / MEASURE MAP
# ===========================================================================
def build_page_visual_measures(R, report_model):
    """One row per page / visual / measure, including measures used indirectly
    (a visual uses [A], [A] uses [B] -> [B] is listed as Indirect, via A)."""
    S = build_symbols(R)
    meas = {}
    for m in R["measures"]:
        meas.setdefault((m["model"], m["measure"].lower()), m)

    # measure -> measures it references
    edges = defaultdict(list)
    for (model, low), m in meas.items():
        obj = {"type": "Measure", "model": model, "table": m["table"], "name": m["measure"],
               "expression": m["expression"]}
        _, deps, _ = analyze_expression(obj, S.get(model))
        for kind, _t, name in deps:
            key = (model, name.lower())
            if kind == "Measure" and key != (model, low) and key not in edges[(model, low)]:
                edges[(model, low)].append(key)

    broken = {(x["model"], str(x["object"]).lower()) for x in R.get("dax_issues", [])
              if x["severity"] == "Error" and x["object_type"] in ("Measure", "Report measure")}
    pages = {(p["report"], p["page"]): p for p in R["pages"]}
    visuals = {(v["report"], v["page"], v["visual_id"]): v for v in R["visuals"]}

    # collect what each visual (or page/report filter pane) uses directly
    uses = defaultdict(list)          # vkey -> [(used_as, table, measure)]
    cols = defaultdict(list)          # vkey -> ["Table[Col]"]
    for f in R["visual_fields"]:
        vkey = (f["report"], f["page"], f["visual_id"])
        if f["kind"] == "Measure":
            uses[vkey].append((f["role"], f["table"], f["field"]))
        else:
            label = f"{f['table']}[{f['field']}]"
            if label not in cols[vkey]:
                cols[vkey].append(label)
    for f in R["filters"]:
        if f.get("kind") != "Measure":
            continue
        if f["level"] == "Visual":
            vkey = (f["report"], f["page"], f["visual_id"])
        else:
            vkey = (f["report"], f["page"] or "(all pages)", f"({f['level'].lower()} filter)")
        uses[vkey].append((f"{f['level']} filter", f["table"], f["field"]))

    rows = []

    def status(key):
        if key not in meas:
            return "Missing from model" if key[0] and not key[0].startswith("(report") else "Model not in folder"
        return "Broken" if key in broken else "OK"

    def add_row(vkey, used_as, usage, key, table, name, via=""):
        report, page, vid = vkey
        v = visuals.get(vkey, {})
        p = pages.get((report, page), {})
        m = meas.get(key, {})
        rows.append({
            "report": report, "page_order": p.get("order"), "page": page,
            "page_hidden": p.get("hidden", ""),
            "visual_id": vid if v else "", "visual_type": v.get("visual_type", vid if not v else ""),
            "visual_title": v.get("title") or v.get("text", "")[:80] if v else "",
            "visual_hidden": v.get("hidden", ""), "used_as": used_as, "usage": usage,
            "measure": m.get("measure", name) if name else "", "measure_table": m.get("table", table) if name else "",
            "via": via, "measure_status": status(key) if name else "",
            "defined_in": m.get("defined_in", "") if name else "",
            "format_string": m.get("format_string", "") if name else "",
            "columns_used_by_visual": ", ".join(cols.get(vkey, [])),
            "dax_expression": m.get("expression", "") if name else "",
            "_y": v.get("y") or 0, "_x": v.get("x") or 0,
        })

    all_vkeys = list(dict.fromkeys(list(visuals.keys()) + list(uses.keys())))
    for vkey in all_vkeys:
        report = vkey[0]
        model = report_model.get(report) or f"(report: {report})"
        direct = uses.get(vkey, [])
        v = visuals.get(vkey, {})
        if not direct:
            if v.get("visual_type") in ("group",):
                continue
            add_row(vkey, "", "No measures" + (" (columns only)" if cols.get(vkey) else ""), None, "", "")
            continue
        seen = {}
        for used_as, table, name in direct:
            key = (model, (name or "").lower())
            if key not in meas and (f"(report: {report})", key[1]) in meas:
                key = (f"(report: {report})", key[1])
            if (key, used_as) in seen:
                continue
            seen[(key, used_as)] = True
            add_row(vkey, used_as, "Direct", key, table, name)
        # indirect: walk the measure graph from every direct measure
        direct_keys = list(dict.fromkeys(k for k, _ in seen))   # keep visual order -> stable output
        indirect = {}
        for start in direct_keys:
            path = {start: [meas.get(start, {}).get("measure", start[1])]}
            todo = [start]
            while todo:
                cur = todo.pop(0)
                for nxt in edges.get(cur, []):
                    if nxt in path:
                        continue
                    path[nxt] = path[cur] + [meas.get(nxt, {}).get("measure", nxt[1])]
                    todo.append(nxt)
                    if nxt not in direct_keys:
                        cand, best = path[nxt], indirect.get(nxt)
                        # shortest path wins; ties broken alphabetically so runs are repeatable
                        if best is None or (len(cand), [x.lower() for x in cand]) < (len(best), [x.lower() for x in best]):
                            indirect[nxt] = cand
        for key, chain in sorted(indirect.items(), key=lambda kv: (len(kv[1]), kv[1][-1].lower())):
            m = meas.get(key, {})
            add_row(vkey, "(via another measure)", "Indirect", key, m.get("table", ""), chain[-1],
                    via=" > ".join(chain[:-1]))

    usage_order = {"Direct": 0, "Indirect": 1}
    rows.sort(key=lambda r: (r["report"], r["page_order"] if r["page_order"] is not None else 9999, r["page"],
                             r["_y"], r["_x"], r["visual_id"], usage_order.get(r["usage"], 2), r["via"].count(">"),
                             str(r["measure"]).lower()))
    for r in rows:
        r.pop("_y")
        r.pop("_x")
    R["page_visual_measures"] = rows


# ===========================================================================
# PART 4 - DATA SOURCES & CUSTOM SQL (reads the Power Query / M code)
# ===========================================================================
# connector function -> (source type, names of its positional arguments)
M_CONNECTORS = {
    "Sql.Database": ("SQL Server", ["server", "database", "options"]),
    "Sql.Databases": ("SQL Server", ["server", "options"]),
    "Oracle.Database": ("Oracle", ["server", "options"]),
    "Snowflake.Databases": ("Snowflake", ["server", "warehouse", "options"]),
    "Excel.Workbook": ("Excel", ["file", "use_headers", "delay_types"]),
    "Excel.CurrentWorkbook": ("Excel (current workbook)", []),
    "Csv.Document": ("CSV / Text", ["file", "options"]),
    "Json.Document": ("JSON", ["file"]),
    "Xml.Tables": ("XML", ["file"]),
    "Xml.Document": ("XML", ["file"]),
    "Pdf.Tables": ("PDF", ["file"]),
    "Parquet.Document": ("Parquet", ["file"]),
    "Access.Database": ("Access", ["file"]),
    "Folder.Files": ("Folder", ["file"]),
    "Folder.Contents": ("Folder", ["file"]),
    "File.Contents": ("File", ["file"]),
    "Web.Contents": ("Web / API", ["url", "options"]),
    "Web.Page": ("Web page", ["url"]),
    "OData.Feed": ("OData", ["url", "headers", "options"]),
    "SharePoint.Files": ("SharePoint folder", ["url", "options"]),
    "SharePoint.Contents": ("SharePoint folder", ["url", "options"]),
    "SharePoint.Tables": ("SharePoint list", ["url", "options"]),
    "Odbc.DataSource": ("ODBC", ["connection", "options"]),
    "Odbc.Query": ("ODBC", ["connection", "sql", "options"]),
    "OleDb.DataSource": ("OLE DB", ["connection", "options"]),
    "OleDb.Query": ("OLE DB", ["connection", "sql", "options"]),
    "PostgreSQL.Database": ("PostgreSQL", ["server", "database", "options"]),
    "MySQL.Database": ("MySQL", ["server", "database", "options"]),
    "Teradata.Database": ("Teradata", ["server", "options"]),
    "DB2.Database": ("IBM DB2", ["server", "database", "options"]),
    "Informix.Database": ("IBM Informix", ["server", "database", "options"]),
    "Sybase.Database": ("Sybase", ["server", "database", "options"]),
    "SapHana.Database": ("SAP HANA", ["server", "options"]),
    "SapBusinessWarehouse.Cubes": ("SAP BW", ["server", "system_number", "client_id", "options"]),
    "AnalysisServices.Database": ("Analysis Services", ["server", "database", "options"]),
    "AnalysisServices.Databases": ("Analysis Services", ["server", "options"]),
    "AmazonRedshift.Database": ("Amazon Redshift", ["server", "database", "options"]),
    "AmazonAthena.Databases": ("Amazon Athena", ["server", "options"]),
    "GoogleBigQuery.Database": ("Google BigQuery", ["options"]),
    "Databricks.Catalogs": ("Databricks", ["server", "http_path", "options"]),
    "Databricks.Contents": ("Databricks", ["server", "http_path", "options"]),
    "DatabricksMultiCloud.Catalogs": ("Databricks", ["server", "http_path", "options"]),
    "AzureStorage.Blobs": ("Azure Blob Storage", ["url", "options"]),
    "AzureStorage.DataLake": ("Azure Data Lake Gen2", ["url", "options"]),
    "AzureStorage.Tables": ("Azure Table Storage", ["url"]),
    "AzureDataExplorer.Contents": ("Azure Data Explorer", ["server", "database", "sql", "options"]),
    "Kusto.Contents": ("Azure Data Explorer", ["server", "database", "sql", "options"]),
    "CommonDataService.Database": ("Dataverse", ["server", "options"]),
    "Dataverse.Contents": ("Dataverse", ["server", "options"]),
    "Salesforce.Data": ("Salesforce", ["url", "options"]),
    "Salesforce.Reports": ("Salesforce", ["url", "options"]),
    "PowerPlatform.Dataflows": ("Power BI / Fabric dataflow", ["options"]),
    "PowerBI.Dataflows": ("Power BI / Fabric dataflow", ["options"]),
    "Lakehouse.Contents": ("Fabric Lakehouse", ["options"]),
    "Fabric.Warehouse": ("Fabric Warehouse", ["options"]),
    "Exchange.Contents": ("Exchange", ["url"]),
    "ActiveDirectory.Domains": ("Active Directory", ["server"]),
    "Hdfs.Files": ("HDFS", ["url"]),
    "Spark.Tables": ("Spark", ["server", "protocol", "options"]),
    "Impala.Database": ("Impala", ["server", "options"]),
    "Essbase.Cubes": ("Oracle Essbase", ["url", "options"]),
}
FILE_WRAPPERS = {"File.Contents", "Web.Contents", "Folder.Files", "Folder.Contents", "SharePoint.Files",
                 "SharePoint.Contents", "AzureStorage.Blobs", "AzureStorage.DataLake"}
QUERY_OPTION_KEYS = ("Query", "CommandText", "NativeQuery", "SqlStatement")
SECRET_RE = re.compile(
    r"(?i)\b(password|pwd|passwd|client_?secret|secret|access_?token|token|api_?key|apikey|subscription-key|"
    r"sig|sharedaccesssignature|accountkey|account_key)(\s*[=:]\s*)(\"[^\"]*\"|'[^']*'|[^;&\s,\])\"]+)")
AUTH_RE = re.compile(r'(?i)(authorization\s*=\s*")[^"]*(")')


def mask_secrets(text):
    """Hide passwords, keys and tokens if anyone hard-coded them in M or a connection string."""
    if not isinstance(text, str) or not text:
        return text
    text = AUTH_RE.sub(r"\1****\2", text)

    def keep_quotes(m):
        v = m.group(3)
        q = v[0] if v[:1] in "\"'" else ""
        return f"{m.group(1)}{m.group(2)}{q}****{q}"
    return SECRET_RE.sub(keep_quotes, text)


def m_mask(text):
    """Same-length copy of M code with string / quoted-name contents and comments blanked out,
    so regex searches never match inside them. Returns (masked, quoted_names)."""
    out, quoted, i, n = list(text), [], 0, len(text)
    while i < n:
        c = text[i]
        if c == "/" and text.startswith("//", i):
            j = text.find("\n", i)
            j = n if j < 0 else j
            out[i:j] = " " * (j - i)
            i = j
        elif c == "/" and text.startswith("/*", i):
            j = text.find("*/", i + 2)
            j = n if j < 0 else j + 2
            out[i:j] = [" " if ch != "\n" else "\n" for ch in text[i:j]]
            i = j
        elif c == '"' or (c == "#" and text.startswith('#"', i)):
            start = i + (2 if c == "#" else 1)
            j = start
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            if c == "#":
                quoted.append((i, text[start:j].replace('""', '"')))
            out[start:j] = [" " if ch != "\n" else "\n" for ch in text[start:j]]
            i = j + 1
        else:
            i += 1
    return "".join(out), quoted


M_ESCAPES = {"lf": "\n", "cr": "\r", "tab": "\t", "#": "#", "cr,lf": "\r\n"}


def m_unescape(s):
    s = s.replace('""', '"')

    def esc(m):
        body = m.group(1).replace(" ", "")
        if body.lower() in M_ESCAPES:
            return M_ESCAPES[body.lower()]
        try:
            return "".join(chr(int(h, 16)) for h in body.split(","))
        except ValueError:
            return m.group(0)
    return re.sub(r"#\(([^)]*)\)", esc, s).replace("\r\n", "\n")


def m_split(text, sep=","):
    """Split M text on a separator that is not inside strings or brackets."""
    masked, _ = m_mask(text)
    parts, depth, start = [], 0, 0
    for i, ch in enumerate(masked):
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
        elif ch == sep and depth == 0:
            parts.append(text[start:i])
            start = i + 1
    parts.append(text[start:])
    return [p.strip() for p in parts]


def m_call_args(text, masked, open_idx):
    """Arguments of a call whose '(' is at open_idx. Returns (list_of_raw_args, close_idx)."""
    depth = 0
    for j in range(open_idx, len(masked)):
        ch = masked[j]
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
            if depth == 0:
                inner = text[open_idx + 1:j]
                return ([] if not inner.strip() else m_split(inner)), j
    return m_split(text[open_idx + 1:]), len(text)


M_CALL_RE = re.compile(r"(?<![\w.#\"])([A-Z][A-Za-z0-9]*(?:\.[A-Z][A-Za-z0-9]*)+)\s*\(")
M_IDENT_RE = re.compile(r"(?<![\w.#])([A-Za-z_][A-Za-z0-9_.]*)")


def m_steps(text):
    """name -> expression for the steps of the outer let ... in block."""
    masked, _ = m_mask(text)
    m = re.search(r"\blet\b", masked)
    if not m:
        return {}
    depth, in_pos = 0, None
    for k in re.finditer(r"\blet\b|\bin\b|[([{]|[)\]}]", masked[m.end():]):
        tok = k.group(0)
        if tok in ("(", "[", "{", "let"):
            depth += 1
        elif tok in (")", "]", "}"):
            depth -= 1
        elif tok == "in":
            if depth == 0:
                in_pos = m.end() + k.start()
                break
            depth -= 1
    body = text[m.end():in_pos] if in_pos else text[m.end():]
    steps = {}
    for part in m_split(body):
        name, eq, expr = part.partition("=")
        name = name.strip()
        if eq and name:
            if name.startswith('#"') and name.endswith('"'):
                name = name[2:-1].replace('""', '"')
            steps[name] = expr.strip()
    return steps


def m_value(raw, ctx, depth=0):
    """Best-effort evaluation of a small M expression: strings, numbers, records, parameters,
    step names, '&' concatenation and nested File/Web.Contents calls."""
    raw = (raw or "").strip()
    if depth > 8 or not raw:
        return raw
    if raw.startswith('"') and raw.endswith('"') and len(m_split(raw, "&")) == 1:
        return m_unescape(raw[1:-1])
    if re.fullmatch(r"-?\d+(\.\d+)?", raw):
        return raw
    if raw == "null":
        return None
    parts = m_split(raw, "&")
    if len(parts) > 1:
        vals = [m_value(p, ctx, depth + 1) for p in parts]
        return "".join(v for v in vals if isinstance(v, str)) if all(isinstance(v, str) for v in vals) else raw
    if raw.startswith("[") and raw.endswith("]"):
        rec = {}
        for field in m_split(raw[1:-1]):
            k, eq, v = field.partition("=")
            k = k.strip()
            if k.startswith('#"'):
                k = k[2:-1]
            if eq and k:
                rec[k] = m_value(v, ctx, depth + 1)
        return rec
    name = raw[2:-1].replace('""', '"') if raw.startswith('#"') and raw.endswith('"') else raw
    if name in ctx["params"]:
        ctx["used"][name] = ctx["params"][name]
        return ctx["params"][name]
    if name in ctx["steps"] and name not in ctx.get("seen", ()):
        ctx.setdefault("seen", set()).add(name)
        return m_value(ctx["steps"][name], ctx, depth + 1)
    masked, _ = m_mask(raw)
    cm = M_CALL_RE.match(masked)
    if cm and cm.group(1) in FILE_WRAPPERS:
        args, _ = m_call_args(raw, masked, cm.end() - 1)
        return {"__call__": cm.group(1), "value": m_value(args[0], ctx, depth + 1) if args else ""}
    return raw


def m_param_value(expr):
    """'"myserver" meta [IsParameterQuery=true ...]' -> 'myserver' (None if not a parameter)."""
    if not expr or "IsParameterQuery" not in expr:
        return None
    head = re.split(r"\bmeta\b", expr, maxsplit=1)[0].strip()
    if head.startswith('"') and head.endswith('"'):
        return m_unescape(head[1:-1])
    return head


def m_navigation(text, masked, start, end):
    """Database / schema / object picked in navigation steps like Source{[Schema="dbo",Item="Sales"]}."""
    nav = {}
    for m in re.finditer(r"\{\s*\[", masked[start:end]):
        a = start + m.end() - 1
        depth = 0
        for j in range(a, end):
            if masked[j] == "[":
                depth += 1
            elif masked[j] == "]":
                depth -= 1
                if depth == 0:
                    break
        rec = {}
        for field in m_split(text[a + 1:j]):
            k, eq, v = field.partition("=")
            v = v.strip()
            if eq and v.startswith('"'):
                rec[k.strip()] = m_unescape(v.strip('"'))
        kind = rec.get("Kind", "").lower()
        name = rec.get("Name") or rec.get("Item") or rec.get("Id")
        if "Schema" in rec:
            nav.setdefault("schema", rec["Schema"])
        if kind in ("database", "catalog"):
            nav.setdefault("database", name)
        elif kind == "schema":
            nav.setdefault("schema", name)
        elif name:
            nav.setdefault("object", name + (f" ({rec['Kind']})" if kind and kind not in ("table", "view") else ""))
    return nav


PROVIDER_TYPES = (("sqlncli", "SQL Server"), ("msoledbsql", "SQL Server"), ("sqloledb", "SQL Server"),
                  ("oraoledb", "Oracle"), ("oracle", "Oracle"), ("ibmda400", "IBM DB2"), ("db2", "IBM DB2"),
                  ("msolap", "Analysis Services"), ("teradata", "Teradata"), ("microsoft.mashup", "Power Query"))


def parse_connection_string(cs):
    """'Provider=X;Data Source=Y;Initial Catalog=Z' -> (source_type, server, database)."""
    kv = {}
    for part in (cs or "").split(";"):
        k, eq, v = part.partition("=")
        if eq:
            kv[k.strip().lower()] = v.strip()
    prov = kv.get("provider", "").lower()
    stype = next((name for key, name in PROVIDER_TYPES if key in prov), "")
    server = kv.get("data source") or kv.get("server") or kv.get("address") or kv.get("dsn", "")
    database = kv.get("initial catalog") or kv.get("database", "")
    return (f"{stype} (legacy provider)" if stype else "Legacy data source"), server, database


def classify_location(src):
    """Refine the source type from the host name and say where the data lives."""
    stype, host = src["source_type"], (src.get("server") or src.get("file_or_url") or "").lower()
    if src["connector"] == "Sql.Database" or src["connector"] == "Sql.Databases":
        if ".database.windows.net" in host:
            stype = "Azure SQL Database"
        elif "sql.azuresynapse.net" in host:
            stype = "Azure Synapse"
        elif "fabric.microsoft.com" in host or "pbidedicated.windows.net" in host:
            stype = "Fabric Warehouse / SQL endpoint"
    elif src["connector"].startswith("Databricks") and "azuredatabricks.net" in host:
        stype = "Azure Databricks"
    elif src["connector"] == "Oracle.Database" and ("oraclecloud" in host or "azure" in host):
        stype = "Oracle (cloud)"
    if stype == "Excel" and host.startswith("http"):
        stype = "Excel (SharePoint / OneDrive)" if "sharepoint.com" in host or "onedrive" in host else "Excel (web)"
    elif stype in ("CSV / Text", "JSON", "XML", "Parquet", "PDF") and "sharepoint.com" in host:
        stype += " (SharePoint)"
    elif stype in ("CSV / Text", "JSON", "XML", "Parquet", "PDF") and host.startswith("http"):
        stype = f"Web / API ({stype})"

    if not host:
        loc = ""
    elif host.startswith("\\\\"):
        loc = "Network share"
    elif re.match(r"^[a-z]:\\", host):
        loc = "Local file"
    elif host.startswith("http"):
        loc = "SharePoint / OneDrive" if "sharepoint.com" in host else "Cloud / web"
    elif any(d in host for d in ("cloudapp.azure.com", "cloudapp.net", "compute.amazonaws.com")):
        loc = "Cloud VM"
    elif any(d in host for d in (".windows.net", ".snowflakecomputing.com", ".azuredatabricks.net",
                                 ".fabric.microsoft.com", ".amazonaws.com", ".googleapis.com", "oraclecloud",
                                 ".cloud.databricks.com", ".gcp.databricks.com", "dynamics.com", "salesforce.com")):
        loc = "Cloud database"
    else:
        loc = "Database (on-premises or private network)"
    gateway = ("Yes" if loc in ("Network share", "Local file", "Database (on-premises or private network)")
               else "Possibly (if on a private network)" if loc == "Cloud VM" else "No" if loc else "")
    return stype, loc, gateway


def analyze_m(text, ctx):
    """All data sources referenced directly in one M query."""
    masked, quoted = m_mask(text)
    calls = [(m.start(), m.group(1), m.end() - 1) for m in M_CALL_RE.finditer(masked)]
    sources, consumed, native = [], set(), []
    for pos, fn, open_idx in calls:
        if fn == "Value.NativeQuery":
            args, _ = m_call_args(text, masked, open_idx)
            sql = m_value(args[1], ctx) if len(args) > 1 else ""
            native.append((pos, sql if isinstance(sql, str) else str(sql)))
            continue
        if fn not in M_CONNECTORS or pos in consumed:
            continue
        args, close = m_call_args(text, masked, open_idx)
        if args and "Binary.FromText" in args[0]:        # 'Enter Data' tables: data embedded in the M itself
            sources.append({"source_type": "Entered data (typed into Power BI)", "connector": "Enter Data",
                            "server": "", "database": "", "schema": "", "object": "", "file_or_url": "",
                            "options": "", "custom_sql": "", "_pos": pos, "_end": close})
            consumed.update(p2 for p2, _, _ in calls if pos < p2 < close)
            continue
        stype, names = M_CONNECTORS[fn]
        vals = {names[k] if k < len(names) else f"arg{k + 1}": m_value(a, ctx) for k, a in enumerate(args)}
        src = {"source_type": stype, "connector": fn, "server": "", "database": "", "schema": "", "object": "",
               "file_or_url": "", "options": "", "custom_sql": "", "_pos": pos, "_end": close}
        for key in ("server", "database", "connection"):
            v = vals.get(key)
            if isinstance(v, str):
                src["server" if key == "connection" else key] = v
        if isinstance(vals.get("warehouse"), str):
            src["options"] = f"warehouse={vals['warehouse']}"
        if isinstance(vals.get("http_path"), str):
            src["options"] = f"http_path={vals['http_path']}"
        f = vals.get("file") if "file" in vals else vals.get("url")
        if isinstance(f, dict) and "__call__" in f:
            if f["__call__"] in FILE_WRAPPERS:        # e.g. Excel.Workbook(File.Contents(...)) -> one source
                for p2, fn2, _ in calls:
                    if fn2 == f["__call__"] and pos < p2 < close:
                        consumed.add(p2)
            f = f.get("value")
        if isinstance(f, str):
            src["file_or_url"] = f
        if isinstance(vals.get("sql"), str):
            src["custom_sql"] = vals["sql"]
        opts = vals.get("options")
        if isinstance(opts, dict):
            for k in QUERY_OPTION_KEYS:
                if isinstance(opts.get(k), str):
                    src["custom_sql"] = opts[k]
            extra = {k: v for k, v in opts.items() if k not in QUERY_OPTION_KEYS and isinstance(v, (str, int, float))}
            if extra:
                src["options"] = ", ".join(filter(None, [src["options"]] + [f"{k}={v}" for k, v in extra.items()]))
        sources.append(src)

    # navigation steps belong to the source they follow
    for i, s in enumerate(sources):
        nxt = sources[i + 1]["_pos"] if i + 1 < len(sources) else len(text)
        nav = m_navigation(text, masked, s["_end"], nxt)
        for k in ("database", "schema", "object"):
            if nav.get(k) and not s[k]:
                s[k] = nav[k]
    # Value.NativeQuery(...) = custom SQL on the source before it
    for pos, sql in native:
        before = [s for s in sources if s["_pos"] < pos]
        if before:
            before[-1]["custom_sql"] = sql
        else:
            sources.append({"source_type": "Native query on another query", "connector": "Value.NativeQuery",
                            "server": "", "database": "", "schema": "", "object": "", "file_or_url": "",
                            "options": "", "custom_sql": sql, "_pos": pos, "_end": pos})
    if not sources and "Binary.FromText" in masked and "Binary.Decompress" in masked:
        sources.append({"source_type": "Entered data (typed into Power BI)", "connector": "Enter Data",
                        "server": "", "database": "", "schema": "", "object": "", "file_or_url": "",
                        "options": "", "custom_sql": "", "_pos": 0, "_end": 0})

    # other queries this one reads from (staging queries, shared queries, functions)
    names = {q for _, q in quoted}
    no_fields = re.sub(r"\[[^\[\]=,]*\]", lambda m: " " * len(m.group(0)), masked)   # drop [Column] field access
    names |= {m.group(1) for m in M_IDENT_RE.finditer(no_fields)}
    refs = [q for q in ctx["queries"] if q in names and q != ctx["self"] and q not in ctx["steps"]
            and q not in ctx["params"]]
    return sources, refs


def run_data_sources(R):
    """Builds the Data_Sources, Custom_SQL and Source_Inventory sheets and adds source columns to Tables."""
    for row in R["partitions"]:                 # mask secrets everywhere M is shown
        row["source"] = mask_secrets(row.get("source", ""))
    for row in R["expressions"]:
        row["expression"] = mask_secrets(row.get("expression", ""))
    for row in R["data_sources"]:
        row["connection_string"] = mask_secrets(row.get("connection_string", ""))

    models = sorted({r["model"] for r in R["partitions"]} | {r["model"] for r in R["expressions"]})
    rows = []
    for model in models:
        params, queries = {}, {}
        for e in R["expressions"]:
            if e["model"] != model:
                continue
            pv = m_param_value(e.get("expression", ""))
            if pv is not None:
                params[e["name"]] = pv
            elif str(e.get("kind", "m")).lower() in ("m", "", "0"):
                queries[e["name"]] = ("Shared query", e.get("expression", ""))
        parts = [p for p in R["partitions"] if p["model"] == model]
        for p in parts:
            if str(p.get("kind", "")).lower() in ("m", "query", "") and p.get("source"):
                queries.setdefault(p["table"], ("Table", p["source"]))
        ds_by_name = {d["name"]: d for d in R["data_sources"] if d["model"] == model}

        cache, refs_of = {}, {}

        def no_source(qname):
            refs = refs_of.get(qname) or []
            return {"source_type": "Built in M (no external source)", "connector": "",
                    "via": ("uses: " + ", ".join(refs)) if refs else ""}

        def sources_of(qname, stack=()):
            """Own sources + sources of referenced queries (staging / shared / functions)."""
            if qname in cache:
                return cache[qname]
            if qname in stack or len(stack) > 12:
                return []
            text = queries[qname][1]
            ctx = {"params": params, "used": {}, "steps": m_steps(text), "queries": queries, "self": qname}
            own, refs = analyze_m(text, ctx)
            refs_of[qname] = refs
            for s in own:
                s["parameters_used"] = ", ".join(f"{k}={v}" for k, v in ctx["used"].items())
                s["via"] = ""
            result = list(own)
            for ref in refs:
                for s in sources_of(ref, stack + (qname,)):
                    s2 = dict(s)
                    s2["via"] = ref + (" > " + s["via"] if s["via"] else "")
                    result.append(s2)
            cache[qname] = result
            return result

        def emit(table, kind, mode, src, m_text):
            stype, loc, gw = classify_location(src) if src.get("connector") else (src["source_type"], "", "")
            rows.append({
                "model": model, "table": table, "query_kind": kind, "storage_mode": mode,
                "source_type": stype, "connector": src.get("connector", ""),
                "server": mask_secrets(src.get("server", "")), "database": src.get("database", ""),
                "schema": src.get("schema", ""), "object": src.get("object", ""),
                "file_or_url": mask_secrets(src.get("file_or_url", "")),
                "options": mask_secrets(src.get("options", "")),
                "location": loc, "gateway_likely": gw,
                "has_custom_sql": "Yes" if src.get("custom_sql") else "No",
                "custom_sql": mask_secrets(src.get("custom_sql", "")),
                "parameters_used": src.get("parameters_used", ""), "via_query": src.get("via", ""),
                "m_expression": m_text,
            })

        done_tables = set()
        for p in parts:
            kind, table, mode = str(p.get("kind", "")).lower(), p["table"], p.get("mode", "")
            if (table, kind) in done_tables and kind in ("m", "calculated"):
                continue                                   # incremental-refresh partitions repeat the query
            done_tables.add((table, kind))
            blank = {"source_type": "", "connector": ""}
            if kind == "calculated":
                expr = p.get("source", "")
                label = "Field parameter" if "NAMEOF" in expr.upper() else "DAX calculated table"
                emit(table, "Table", mode, dict(blank, source_type=label), expr)
            elif kind in ("calculationgroup",):
                emit(table, "Table", mode, dict(blank, source_type="Calculation group"), "")
            elif kind == "entity" or p.get("entity_name"):
                via = p.get("expression_source", "")
                base = sources_of(via) if via in queries else []
                for s in base or [dict(blank, source_type="Direct Lake / dataflow entity")]:
                    s = dict(s)
                    s["object"] = ".".join(x for x in (p.get("schema_name", ""), p.get("entity_name", "")) if x)
                    s["via"] = via
                    emit(table, "Table", mode, s, queries.get(via, ("", ""))[1])
            elif kind == "query":                          # legacy provider partition: SQL + data source
                ds = ds_by_name.get(p.get("data_source", ""), {})
                sql = p.get("source", "")
                internal = re.fullmatch(r"\s*SELECT \* FROM \[[^\]]+\]\s*", sql or "")
                cs = ds.get("connection_string", "")
                if cs.startswith("(encrypted"):
                    stype, server, database = "Legacy data source", cs, ""
                else:
                    stype, server, database = parse_connection_string(cs)
                src = {"source_type": stype, "connector": "Provider data source" if not cs.startswith("(") else "",
                       "server": server, "database": database, "options": "" if server else cs,
                       "custom_sql": "" if internal else sql}
                emit(table, "Table", mode, src, sql)
            elif table in queries and queries[table][0] == "Table":
                found = sources_of(table)
                for s in found or [no_source(table)]:
                    emit(table, "Table", mode, s, queries[table][1])
        for qname, (qkind, text) in queries.items():
            if qkind != "Shared query":
                continue
            is_fn = bool(re.match(r"\s*\(.*\)\s*(as\s+\w+\s*)?=>", text, re.S))
            for s in sources_of(qname) or [dict(no_source(qname), source_type="Function (no external source)")
                                           if is_fn else no_source(qname)]:
                emit(qname, "Function" if is_fn else "Shared query (not a table)", "", s, text)
        for name, val in params.items():
            rows.append({"model": model, "table": name, "query_kind": "Parameter", "storage_mode": "",
                         "source_type": "Parameter", "connector": "", "server": "", "database": "", "schema": "",
                         "object": "", "file_or_url": "", "options": f"value={mask_secrets(str(val))}",
                         "location": "", "gateway_likely": "", "has_custom_sql": "No", "custom_sql": "",
                         "parameters_used": "", "via_query": "", "m_expression": ""})
    R["data_source_rows"] = rows

    # Custom_SQL sheet
    R["custom_sql"] = [{k: r[k] for k in ("model", "table", "query_kind", "source_type", "server", "database",
                                          "via_query", "custom_sql")} for r in rows if r["has_custom_sql"] == "Yes"]
    for r in R["custom_sql"]:
        r["sql_lines"] = r["custom_sql"].count("\n") + 1

    # Source_Inventory: one row per distinct connection
    inv = {}
    for r in rows:
        if r["query_kind"] == "Parameter" or not r["connector"]:
            continue
        key = (r["source_type"], r["server"].lower(), r["database"].lower(), r["file_or_url"].lower())
        it = inv.setdefault(key, {"source_type": r["source_type"], "server": r["server"], "database": r["database"],
                                  "file_or_url": r["file_or_url"], "location": r["location"],
                                  "gateway_likely": r["gateway_likely"], "_tables": [], "_models": set(),
                                  "_modes": set(), "_sql": 0, "_objects": set()})
        if r["query_kind"] == "Table":
            it["_tables"].append(f"{r['model']}: {r['table']}")
        it["_models"].add(r["model"])
        if r["storage_mode"]:
            it["_modes"].add(r["storage_mode"])
        if r["object"]:
            it["_objects"].add(".".join(x for x in (r["schema"], r["object"]) if x))
        it["_sql"] += r["has_custom_sql"] == "Yes"
    R["source_inventory"] = sorted(({
        "source_type": v["source_type"], "server": v["server"], "database": v["database"],
        "file_or_url": v["file_or_url"], "location": v["location"], "gateway_likely": v["gateway_likely"],
        "tables_loaded": len(set(v["_tables"])), "models": len(v["_models"]),
        "storage_modes": ", ".join(sorted(v["_modes"])), "queries_with_custom_sql": v["_sql"],
        "source_objects": ", ".join(sorted(v["_objects"])), "tables": "; ".join(sorted(set(v["_tables"]))),
        "model_names": "; ".join(sorted(v["_models"])),
    } for v in inv.values()), key=lambda x: (x["source_type"], x["server"], x["database"], x["file_or_url"]))

    # add a short source summary to the Tables sheet
    by_table = defaultdict(list)
    for r in rows:
        if r["query_kind"] == "Table":
            by_table[(r["model"], r["table"])].append(r)
    for t in R["tables"]:
        srcs = by_table.get((t["model"], t["table"]), [])
        t["source_type"] = ", ".join(dict.fromkeys(s["source_type"] for s in srcs if s["source_type"]))
        t["source"] = "; ".join(dict.fromkeys(
            " / ".join(x for x in (s["server"], s["database"], ".".join(y for y in (s["schema"], s["object"]) if y),
                                   s["file_or_url"]) if x) for s in srcs if s["connector"]))
        t["has_custom_sql"] = "Yes" if any(s["has_custom_sql"] == "Yes" for s in srcs) else "No"


# ===========================================================================
# PART 5 - LINEAGE: semantic model -> reports -> dashboards (local files and Power BI Service)
# ===========================================================================
def build_lineage(R, service=None):
    """Model_Lineage, Report_Lineage, Dashboard_Tiles and the Service_* sheets."""
    ids = R.get("_lineage_ids") or {}
    report_model = ids.get("report_model", {})
    report_ds, model_ds, report_ids = ids.get("report_ds", {}), ids.get("model_ds", {}), ids.get("report_ids", {})
    svc = service or {}
    ds_by_id = {d["dataset_id"]: d for d in svc.get("datasets", [])}
    rep_by_id = {r["report_id"]: r for r in svc.get("reports", [])}
    id_to_model = {v: k for k, v in model_ds.items() if v}
    id_to_report = {v: k for k, v in report_ids.items() if v}
    overview = {(o["type"], o["name"]): o for o in R["overview"]}

    pages, visuals, used = defaultdict(int), defaultdict(int), defaultdict(set)
    for p in R["pages"]:
        pages[p["report"]] += 1
    for v in R["visuals"]:
        visuals[v["report"]] += 1
    for r in R.get("page_visual_measures", []):
        if r["usage"] == "Direct" and r["measure"]:
            used[r["report"]].add(r["measure"])
    tiles_by_report, tiles_by_ds = defaultdict(list), defaultdict(list)
    for t in svc.get("tiles", []):
        if t["report_id"]:
            tiles_by_report[t["report_id"]].append(t)
        if t["dataset_id"]:
            tiles_by_ds[t["dataset_id"]].append(t)

    def svc_model_name(dsid):
        d = ds_by_id.get(dsid)
        return f"{d['workspace']} / {d['dataset']}" if d else ""

    # ---- Report_Lineage
    rows = []
    for (otype, rname), o in overview.items():
        if otype != "Report":
            continue
        rid = report_ids.get(rname, "")
        s = rep_by_id.get(rid, {})
        dsid = report_ds.get(rname) or s.get("dataset_id", "")
        model = report_model.get(rname) or ""
        sm = str(o.get("semantic_model", ""))
        conn = ("Own model (inside the .pbix)" if sm.startswith("(embedded") else
                "Live connection to a shared model" if sm.startswith("Live connection") or (dsid and not model_ds.get(model)) else
                "PBIP project" if o.get("format", "").startswith(("PBIR", "Legacy")) else "")
        if model and model_ds.get(model) and model_ds.get(model) == dsid and not sm.startswith("(embedded"):
            conn = "Live connection to a shared model"
        tiles = tiles_by_report.get(rid, [])
        rows.append({
            "workspace": s.get("workspace", ""), "report": s.get("report") or rname, "report_id": rid,
            "semantic_model": model or (svc_model_name(dsid) + " (not analysed)" if svc_model_name(dsid) else ""),
            "dataset_id": dsid, "connection": conn, "pages": pages.get(rname, 0), "visuals": visuals.get(rname, 0),
            "measures_used": len(used.get(rname, ())),
            "dashboards": "; ".join(sorted({f"{t['workspace']} / {t['dashboard']}" for t in tiles})),
            "dashboard_tiles": len(tiles), "export_status": s.get("export_status", "Local file"),
            "web_url": s.get("web_url", ""), "analysed": "Yes"})
    for rid, s in rep_by_id.items():
        if rid in id_to_report:
            continue
        tiles = tiles_by_report.get(rid, [])
        rows.append({
            "workspace": s["workspace"], "report": s["report"], "report_id": rid,
            "semantic_model": id_to_model.get(s["dataset_id"]) or svc_model_name(s["dataset_id"]),
            "dataset_id": s["dataset_id"],
            "connection": "Paginated report" if s.get("report_type") == "PaginatedReport" else "Not downloaded",
            "pages": "", "visuals": "",
            "measures_used": "", "dashboards": "; ".join(sorted({f"{t['workspace']} / {t['dashboard']}" for t in tiles})),
            "dashboard_tiles": len(tiles), "export_status": s.get("export_status", ""), "web_url": s.get("web_url", ""),
            "analysed": "No"})
    R["report_lineage"] = sorted(rows, key=lambda r: (r["workspace"], str(r["semantic_model"]), r["report"]))

    # ---- Model_Lineage
    src_by_model = defaultdict(list)
    for d in R.get("data_source_rows", []):
        if d["query_kind"] == "Table" and d["connector"]:
            label = d["source_type"] + ": " + " / ".join(x for x in (d["server"], d["database"], d["file_or_url"]) if x)
            if label not in src_by_model[d["model"]]:
                src_by_model[d["model"]].append(label)
    svc_src = defaultdict(list)
    for s in svc.get("datasources", []):
        label = s["datasource_type"] + ": " + " / ".join(x for x in (s["server"], s["database"], s["url"], s["path"]) if x)
        label += " (gateway)" if s.get("gateway_id") else ""
        if label not in svc_src[s["dataset_id"]]:
            svc_src[s["dataset_id"]].append(label)
    issues = defaultdict(lambda: defaultdict(int))
    for x in R.get("dax_issues", []):
        issues[x["model"]][x["rule"]] += 1
        issues[x["model"]][x["severity"]] += 1
    n_measures = defaultdict(int)
    for m in R["measures"]:
        n_measures[m["model"]] += 1

    def model_row(mname, dsid, analysed_from):
        d = ds_by_id.get(dsid, {})
        reps = sorted({r for r, mm in report_model.items() if mm == mname and mname} |
                      {f"{s['workspace']} / {s['report']} (not downloaded)" for rid, s in rep_by_id.items()
                       if dsid and s["dataset_id"] == dsid and rid not in id_to_report})
        rep_ids = {report_ids.get(r) for r in reps} | {rid for rid, s in rep_by_id.items() if dsid and s["dataset_id"] == dsid}
        tiles = [t for t in svc.get("tiles", []) if (dsid and t["dataset_id"] == dsid) or t["report_id"] in rep_ids]
        iss = issues.get(mname, {})
        return {
            "workspace": d.get("workspace", ""), "semantic_model": mname or svc_model_name(dsid), "dataset_id": dsid,
            "analysed_from": analysed_from, "configured_by": d.get("configured_by", ""),
            "storage_mode": d.get("storage_mode", ""), "last_refresh_status": d.get("last_refresh_status", ""),
            "last_refresh_end": d.get("last_refresh_end", ""), "reports": len(reps), "report_names": "; ".join(reps),
            "dashboards": len({t["dashboard_id"] for t in tiles}),
            "dashboard_names": "; ".join(sorted({f"{t['workspace']} / {t['dashboard']}" for t in tiles})),
            "dashboard_tiles": len(tiles), "measures": n_measures.get(mname, ""),
            "unused_measures": ("not checked - no report using it was analysed" if iss.get("DAX100")
                                else (iss.get("DAX101", 0) + iss.get("DAX102", 0)) if mname else ""),
            "broken_dax": iss.get("Error", 0) if mname else "",
            "data_sources": "; ".join(src_by_model.get(mname, [])),
            "service_data_sources": "; ".join(svc_src.get(dsid, [])), "web_url": d.get("web_url", "")}

    mrows = []
    for (otype, mname), o in overview.items():
        if otype == "Semantic model":
            mrows.append(model_row(mname, model_ds.get(mname, ""), o.get("format", "")))
    for dsid in ds_by_id:
        if dsid not in id_to_model:
            why = ("Not analysed - inventory only (run without --no-download, or add --admin-scan)"
                   if not svc.get("download_dir") else
                   "Not analysed - no downloadable report contains it (try --admin-scan)")
            mrows.append(model_row("", dsid, why))
    R["model_lineage"] = sorted(mrows, key=lambda r: (r["workspace"], str(r["semantic_model"])))

    # ---- Dashboard_Tiles
    trows = []
    for t in svc.get("tiles", []):
        rname = (id_to_report.get(t["report_id"]) or rep_by_id.get(t["report_id"], {}).get("report", "")
                 or ("" if t["report_id"] or t["dataset_id"] else "(no report - text, image, video or web tile)"))
        trows.append({"workspace": t["workspace"], "dashboard": t["dashboard"], "tile": t["tile"],
                      "report": rname, "semantic_model": report_model.get(rname) or id_to_model.get(t["dataset_id"])
                      or svc_model_name(t["dataset_id"]), "report_id": t["report_id"], "dataset_id": t["dataset_id"],
                      "tile_id": t["tile_id"], "dashboard_id": t["dashboard_id"]})
    R["dashboard_tiles"] = trows

    # ---- Service inventory
    inv = []
    for d in svc.get("datasets", []):
        inv.append({"workspace": d["workspace"], "item_type": "Semantic model", "name": d["dataset"],
                    "id": d["dataset_id"], "semantic_model": "", "owner_or_status": d["configured_by"],
                    "last_refresh": f"{d['last_refresh_status']} {d['last_refresh_end']}".strip(),
                    "analysed_as": id_to_model.get(d["dataset_id"], ""), "web_url": d["web_url"]})
    for r in svc.get("reports", []):
        inv.append({"workspace": r["workspace"], "item_type": "Report" if r["report_type"] != "PaginatedReport"
                    else "Paginated report", "name": r["report"], "id": r["report_id"],
                    "semantic_model": svc_model_name(r["dataset_id"]), "owner_or_status": r["export_status"],
                    "last_refresh": "", "analysed_as": id_to_report.get(r["report_id"], ""), "web_url": r["web_url"]})
    for d in svc.get("dashboards", []):
        inv.append({"workspace": d["workspace"], "item_type": "Dashboard", "name": d["dashboard"],
                    "id": d["dashboard_id"], "semantic_model": "", "owner_or_status": "", "last_refresh": "",
                    "analysed_as": "", "web_url": d["web_url"]})
    R["service_inventory"] = sorted(inv, key=lambda r: (r["workspace"], r["item_type"], r["name"]))
    R["service_datasources"] = list(svc.get("datasources", []))
    R["service_errors"] = list(svc.get("errors", []))
