import base64, io, json, os, re, zipfile
from xml.sax.saxutils import escape
from copy import copy
import streamlit as st
from openai import OpenAI
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment, Font

NA = "Not Available in Provided Documents"
FILL = {"bajaj": "C6EFCE", "competitor": "FFC7CE", "condition": "FFEB9C"}
YEAR_KEYS = ["premium", "accrued_booster", "base_income", "booster_income", "income", "maturity", "death", "gsv", "ssv", "surrender"]

EXTRACT = f"""Read this insurance Benefit Illustration (and any brochure) and return JSON:
{{"company":"","product":"","variant":"","uin":"","quotation_no":"","customer_name":"","age":0,"gender":"",
"annual_premium":0,"ppt":0,"policy_term":0,"headline_total_benefit":null,"initial_death_benefit":0,
"other_facts":"every other condition, rider, WOP, loan, surrender, tax, exclusion, payout option, with page numbers",
"years":[{{"year":1,{",".join(f'"{k}":0' for k in YEAR_KEYS)}}}]}}
years must have EVERY policy year in the BI table. income = total survival income that year. maturity = only the lump sum / return of premium, never including that year's income, even if the BI column combines them. premium excludes GST.
Copy figures exactly as plain numbers. Use null for anything not shown. Use guaranteed values, except ssv."""

def ask(client, model, content):
    r = client.responses.create(model=model, store=False, input=[{"role": "user", "content": content}],
                                text={"format": {"type": "json_object"}})
    return json.loads(r.output_text)

def extract_once(client, model, files):
    parts = [{"type": "input_file", "filename": f.name,
              "file_data": "data:application/pdf;base64," + base64.b64encode(f.getvalue()).decode()} for f in files]
    d = ask(client, model, parts + [{"type": "input_text", "text": EXTRACT}])
    for k in ["age", "annual_premium", "ppt", "policy_term", "headline_total_benefit", "initial_death_benefit"]:
        if d.get(k) is not None: d[k] = num(d[k])
    d["years"] = [r for r in d.get("years") or [] if r.get("year") not in (None, "")]
    if not d["years"]:
        names = ", ".join(f.name for f in files)
        raise ValueError(f"No year-wise benefit table found in {names}. Upload the customer's Benefit Illustration (BI) PDF, not only the brochure.")
    for r in d["years"]:
        for k in ["year"] + YEAR_KEYS:
            if r.get(k) is not None: r[k] = num(r[k])
        r["year"] = int(r["year"])
    return d

def strip_income_from_maturity(d):
    """Some BIs print a maturity column that already includes the yearly income. Count income only once."""
    rows = [r for r in d["years"] if num(r.get("income")) and num(r.get("maturity")) >= num(r.get("income"))]
    if len(rows) > 1:
        for r in rows: r["maturity"] = num(r["maturity"]) - num(r["income"])

def extract(client, model, files):
    d, e = extract_once(client, model, files), extract_once(client, model, files)
    diff = [k for k in ["annual_premium", "ppt", "policy_term", "headline_total_benefit", "initial_death_benefit"] if d.get(k) != e.get(k)]
    other = {r["year"]: r for r in e["years"]}
    diff += [f"year {r['year']} {k}" for r in d["years"] for k in YEAR_KEYS if r.get(k) != other.get(r["year"], {}).get(k)]
    d["digit_mismatch"] = diff
    strip_income_from_maturity(d)
    return d

def num(v):
    if isinstance(v, (int, float)): return v
    try: return float(str(v).replace(",", "").replace("₹", "").replace("Rs.", "").strip())
    except ValueError: return 0

def flows(d):
    y = {r["year"]: r for r in d["years"]}
    n = max(y)
    return [-num(y.get(t + 1, {}).get("premium")) + num(y.get(t, {}).get("income")) + num(y.get(t, {}).get("maturity")) for t in range(n + 1)]

def irr(cf):
    lo, hi = -0.99, 1.0
    f = lambda r: sum(c / (1 + r) ** t for t, c in enumerate(cf))
    if f(lo) * f(hi) > 0: return None
    for _ in range(100):
        m = (lo + hi) / 2
        lo, hi = (m, hi) if f(lo) * f(m) > 0 else (lo, m)
    return m

def totals(d):
    s = lambda k: sum(num(r.get(k)) for r in d["years"])
    return {"premiums": s("premium"), "income": s("income"), "maturity": s("maturity"),
            "benefits": s("income") + s("maturity"), "irr": irr(flows(d))}

def checks(b, c):
    out = [f"Inputs differ: {k} ({b["company"]} {b.get(k)}, {c["company"]} {c.get(k)})" for k in
           ["age", "gender", "annual_premium", "ppt", "policy_term"] if b.get(k) != c.get(k)]
    for d in (b, c):
        t, name = totals(d), d["company"]
        if len(d["years"]) != d["policy_term"]: out.append(f"{name}: {len(d['years'])} years read, policy term is {d['policy_term']}")
        if t["premiums"] != num(d["annual_premium"]) * num(d["ppt"]): out.append(f"{name}: premium schedule does not equal annual premium x PPT")
        h = d.get("headline_total_benefit")
        if h and abs(h - t["benefits"]) > 1: out.append(f"{name}: BI headline {h:,.0f} vs year-wise sum {t['benefits']:,.0f}")
    return out

def put(ws, ref, value):
    cell = ws[ref]
    if type(cell).__name__ == "MergedCell": return
    if isinstance(value, str) and re.fullmatch(r"-?\d[\d,]{0,14}(\.\d+)?", value) and len(value) <= 12:
        value = num(value)
    cell.value = value
    if isinstance(value, str) and value.startswith("=") and not ref.startswith(("B", "C", "T", "U")):
        cell.data_type = "s"

def compare(client, model, prompt, b, c):
    wb = load_workbook("template.xlsx")
    comp = c["company"]
    sheets = wb.sheetnames[:5] + ["Sources & Notes"]
    for ws in wb:
        for row in ws.iter_rows():
            for x in row:
                if type(x).__name__ == "MergedCell": continue
                x.comment = None
                if isinstance(x.value, str) and not x.value.startswith("="):
                    x.value = re.sub(r"Tata AIA|Tata|(?i:Bajaj Life|Bajaj)", lambda m: comp if m.group(0).startswith("Tata") else b["company"], x.value)
    # remove all sample customer data before filling
    labels = {}
    for name in sheets:
        ws = wb[name]
        labels[name] = {"header": [x.value for x in ws[4]], "rows": {r: ws.cell(r, 1).value for r in range(5, ws.max_row + 1)}}
        for row in ws.iter_rows(min_row=5, min_col=2):
            for x in row:
                if type(x).__name__ != "MergedCell": x.value = None
        ws["A1"] = f"{name.upper()} | {b["company"].upper()} vs {comp.upper()}"
        ws["A2"] = "Based only on the uploaded benefit illustrations. AI-generated: verify before use."
    ws = wb["Feature Wise"]; ws["B4"] = f"{b['company']} – {b['product']}"; ws["C4"] = f"{comp} – {c['product']}"
    for name in ["Executive Summary", "Financial Comparison"]:
        wb[name]["B4"], wb[name]["C4"] = ws["B4"].value, ws["C4"].value

    facts = lambda d: {**{k: v for k, v in d.items() if k != "years"}, "calculated": totals(d), "years": d["years"]}
    # column names and labels that the AI rewrites for these two BIs
    heads = {}
    for sh in wb:
        for row in sh.iter_rows(max_row=13 if sh.title == "IRR FORMULA" else 4):
            for x in row:
                if x.row > 2 and isinstance(x.value, str) and not x.value.startswith("="):
                    heads[f"{sh.title}!{x.coordinate}"] = x.value
    ai = ask(client, model, [{"type": "input_text", "text": f"""{prompt}
The two BIs can be from ANY insurers. Wherever the instructions or template say "Bajaj", read it as PRODUCT A ({b["company"]}); "competitor" means PRODUCT B ({comp}). Do not mention Bajaj unless one of the BIs is Bajaj's. Favour neither. In "advantage", "bajaj" means product A and "competitor" means product B.
PRODUCT A DATA: {json.dumps(facts(b))}
PRODUCT B DATA: {json.dumps(facts(c))}
Follow the instructions above strictly. Write amounts as digits only, without currency signs. Add no feature, claim or advice that the data does not support.
TEMPLATE (column A labels by row): {json.dumps(labels)}
HEADINGS (from an older sample, may name other products): {json.dumps(heads)}
In "headings", return every one of these keys with text rewritten for the two BIs above: correct company, product and column names. Keep the meaning of each column.
Return JSON: {{"headings":{{"<key>":""}},"sheets":{{"<sheet name>":{{"<row>":{{"B":"","C":"","D":"","E":"","advantage":"bajaj|competitor|condition|neutral"}}}}}}}}
Fill every listed row, using only the columns that have a header. Use "{NA}" when unknown."""}])

    for ref, text in ai.get("headings", {}).items():
        if ref in heads and text:
            sh, cell = ref.split("!")
            put(wb[sh], cell, str(text))

    for name in sheets:
        ws = wb[name]
        width = len([h for h in labels[name]["header"] if h])
        for r, cols in ai["sheets"].get(name, {}).items():
            if int(r) not in labels[name]["rows"]: continue
            for col in "BCDE"[:width - 1]:
                put(ws, f"{col}{r}", str(cols.get(col, NA)))
            colour = FILL.get(cols.get("advantage"))
            if colour and width > 3:
                ws[f"D{r}"].fill = PatternFill("solid", fgColor=colour)

    # key figures come from code, not the model
    ws = wb["Executive Summary"]
    for col, d, irr_ref in (("B", b, "B10"), ("C", c, "B11")):
        t = totals(d)
        for r, v in {8: d["annual_premium"], 9: d["ppt"], 10: t["premiums"], 12: d["policy_term"],
                     13: sum(1 for y in d["years"] if num(y.get("income"))), 14: max(num(y.get("income")) for y in d["years"]),
                     15: t["income"], 16: t["maturity"], 17: d.get("headline_total_benefit") or NA,
                     18: d["initial_death_benefit"], 19: NA if t["irr"] is None else t["irr"]}.items():
            put(ws, f"{col}{r}", v)

    ws = wb["BI Rate Comparison"]
    by, cy = {y["year"]: y for y in b["years"]}, {y["year"]: y for y in c["years"]}
    n = max(max(by), max(cy))
    for row in ws.iter_rows(min_row=5):
        for x in row: x.value = None
    for i in range(1, n + 1):
        r, p, q = i + 4, by.get(i, {}), cy.get(i, {})
        vals = [i, num(b["age"]) + i] + [p.get("premium"), q.get("premium"), p.get("accrued_booster"), p.get("base_income"),
                p.get("booster_income"), p.get("income"), q.get("income"), p.get("maturity"), q.get("maturity"), p.get("death"),
                q.get("death"), p.get("gsv"), p.get("ssv"), p.get("surrender"), q.get("gsv"), q.get("ssv"), q.get("surrender"),
                num(q.get("income")) - num(p.get("income")), num(q.get("surrender")) - num(p.get("surrender"))]
        for k, v in enumerate(vals, 1):
            x = ws.cell(r, k, v); x._style = copy(ws.cell(5, k)._style)

    ib, ic = totals(b)["irr"], totals(c)["irr"]
    fc = wb["Financial Comparison"]
    for col, d in (("B", b), ("C", c)):
        t = totals(d)
        first = next((y["year"] for y in d["years"] if num(y.get("income"))), None)
        count = sum(1 for y in d["years"] if num(y.get("income")))
        top = max(num(y.get("income")) for y in d["years"])
        head = d.get("headline_total_benefit")
        for r in range(5, fc.max_row + 1):
            label = str(fc.cell(r, 1).value).strip().lower()
            value = {"annual premium": d["annual_premium"], "premium payment term": d["ppt"],
                     "total premiums": t["premiums"], "policy term": d["policy_term"], "income period": count,
                     "annual income": top, "maturity / rop": t["maturity"],
                     "total benefits – bi headline": head or NA,
                     "total benefits – line-item arithmetic": t["benefits"],
                     "gross bi benefit multiple": round((head or t["benefits"]) / t["premiums"], 6) if t["premiums"] else NA,
                     "initial death benefit": d["initial_death_benefit"]}.get(label)
            if label.startswith("total income"): value = t["income"]
            if "irr" in label: value = NA if t["irr"] is None else t["irr"]
            if value is not None: put(fc, f"{col}{r}", value)
    for sheet, cells in ((wb["Executive Summary"], ("B19", "C19")),):
        for ref, value in zip(cells, (ib, ic)):
            sheet[ref] = NA if value is None else value
            sheet[ref].number_format = "0.00%"
    for r in range(5, fc.max_row + 1):
        if "irr" in str(fc.cell(r, 1).value).lower():
            for col in "BC": fc[f"{col}{r}"].number_format = "0.00%"

    flags = checks(b, c)
    for sheet in wb:
        for row in sheet.iter_rows():
            for x in row:
                if isinstance(x.value, str) and not x.value.startswith("="):
                    x.value = re.sub(r"(₹|\$|\bRs\.?|\bINR\b)\s*(?=\d)", "", x.value)
                if type(x).__name__ != "MergedCell":
                    x.number_format = x.number_format.replace("₹", "").replace('"$"', "").replace("$", "")
    for d in (b, c):
        m = d.get("digit_mismatch")
        if m: flags.append(f"{d['company']}: two readings differ, check in PDF: {', '.join(m[:15])} ({len(m)} total)")
    shown = irr_sheet(wb, b, c)
    link_formulas(wb, b, c, shown)
    out = io.BytesIO(); wb.save(out)
    return cache_values(out.getvalue(), wb, shown), flags, shown

def irr_sheet(wb, b, c):
    """Year-wise cash flows with =IRR formulas. Returns formula results so they can be saved in the file."""
    ws, src, shown = wb.create_sheet("IRR FORMULA"), wb["BI Rate Comparison"], {}
    ws["A1"] = "IRR CALCULATION | premium at start of year, income and maturity at end of year"
    ws["A1"].font = Font(bold=True, size=13)
    names = [b["company"], c["company"]]
    head = ["Year"] + [f"{n} {x}" for n in names for x in ("premium", "income", "maturity", "net cash flow")]
    for k, text in enumerate(head, 1):
        ws.cell(6, k, text)._style = copy(src["A4"]._style)
        ws.column_dimensions["ABCDEFGHI"[k - 1]].width = 30 if k == 1 else 18
    data = [{y["year"]: y for y in d["years"]} for d in (b, c)]
    n = max(max(x) for x in data)
    for t in range(n + 1):
        r = t + 7
        ws.cell(r, 1, t)
        for start, col, years in ((2, "E", data[0]), (6, "I", data[1])):
            digits = [-num(years.get(t + 1, {}).get("premium")), num(years.get(t, {}).get("income")), num(years.get(t, {}).get("maturity"))]
            for i, value in enumerate(digits):
                x = ws.cell(r, start + i, value); x.number_format = "#,##0;-#,##0;0"
            first, last = "ABCDEFGHI"[start - 1], "ABCDEFGHI"[start + 1]
            ws[f"{col}{r}"] = f"=SUM({first}{r}:{last}{r})"
            ws[f"{col}{r}"].number_format = "#,##0;-#,##0;0"
            shown["IRR FORMULA", f"{col}{r}"] = sum(digits)
    for row, name, col, d, fin, ref in ((3, names[0], "E", b, "B", "B19"), (4, names[1], "I", c, "C", "C19")):
        ws[f"A{row}"] = f"{name} IRR"
        ws[f"B{row}"] = f"=IRR({col}7:{col}{n + 7})"
        ws[f"B{row}"].number_format = "0.00%"
        value = totals(d)["irr"]
        shown["IRR FORMULA", f"B{row}"] = value
        fc = wb["Financial Comparison"]
        cells = [(wb["Executive Summary"], ref)] + [(fc, f"{fin}{r}") for r in range(5, fc.max_row + 1) if "irr" in str(fc.cell(r, 1).value).lower()]
        for sheet, target in cells:
            sheet[target] = f"='IRR FORMULA'!B{row}"
            sheet[target].number_format = "0.00%"
            shown[sheet.title, target] = value
    return shown

def link_formulas(wb, b, c, shown):
    """Replace calculated values with visible formulas that trace back to the BI Rate Comparison sheet."""
    ex, fc, rate, irrs = (wb[n] for n in ("Executive Summary", "Financial Comparison", "BI Rate Comparison", "IRR FORMULA"))
    R = "'BI Rate Comparison'!"
    def setf(ws, ref, formula, value):
        if type(ws[ref]).__name__ == "MergedCell": return
        ws[ref] = formula
        shown[ws.title, ref] = value
    n = max(y["year"] for d in (b, c) for y in d["years"])
    last = n + 4
    for r in range(5, last + 1):
        v = lambda col: num(rate[f"{col}{r}"].value)
        if r > 5: setf(rate, f"B{r}", f"=B{r - 1}+1", num(b["age"]) + r - 4)
        if v("H") and v("H") == v("F") + v("G"): setf(rate, f"H{r}", f"=F{r}+G{r}", v("H"))
        if v("P") and v("P") == max(v("N"), v("O")): setf(rate, f"P{r}", f"=MAX(N{r},O{r})", v("P"))
        for col, x, y in (("T", "I", "H"), ("U", "S", "P")):
            setf(rate, f"{col}{r}", f"={x}{r}-{y}{r}", num(shown.get((rate.title, f"{x}{r}"), rate[f"{x}{r}"].value)) - num(shown.get((rate.title, f"{y}{r}"), rate[f"{y}{r}"].value)))
    for t in range(n + 1):
        r = t + 7
        for cols, src in ((("B", "C", "D"), ("C", "H", "J")), (("F", "G", "H"), ("D", "I", "K"))):
            for i, (col, source) in enumerate(zip(cols, src)):
                row = t + 5 if i == 0 else t + 4
                if (i == 0 and t < n) or (i > 0 and t > 0):
                    setf(irrs, f"{col}{r}", f"={'-' if i == 0 else ''}{R}{source}{row}", num(irrs[f"{col}{r}"].value))
    vals = {}
    for col, d, prem, inc, mat, death in (("B", b, "C", "H", "J", "L"), ("C", c, "D", "I", "K", "M")):
        t = totals(d)
        rng = lambda x: f"{R}{x}5:{x}{last}"
        top = max(num(y.get("income")) for y in d["years"])
        count = sum(1 for y in d["years"] if num(y.get("income")))
        head = d.get("headline_total_benefit")
        v = {8: d["annual_premium"], 9: d["ppt"], 10: t["premiums"], 13: count, 14: top, 15: t["income"], 16: t["maturity"],
             17: head or NA, 18: d["initial_death_benefit"], 19: t["irr"]}
        vals[col] = v
        setf(ex, f"{col}9", f'=COUNTIF({rng(prem)},">0")', sum(1 for y in d["years"] if num(y.get("premium"))))
        setf(ex, f"{col}10", f"=SUM({rng(prem)})", v[10])
        setf(ex, f"{col}13", f'=COUNTIF({rng(inc)},">0")', count)
        setf(ex, f"{col}14", f"=MAX({rng(inc)})", top)
        setf(ex, f"{col}15", f"=SUM({rng(inc)})", v[15])
        setf(ex, f"{col}16", f"=SUM({rng(mat)})", v[16])
        if v[18] == num(rate[f"{death}5"].value): setf(ex, f"{col}18", f"={R}{death}5", v[18])
        by_label = {"annual premium": 8, "premium payment term": 9, "total premiums": 10, "income period": 13, "annual income": 14,
                    "maturity / rop": 16, "total benefits – bi headline": 17, "initial death benefit": 18}
        lines = {}
        for r in range(5, fc.max_row + 1):
            label = str(fc.cell(r, 1).value).strip().lower()
            if label.startswith("total income") and "advantage" not in label: by_label[label] = 15
            if label in by_label: setf(fc, f"{col}{r}", f"='Executive Summary'!{col}{by_label[label]}", v[by_label[label]])
            if "line-item" in label:
                lines[r] = t["benefits"]
                setf(fc, f"{col}{r}", f"='Executive Summary'!{col}15+'Executive Summary'!{col}16", t["benefits"])
            if "multiple" in label and t["premiums"]:
                setf(fc, f"{col}{r}", f"=IFERROR('Executive Summary'!{col}17/'Executive Summary'!{col}10,('Executive Summary'!{col}15+'Executive Summary'!{col}16)/'Executive Summary'!{col}10)", (head or t["benefits"]) / t["premiums"])
                fc[f"{col}{r}"].number_format = "0.00"
    for r in range(5, fc.max_row + 1):
        label = str(fc.cell(r, 1).value).lower()
        row = 14 if "annual income advantage" in label else 15 if "total income advantage" in label else None
        if row:
            diff = vals["C"][row] - vals["B"][row]
            setf(fc, f"B{r}", f"=MAX('Executive Summary'!B{row}-'Executive Summary'!C{row},0)", max(-diff, 0))
            setf(fc, f"C{r}", f"=MAX('Executive Summary'!C{row}-'Executive Summary'!B{row},0)", max(diff, 0))
    # difference column and number-bearing text cells
    names = {"B": b["company"].replace('"', ""), "C": c["company"].replace('"', "")}
    for r in (8, 9, 10, 13, 14, 15, 16, 17, 18):
        x, y = vals["B"][r], vals["C"][r]
        if isinstance(x, str) or isinstance(y, str): continue
        text = "Same" if x == y else f"{names['C' if y > x else 'B']} higher by {abs(y - x):,.0f}"
        setf(ex, f"D{r}", f'=IF(B{r}=C{r},"Same",IF(C{r}>B{r},"{names["C"]}","{names["B"]}")&" higher by "&TEXT(ABS(C{r}-B{r}),"#,##0"))', text)
    ex["A15"] = "Total income (all years)"
    keys = (("annual premium", 8), ("total premium", 10), ("total income", 15), ("year total income", 15), ("annual income", 14),
            ("maturity", 16), ("headline", 17), ("initial death", 18), ("irr", 19))
    for sheet in (wb["Feature Wise"], wb["Differentiators"]):
        for r in range(5, sheet.max_row + 1):
            label = str(sheet.cell(r, 1).value).lower()
            row = next((i for k, i in keys if k in label), None)
            if not row or "composition" in label: continue
            for col in "BC":
                value, fmt = vals[col][row], "0.00%" if row == 19 else "#,##0"
                if not isinstance(value, (int, float)): continue
                setf(sheet, f"{col}{r}", f"=TEXT('Executive Summary'!{col}{row},\"{fmt}\")", f"{value:.2%}" if row == 19 else f"{value:,.0f}")

def cache_values(data, wb, shown):
    """openpyxl saves formulas without results; add them so every viewer shows the numbers."""
    names = {f"xl/worksheets/sheet{i}.xml": ws.title for i, ws in enumerate(wb, 1)}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            content, sheet = src.read(item.filename), names.get(item.filename)
            if sheet:
                def fill(m):
                    v = shown.get((sheet, m.group(2)))
                    if isinstance(v, (int, float)): return m.group(1) + f"<v>{v}</v>"
                    if isinstance(v, str): return m.group(1).replace("<c ", '<c t="str" ', 1) + f"<v>{escape(v)}</v>"
                    return m.group(0)
                content = re.sub(r'(<c r="([A-Z]+[0-9]+)"[^>]*><f>[^<]*</f>)<v\s*(?:/>|></v>)', fill, content.decode()).encode()
            dst.writestr(item, content)
    return out.getvalue()

def unreconciled(flags_data):
    """Companies whose year-wise total is far from the BI's printed total."""
    bad = []
    for d in flags_data:
        h, total = num(d.get("headline_total_benefit")), totals(d)["benefits"]
        if h and abs(h - total) > 0.005 * h:
            bad.append(f"{d['company']}: BI printed total {h:,.0f}, year-wise sum {total:,.0f}")
    return bad

def preview(data, shown):
    wb = load_workbook(io.BytesIO(data))
    names = wb.sheetnames
    for tab, name in zip(st.tabs(names), names):
        rows = [["" if v is None else f"{v:.2%}" if isinstance(v, float) and -1 < v < 1 else str(v) for v in [shown.get((name, x.coordinate), x.value) for x in r]]
                for r in wb[name].iter_rows()]
        rows = [r for r in rows if any(r)]
        tab.dataframe(rows, use_container_width=True, hide_index=True)

def main():
    st.set_page_config(page_title="Bajaj Life BI Helper", page_icon="📊", layout="wide")
    st.title("Bajaj Life BI Helper")
    st.caption("Developed by Manish | Emp code: 450221 | manish.269@bajajlife.com | Mobile: 8882227764")
    pw = st.secrets.get("APP_PASSWORD")
    if not pw or st.text_input("Password", type="password") != pw:
        st.stop()
    key = st.secrets.get("OPENAI_API_KEY")
    model = st.secrets.get("OPENAI_MODEL", "gpt-6-sol")
    if not key: st.error("OPENAI_API_KEY is missing in Secrets."); st.stop()
    a, z = st.columns(2)
    bajaj = a.file_uploader("First BI (any company, + brochure)", type="pdf", accept_multiple_files=True)
    others = z.file_uploader("Compare with (any company, one BI per PDF)", type="pdf", accept_multiple_files=True)
    if st.button("Create comparison", type="primary", disabled=not (bajaj and others)):
        st.session_state.pop("results", None)
        try:
            client, results = OpenAI(api_key=key), []
            prompt = open("prompt.txt", encoding="utf-8").read()
            with st.spinner("Comparing BIs. This can take several minutes."):
                b = extract(client, model, bajaj)
                for f in others:
                    c = extract(client, model, [f])
                    data, flags, shown = compare(client, model, prompt, b, c)
                    bad = unreconciled([b, c])
                    safe = lambda t: re.sub(r"[^A-Za-z0-9]+", "_", str(t))[:30].strip("_")
                    name = f"{'CHECK_' if bad else ''}{safe(b['company'])}_vs_{safe(c['company'])}_{len(results) + 1}.xlsx"
                    results.append((name, data, [f"DO NOT SHARE, totals do not match. {m}" for m in bad] + flags, shown))
            st.session_state.results = results
        except Exception as e:
            st.error(f"Comparison failed: {e}")
    for i, (name, data, flags, shown) in enumerate(st.session_state.get("results", [])):
        st.subheader(name[:-5].replace("_", " "))
        for m in flags: (st.error if m.startswith("DO NOT SHARE") else st.warning)(m)
        st.download_button("Download Excel sheet", data, name, key=f"dl{i}", type="primary")
        preview(data, shown)

if __name__ == "__main__":
    main()
