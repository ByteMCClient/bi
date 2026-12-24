import base64, io, json, os, re, zipfile
from copy import copy
import streamlit as st
from openai import OpenAI
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill, Alignment, Font

NA = "Not Available in Provided Documents"
FILL = {"bajaj": "C6EFCE", "competitor": "FFC7CE", "condition": "FFEB9C"}
YEAR_KEYS = ["premium", "accrued_booster", "base_income", "booster_income", "income", "maturity", "death", "gsv", "ssv", "surrender"]

EXTRACT = f"""Read this insurance Benefit Illustration (and any brochure) and return JSON:
{{"company":"","product":"","variant":"","uin":"","quotation_no":"","customer_name":"","age":0,"gender":"",
"annual_premium":0,"ppt":0,"policy_term":0,"headline_total_benefit":null,"initial_death_benefit":0,
"other_facts":"every other condition, rider, WOP, loan, surrender, tax, exclusion, payout option, with page numbers",
"years":[{{"year":1,{",".join(f'"{k}":0' for k in YEAR_KEYS)}}}]}}
years must have EVERY policy year in the BI table. income = total survival income that year. premium excludes GST.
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
    for r in d["years"]:
        for k in ["year"] + YEAR_KEYS:
            if r.get(k) is not None: r[k] = num(r[k])
        r["year"] = int(r["year"])
    return d

def extract(client, model, files):
    d, e = extract_once(client, model, files), extract_once(client, model, files)
    diff = [k for k in ["annual_premium", "ppt", "policy_term", "headline_total_benefit", "initial_death_benefit"] if d.get(k) != e.get(k)]
    other = {r["year"]: r for r in e["years"]}
    diff += [f"year {r['year']} {k}" for r in d["years"] for k in YEAR_KEYS if r.get(k) != other.get(r["year"], {}).get(k)]
    d["digit_mismatch"] = diff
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
    out = [f"Inputs differ: {k} (Bajaj {b.get(k)}, competitor {c.get(k)})" for k in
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
                    x.value = x.value.replace("Tata AIA", comp).replace("Tata", comp)
    # remove all sample customer data before filling
    labels = {}
    for name in sheets:
        ws = wb[name]
        labels[name] = {"header": [x.value for x in ws[4]], "rows": {r: ws.cell(r, 1).value for r in range(5, ws.max_row + 1)}}
        for row in ws.iter_rows(min_row=5, min_col=2):
            for x in row:
                if type(x).__name__ != "MergedCell": x.value = None
        ws["A1"] = f"{name.upper()} | BAJAJ LIFE vs {comp.upper()}"
        ws["A2"] = "Based only on the uploaded benefit illustrations. AI-generated: verify before use."
    ws = wb["Feature Wise"]; ws["B4"] = f"Bajaj Life – {b['product']}"; ws["C4"] = f"{comp} – {c['product']}"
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
BAJAJ DATA: {json.dumps(facts(b))}
COMPETITOR DATA: {json.dumps(facts(c))}
Follow the instructions above strictly. Write amounts as digits only, without currency signs. Add no feature, claim or advice that the data does not support.
TEMPLATE (column A labels by row): {json.dumps(labels)}
HEADINGS (from an older sample, may name other products): {json.dumps(heads)}
In "headings", return every one of these keys with text rewritten for the two BIs above: correct company, product and column names. Keep the meaning of each column.
Return JSON: {{"headings":{{"<key>":""}},"sheets":{{"<sheet name>":{{"<row>":{{"B":"","C":"","D":"","E":"","advantage":"bajaj|competitor|condition|neutral"}}}}}},
"analysis":{{"Executive summary":[],"Top 5 Bajaj advantages":[],"Top 5 competitor advantages":[],"Critical differences for sales":[],
"Why choose each and suitable customers":[],"Objections and evidence-based responses":[],"Unbiased conclusion":[],"Limitations and assumptions":[]}}}}
Fill every listed row, using only the columns that have a header. Use "{NA}" when unknown. List fewer than 5 advantages if only fewer are supported."""}])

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

    # IRR sheet keeps its own net cash flow and IRR formulas
    ws = wb["IRR FORMULA"]
    for r, v in {3: b["annual_premium"], 4: b["ppt"], 5: next((y["year"] for y in b["years"] if num(y.get("income"))), NA),
                 6: sum(1 for y in b["years"] if num(y.get("income"))), 7: totals(b)["maturity"],
                 8: max(num(y.get("income")) for y in b["years"]), 9: max(num(y.get("income")) for y in c["years"])}.items():
        ws[f"B{r}"] = v
    last = max(14 + n, ws.max_row)
    model_row = {k: ws.cell(14, k).value for k in (2, 3, 4, 6, 7, 8)}
    b3, b4, b5, b6, b7, b8, b9 = [num(ws[f"B{r}"].value) for r in range(3, 10)]
    cash = []
    for data, inc in ((by, b8), (cy, b9)):
        cash.append(all(
            num(data.get(t + 1, {}).get("premium")) == (b3 if t < b4 else 0)
            and num(data.get(t, {}).get("income")) == (inc if b5 <= t < b5 + b6 else 0)
            and num(data.get(t, {}).get("maturity")) == (b7 if t == b5 + b6 - 1 else 0)
            for t in range(last - 13)))
    for r in range(14, last + 1):
        t = r - 14
        for k in range(1, 10): ws.cell(r, k)._style = copy(ws.cell(14, k)._style)
        ws.cell(r, 1, t)
        for start, data, use_formula in ((2, by, cash[0]), (6, cy, cash[1])):
            digits = [-num(data.get(t + 1, {}).get("premium")), num(data.get(t, {}).get("income")), num(data.get(t, {}).get("maturity"))]
            for i, value in enumerate(digits):
                col = start + i
                if use_formula and str(model_row[col]).startswith("="):
                    value = Translator(model_row[col], origin=ws.cell(14, col).coordinate).translate_formula(ws.cell(r, col).coordinate)
                ws.cell(r, col).value = value
        ws[f"E{r}"], ws[f"I{r}"] = f"=SUM(B{r}:D{r})", f"=SUM(F{r}:H{r})"
    ws["B10"], ws["B11"] = f"=IRR(E14:E{last})", f"=IRR(I14:I{last})"

    # formulas go in the sheet; "shown" holds their results for the on-screen preview
    ib, ic = totals(b)["irr"], totals(c)["irr"]
    shown = {}
    ex, fc = wb["Executive Summary"], wb["Financial Comparison"]
    irr_cells = [(ex, "B19", "B10", ib), (ex, "C19", "B11", ic), (ws, "B10", None, ib), (ws, "B11", None, ic)]
    for r in range(5, fc.max_row + 1):
        if "irr" in str(fc.cell(r, 1).value).lower():
            irr_cells += [(fc, f"B{r}", "B10", ib), (fc, f"C{r}", "B11", ic)]
    for sheet, ref, source, value in irr_cells:
        if source: sheet[ref] = f"='IRR FORMULA'!{source}"
        sheet[ref].number_format = "0.00%"
        shown[sheet.title, ref] = NA if value is None else value
    for col, d in (("B", b), ("C", c)):
        t = totals(d)
        for row, formula, value in ((10, f"={col}8*{col}9", t["premiums"]), (15, f"={col}14*{col}13", t["income"])):
            if num(ex[f"{col}{8 if row == 10 else 14}"].value) * num(ex[f"{col}{9 if row == 10 else 13}"].value) == value:
                ex[f"{col}{row}"] = formula
                shown[ex.title, f"{col}{row}"] = value

    for r in range(14, last + 1):
        t = r - 14
        for start, total, data, col in ((2, "E", by, "B"), (6, "I", cy, "F")):
            digits = [-num(data.get(t + 1, {}).get("premium")), num(data.get(t, {}).get("income")), num(data.get(t, {}).get("maturity"))]
            for i, value in enumerate(digits):
                shown["IRR FORMULA", f"{'ABCDEFGHI'[start + i - 1]}{r}"] = value
            shown["IRR FORMULA", f"{total}{r}"] = sum(digits)

    flags = checks(b, c)
    ws = wb.create_sheet("AI Analysis")
    ws.column_dimensions["A"].width = 120
    for title, items in [("Automatic data checks", flags or ["No mismatches detected"])] + list(ai["analysis"].items()):
        ws.append([title]); ws.cell(ws.max_row, 1).font = Font(bold=True)
        for item in items if isinstance(items, list) else [items]:
            ws.append([str(item)]); x = ws.cell(ws.max_row, 1)
            x.alignment, x.data_type = Alignment(wrap_text=True, vertical="top"), "s"
        ws.append([])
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
    out = io.BytesIO(); wb.save(out)
    return cache_values(out.getvalue(), wb, shown), flags, shown

def cache_values(data, wb, shown):
    """Store each formula's result in the file, so it shows even before Excel recalculates."""
    names = {f"xl/worksheets/sheet{i}.xml": ws.title for i, ws in enumerate(wb, 1)}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            content = src.read(item.filename)
            sheet = names.get(item.filename)
            if sheet:
                def fill(m):
                    v = shown.get((sheet, m.group(2)))
                    return m.group(1) + f"<v>{v}</v>" if isinstance(v, (int, float)) else m.group(0)
                content = re.sub(r'(<c r="([A-Z]+[0-9]+)"[^>]*><f>[^<]*</f>)<v\s*(?:/>|></v>)', fill, content.decode()).encode()
            dst.writestr(item, content)
    return out.getvalue()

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
    bajaj = a.file_uploader("Bajaj Life BI (+ brochure)", type="pdf", accept_multiple_files=True)
    others = z.file_uploader("Competitor BIs (one PDF per company)", type="pdf", accept_multiple_files=True)
    if st.button("Create comparison", type="primary", disabled=not (bajaj and others)):
        st.session_state.pop("results", None)
        try:
            client, results = OpenAI(api_key=key), []
            prompt = open("prompt.txt", encoding="utf-8").read()
            with st.spinner("Comparing BIs. This can take several minutes."):
                b = extract(client, model, bajaj)
                for f in others:
                    data, flags, shown = compare(client, model, prompt, b, extract(client, model, [f]))
                    results.append((f"Bajaj_vs_{f.name[:-4]}.xlsx", data, flags, shown))
            st.session_state.results = results
        except Exception as e:
            st.error(f"Comparison failed: {e}")
    for i, (name, data, flags, shown) in enumerate(st.session_state.get("results", [])):
        st.subheader(name[:-5].replace("_", " "))
        for m in flags: st.warning(m)
        st.download_button("Download Excel sheet", data, name, key=f"dl{i}", type="primary")
        preview(data, shown)

if __name__ == "__main__":
    main()
