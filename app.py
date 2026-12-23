import base64, io, json, os, zipfile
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
years must have EVERY policy year in the BI table. income = total survival income that year. premium excludes GST.
Copy figures exactly as plain numbers. Use null for anything not shown. Use guaranteed values, except ssv."""

def ask(client, model, content):
    r = client.responses.create(model=model, store=False, input=[{"role": "user", "content": content}],
                                text={"format": {"type": "json_object"}})
    return json.loads(r.output_text)

def extract(client, model, files):
    parts = [{"type": "input_file", "filename": f.name,
              "file_data": "data:application/pdf;base64," + base64.b64encode(f.getvalue()).decode()} for f in files]
    return ask(client, model, parts + [{"type": "input_text", "text": EXTRACT}])

def num(v): return v if isinstance(v, (int, float)) else 0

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
    ai = ask(client, model, [{"type": "input_text", "text": f"""{prompt}
BAJAJ DATA: {json.dumps(facts(b))}
COMPETITOR DATA: {json.dumps(facts(c))}
TEMPLATE (column A labels by row): {json.dumps(labels)}
Return JSON: {{"sheets":{{"<sheet name>":{{"<row>":{{"B":"","C":"","D":"","E":"","advantage":"bajaj|competitor|condition|neutral"}}}}}},
"analysis":{{"Executive summary":[],"Top 5 Bajaj advantages":[],"Top 5 competitor advantages":[],"Critical differences for sales":[],
"Why choose each and suitable customers":[],"Objections and evidence-based responses":[],"Unbiased conclusion":[],"Limitations and assumptions":[]}}}}
Fill every listed row, using only the columns that have a header. Use "{NA}" when unknown. List fewer than 5 advantages if only fewer are supported."""}])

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
                     18: d["initial_death_benefit"], 19: f"='IRR FORMULA'!{irr_ref}"}.items():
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
                f"=I{r}-H{r}", f"=S{r}-P{r}"]
        for k, v in enumerate(vals, 1):
            x = ws.cell(r, k, v); x._style = copy(ws.cell(5, k)._style)

    # IRR sheet keeps its own net cash flow and IRR formulas
    ws = wb["IRR FORMULA"]
    for r, v in {3: b["annual_premium"], 4: b["ppt"], 5: next((y["year"] for y in b["years"] if num(y.get("income"))), NA),
                 6: sum(1 for y in b["years"] if num(y.get("income"))), 7: totals(b)["maturity"],
                 8: max(num(y.get("income")) for y in b["years"]), 9: max(num(y.get("income")) for y in c["years"])}.items():
        ws[f"B{r}"] = v
    last = max(14 + n, ws.max_row)
    for r in range(14, last + 1):
        t = r - 14
        for k in range(1, 10): ws.cell(r, k)._style = copy(ws.cell(14, k)._style)
        ws.cell(r, 1, t)
        for start, data in ((2, by), (6, cy)):
            ws.cell(r, start, -num(data.get(t + 1, {}).get("premium")))
            ws.cell(r, start + 1, num(data.get(t, {}).get("income")))
            ws.cell(r, start + 2, num(data.get(t, {}).get("maturity")))
        ws[f"E{r}"], ws[f"I{r}"] = f"=SUM(B{r}:D{r})", f"=SUM(F{r}:H{r})"
    ws["B10"], ws["B11"] = f"=IRR(E14:E{last})", f"=IRR(I14:I{last})"

    flags = checks(b, c)
    ws = wb.create_sheet("AI Analysis")
    ws.column_dimensions["A"].width = 120
    for title, items in [("Automatic data checks", flags or ["No mismatches detected"])] + list(ai["analysis"].items()):
        ws.append([title]); ws.cell(ws.max_row, 1).font = Font(bold=True)
        for item in items if isinstance(items, list) else [items]:
            ws.append([str(item)]); x = ws.cell(ws.max_row, 1)
            x.alignment, x.data_type = Alignment(wrap_text=True, vertical="top"), "s"
        ws.append([])
    out = io.BytesIO(); wb.save(out)
    return out.getvalue(), flags

def main():
    st.set_page_config(page_title="BI Comparison", page_icon="📊", layout="wide")
    st.title("Insurance BI Comparison")
    if os.getenv("APP_PASSWORD") and st.text_input("Password", type="password") != os.getenv("APP_PASSWORD"):
        st.stop()
    key = os.getenv("OPENAI_API_KEY") or st.sidebar.text_input("OpenAI API key", type="password")
    model = st.sidebar.text_input("Model", os.getenv("OPENAI_MODEL", "gpt-6-sol"))
    a, z = st.columns(2)
    bajaj = a.file_uploader("Bajaj Life BI (+ brochure)", type="pdf", accept_multiple_files=True)
    others = z.file_uploader("Competitor BIs (one PDF per company)", type="pdf", accept_multiple_files=True)
    prompt = st.text_area("Comparison prompt", open("prompt.txt", encoding="utf-8").read(), height=260)
    if st.button("Create comparison", type="primary", disabled=not (key and bajaj and others)):
        try:
            client, results = OpenAI(api_key=key), []
            with st.spinner("Reading BIs and comparing. This can take several minutes."):
                b = extract(client, model, bajaj)
                for f in others:
                    c = extract(client, model, [f])
                    data, flags = compare(client, model, prompt, b, c)
                    results.append((f"Bajaj_vs_{f.name[:-4]}.xlsx", data, flags))
            st.session_state.results = results
        except Exception as e:
            st.error(f"Comparison failed: {e}")
    res = st.session_state.get("results", [])
    for name, data, flags in res:
        for m in flags: st.warning(m)
        st.download_button(f"Download {name}", data, name)
    if len(res) > 1:
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w") as f:
            for name, data, _ in res: f.writestr(name, data)
        st.download_button("Download all (zip)", z.getvalue(), "comparisons.zip")

if __name__ == "__main__":
    main()
