import json
import re
import os
import sys

import openpyxl
import pandas as pd

EXCEL_PATH = "Data/cfpb_data.xlsx"
HTML_PATH = "index.html"

REGION_MAP = {
    "TX":"South","FL":"South","GA":"South","NC":"South","VA":"South","MD":"South",
    "DC":"South","TN":"South","AL":"South","SC":"South","MS":"South","AR":"South",
    "LA":"South","KY":"South","WV":"South","OK":"South","DE":"South",
    "CA":"West","WA":"West","AZ":"West","CO":"West","OR":"West","NV":"West",
    "UT":"West","NM":"West","HI":"West","AK":"West","ID":"West","MT":"West","WY":"West",
    "NY":"Northeast","PA":"Northeast","NJ":"Northeast","MA":"Northeast","CT":"Northeast",
    "RI":"Northeast","NH":"Northeast","VT":"Northeast","ME":"Northeast",
    "IL":"Midwest","OH":"Midwest","MI":"Midwest","MN":"Midwest","MO":"Midwest",
    "WI":"Midwest","IN":"Midwest","IA":"Midwest","KS":"Midwest","NE":"Midwest",
    "ND":"Midwest","SD":"Midwest",
}

MONTH_ABBR = ['','Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']


# ── Complaints sheet helpers ────────────────────────────────────────────────

def fmt_num(n):
    return f"{int(n):,}"

def fmt_pct(p):
    return f"{p:.1f}%"

def fmt_days(d):
    return f"{d:.1f} days"

def excel_serial_to_date(s):
    return pd.to_datetime("1899-12-30") + pd.to_timedelta(s, unit="D")

def load_complaints(xlsx_path):
    df = pd.read_excel(xlsx_path)
    df["Date received"] = excel_serial_to_date(df["Date received"])
    df["Company_Response_Date"] = excel_serial_to_date(df["Company_Response_Date"])
    df["year"] = df["Date received"].dt.year
    df["month"] = df["Date received"].dt.month
    df["ym"] = df["year"] * 100 + df["month"]
    return df

def calc_kpis(df):
    total = len(df)
    timely_pct = (df["Timely response?"] == "Yes").mean() * 100
    avg_days = df["Response_Time_Days"].mean()
    peak_year = int(df["year"].value_counts().idxmax())
    date_min = df["Date received"].min()
    date_max = df["Date received"].max()
    date_range = f"{MONTH_ABBR[date_min.month]} {date_min.year} – {MONTH_ABBR[date_max.month]} {date_max.year}"
    return {
        "total": fmt_num(total),
        "timely_pct": fmt_pct(timely_pct),
        "avg_days": fmt_days(avg_days),
        "peak_year": str(peak_year),
        "date_range": date_range,
    }

def calc_monthly_rolling(df):
    grp = df.groupby(["year","month"]).size().reset_index(name="c")
    grp = grp.sort_values(["year","month"])
    items = [f"{{y:{r.year},m:{r.month},c:{r.c}}}" for _, r in grp.iterrows()]
    return "[" + ",".join(items) + "]"

def calc_yearly(df):
    grp = df.groupby("year").size()
    years = sorted(grp.index.tolist())
    labels = "[" + ",".join(f"'{y}'" for y in years) + "]"
    data = "[" + ",".join(str(grp[y]) for y in years) + "]"
    return labels, data

def calc_state_data(df):
    states = {}
    for state, sg in df.groupby("State"):
        if not isinstance(state, str) or len(state) != 2:
            continue
        total = len(sg)
        unresolved = int((sg["Company response to consumer"].str.contains("In progress", na=False)).sum())
        untimely = int((sg["Timely response?"] == "No").sum())
        avg_rt = float(sg["Response_Time_Days"].mean()) if "Response_Time_Days" in sg else 0.0
        timely_pct = float((sg["Timely response?"] == "Yes").mean() * 100)
        region = REGION_MAP.get(state, "Other")
        unresolved_pct = round(unresolved / total * 100, 1) if total > 0 else 0.0
        states[state] = {
            "total": total, "unresolved": unresolved, "untimely": untimely,
            "avg_rt": round(avg_rt, 1), "region": region,
            "timely_pct": round(timely_pct, 1), "unresolved_pct": unresolved_pct,
        }
    lines = []
    for k, v in sorted(states.items()):
        lines.append(f'  "{k}":{{"total":{v["total"]},"unresolved":{v["unresolved"]},"untimely":{v["untimely"]},"avg_rt":{v["avg_rt"]},"region":"{v["region"]}","timely_pct":{v["timely_pct"]},"unresolved_pct":{v["unresolved_pct"]}}}')
    return "{\n" + ",\n".join(lines) + "\n}"

def calc_subprod_data(df):
    result = {}
    for prod, pg in df.groupby("Product"):
        sp_counts = pg["Sub-product"].value_counts()
        sp_counts = sp_counts[sp_counts > 0]
        labels = list(sp_counts.index[:8])
        data = [int(x) for x in sp_counts.values[:8]]
        result[prod] = {"labels": labels, "data": data}
    lines = []
    for k, v in result.items():
        lbl = json.dumps(v["labels"])
        dat = json.dumps(v["data"])
        lines.append(f'  {json.dumps(k)}:{{labels:{lbl},data:{dat}}}')
    return "{\n" + ",\n".join(lines) + "\n}"

def calc_per_product_monthly(df):
    TARGET_PRODUCTS = {
        "Checking or savings account": "M_CHECK",
        "Credit card or prepaid card": "M_CC",
        "Credit reporting, credit repair services, or other personal consumer reports": "M_CR",
        "Mortgage": "M_MORT",
        "Money transfer, virtual currency, or money service": "M_MT",
    }
    ym_range = sorted(df["ym"].unique())
    result = {}
    for prod, var in TARGET_PRODUCTS.items():
        pg = df[df["Product"] == prod]
        counts = pg.groupby("ym").size()
        vals = [int(counts.get(ym, 0)) for ym in ym_range]
        result[var] = "[" + ",".join(str(v) for v in vals) + "]"
    return result


# ── Company sheet helpers ───────────────────────────────────────────────────

def load_company_sheet(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb["Company"]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    headers = rows[0]
    company_rows = []
    for row in rows[1:]:
        if row[0] is None:
            continue
        d = dict(zip(headers, row))
        try:
            d["Market_Share_Percent"] = float(d["Market_Share_Percent"] or 0)
            d["Complaint_Count"] = int(d["Complaint_Count"] or 0)
            d["Timely_Response_Rate"] = float(d["Timely_Response_Rate"] or 0)
            d["Avg_Response_Time_Days"] = float(d["Avg_Response_Time_Days"] or 0)
            d["Complaints_per_1pct_Share"] = float(d["Complaints_per_1pct_Share"] or 0)
            d["Reputation_Score"] = int(d["Reputation_Score"] or 0)
            d["Enforcement_History"] = str(d["Enforcement_History"] or "No")
            d["Company_Size_Tier"] = str(d["Company_Size_Tier"] or "Unknown")
        except (TypeError, ValueError):
            continue
        d["regulatory_flag"] = d["Enforcement_History"] == "Yes" and d["Timely_Response_Rate"] < 0.80
        company_rows.append(d)
    return company_rows

def calc_c4_kpis(company_rows, total_complaints):
    n = len(company_rows)
    avg_rate = sum(r["Timely_Response_Rate"] for r in company_rows) / n if n else 0
    avg_days = sum(r["Avg_Response_Time_Days"] for r in company_rows) / n if n else 0
    attention = sum(1 for r in company_rows if r["regulatory_flag"])
    return {
        "total_companies": n, "total_complaints": total_complaints,
        "avg_timely_response_rate": round(avg_rate, 4),
        "avg_response_time_days": round(avg_days, 2),
        "companies_needing_attention": attention,
    }

def calc_c4_dist(company_rows):
    buckets = [0, 0, 0, 0, 0]
    for r in company_rows:
        rate = r["Timely_Response_Rate"]
        if rate < 0.60: buckets[0] += 1
        elif rate < 0.70: buckets[1] += 1
        elif rate < 0.80: buckets[2] += 1
        elif rate < 0.90: buckets[3] += 1
        else: buckets[4] += 1
    return {"labels": ["<60%", "60-70%", "70-80%", "80-90%", "90-100%"], "counts": buckets}

def calc_c4_scatter(company_rows):
    return [
        {"x": round(r["Market_Share_Percent"] * 100, 4), "y": r["Complaint_Count"],
         "tier": r["Company_Size_Tier"], "id": r["Company_ID_1081"]}
        for r in company_rows
    ]

def calc_c4_enforce(company_rows):
    yes = [r for r in company_rows if r["Enforcement_History"] == "Yes"]
    no = [r for r in company_rows if r["Enforcement_History"] != "Yes"]
    def agg(rows):
        if not rows:
            return {"avg_response_time": 0, "avg_timely_rate": 0}
        return {
            "avg_response_time": round(sum(r["Avg_Response_Time_Days"] for r in rows) / len(rows), 2),
            "avg_timely_rate": round(sum(r["Timely_Response_Rate"] for r in rows) / len(rows) * 100, 2),
        }
    return {"yes": agg(yes), "no": agg(no)}

def calc_c4_top50(company_rows):
    return sorted(company_rows, key=lambda r: r["Complaint_Count"], reverse=True)[:50]

def calc_c4_top10(company_rows):
    return sorted(company_rows, key=lambda r: r["Complaints_per_1pct_Share"], reverse=True)[:10]


# ── Patch helpers ───────────────────────────────────────────────────────────

def replace_block(html, pattern, replacement, flags=re.DOTALL):
    new_html, n = re.subn(pattern, replacement, html, count=1, flags=flags)
    if n == 0:
        print(f"  WARNING: pattern not found: {pattern[:60]}")
    return new_html


# ── Main ────────────────────────────────────────────────────────────────────

def main():
    if not os.path.exists(EXCEL_PATH):
        print(f"Error: {EXCEL_PATH} not found. Run from project root.", file=sys.stderr)
        sys.exit(1)
    if not os.path.exists(HTML_PATH):
        print(f"Error: {HTML_PATH} not found. Run from project root.", file=sys.stderr)
        sys.exit(1)

    print("Loading complaints data...")
    df = load_complaints(EXCEL_PATH)
    print(f"  {len(df):,} complaint rows loaded")

    print("Loading company data...")
    company_rows = load_company_sheet(EXCEL_PATH)
    print(f"  {len(company_rows):,} company rows loaded")

    print("Calculating metrics...")
    kpis = calc_kpis(df)
    mr = calc_monthly_rolling(df)
    ry_labels, _ = calc_yearly(df)
    state_data = calc_state_data(df)
    subprod_data = calc_subprod_data(df)
    per_prod = calc_per_product_monthly(df)

    c4_kpis = calc_c4_kpis(company_rows, len(df))
    c4_top50 = calc_c4_top50(company_rows)
    c4_top10 = calc_c4_top10(company_rows)
    c4_dist = calc_c4_dist(company_rows)
    c4_scatter = calc_c4_scatter(company_rows)
    c4_enforce = calc_c4_enforce(company_rows)

    print(f"Reading {HTML_PATH}...")
    html = open(HTML_PATH, encoding="utf-8").read()

    print("Patching Tabs 1-3 KPIs...")
    html = replace_block(html, r'class="kpi-val[^"]*"[^>]*>\s*62,516\s*<', f'class="kpi-val fira">{kpis["total"]}<')
    html = replace_block(html, r'class="kpi-val[^"]*"[^>]*>\s*93\.8%\s*<', f'class="kpi-val fira">{kpis["timely_pct"]}<')
    html = replace_block(html, r'class="kpi-val[^"]*"[^>]*>\s*15\.1 days\s*<', f'class="kpi-val fira">{kpis["avg_days"]}<')
    html = replace_block(html, r'class="kpi-val[^"]*"[^>]*>\s*2022\s*<', f'class="kpi-val fira">{kpis["peak_year"]}<')
    html = re.sub(
        r'(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{4}\s*[–\-]\s*(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{4}',
        kpis["date_range"], html
    )

    print("Patching JS data blocks (Tabs 1-3)...")
    html = replace_block(html, r'const MR\s*=\s*\[[^;]+\]', f'const MR = {mr}')
    html = replace_block(html, r'const RY_LABELS\s*=\s*\[[^;]+\]', f'const RY_LABELS = {ry_labels}')
    html = replace_block(html, r'const STATE_DATA\s*=\s*\{[^;]+\}', f'const STATE_DATA = {state_data}')
    html = replace_block(html, r'const SUBPROD_DATA\s*=\s*\{[^;]+\}', f'const SUBPROD_DATA = {subprod_data}')
    for var, arr in per_prod.items():
        html = replace_block(html, rf'const {var}\s*=\s*\[[^;]+\]', f'const {var} = {arr}')

    print("Patching JS data blocks (Tab 4)...")
    html = replace_block(html, r'const C4_KPIS\s*=\s*\{[^;]+\}', f'const C4_KPIS = {json.dumps(c4_kpis)}')
    html = replace_block(html, r'const C4_TOP50\s*=\s*\[[^;]*\]', f'const C4_TOP50 = {json.dumps(c4_top50)}')
    html = replace_block(html, r'const C4_TOP10\s*=\s*\[[^;]*\]', f'const C4_TOP10 = {json.dumps(c4_top10)}')
    html = replace_block(html, r'const C4_DIST\s*=\s*\{[^;]+\}', f'const C4_DIST = {json.dumps(c4_dist)}')
    html = replace_block(html, r'const C4_SCATTER\s*=\s*\[[^;]*\]', f'const C4_SCATTER = {json.dumps(c4_scatter)}')
    html = replace_block(html, r'const C4_ENFORCE\s*=\s*\{[^;]+\}', f'const C4_ENFORCE = {json.dumps(c4_enforce)}')

    print(f"Writing {HTML_PATH}...")
    open(HTML_PATH, "w", encoding="utf-8").write(html)
    print("Done. Dashboard refreshed.")
    print(f"  Companies: {c4_kpis['total_companies']} | Attention: {c4_kpis['companies_needing_attention']}")
    print(f"  Complaints: {kpis['total']} | Timely: {kpis['timely_pct']} | Avg days: {kpis['avg_days']}")


if __name__ == "__main__":
    main()
