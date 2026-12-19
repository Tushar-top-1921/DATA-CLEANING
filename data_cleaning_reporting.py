"""
Data Cleaning & Reporting Automation
One script that takes a messy CSV, cleans it with a logged pipeline, and
automatically produces: cleaned CSV, cleaning log, charts, and an Excel report.

Usage:
    python data_cleaning_reporting.py                 # uses generated messy sample data
    python data_cleaning_reporting.py my_data.csv     # uses your own CSV (edit COLUMN CONFIG below)
"""
import os
import sys
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter

OUT = os.path.dirname(os.path.abspath(__file__))
CHARTS = os.path.join(OUT, "charts")
os.makedirs(CHARTS, exist_ok=True)
sns.set_theme(style="whitegrid")
rng = np.random.default_rng(11)

# ------------------------------------------------------------ COLUMN CONFIG
# Edit these if you use your own CSV.
NUMERIC_COLS = ["Quantity", "UnitPrice", "Discount_%"]
DATE_COLS = ["OrderDate"]
CATEGORY_COLS = ["Region", "Category", "PaymentMethod"]
TEXT_COLS = ["CustomerName", "Email"]
ID_COL = "OrderID"
REVENUE_COL = "Revenue"          # created by the pipeline


# ------------------------------------------------------------ SAMPLE MESSY DATA
def make_messy_data(n=1200):
    regions = ["North", "South", "East", "West"]
    cats = ["Electronics", "Clothing", "Home", "Books", "Sports"]
    pay = ["Card", "UPI", "Cash", "NetBanking"]
    names = ["Aarav Patil", "Isha Kulkarni", "Rohan Deshmukh", "Sneha Joshi", "Vikram More", "Pooja Shinde"]
    df = pd.DataFrame({
        "OrderID": np.arange(1001, 1001 + n),
        "OrderDate": pd.to_datetime("2026-01-01") + pd.to_timedelta(rng.integers(0, 330, n), unit="D"),
        "CustomerName": rng.choice(names, n),
        "Email": [f"user{i}@mail.com" for i in range(n)],
        "Region": rng.choice(regions, n),
        "Category": rng.choice(cats, n),
        "PaymentMethod": rng.choice(pay, n),
        "Quantity": rng.integers(1, 8, n).astype(float),
        "UnitPrice": rng.choice([199, 499, 999, 1499, 2999, 4999], n).astype(float),
        "Discount_%": rng.choice([0, 5, 10, 15, 20], n).astype(float),
    })
    # ---- inject real-world mess
    df["OrderDate"] = df["OrderDate"].dt.strftime("%Y-%m-%d")
    idx = rng.choice(n, 150, replace=False); df.loc[idx[:75], "OrderDate"] = pd.to_datetime(df.loc[idx[:75], "OrderDate"]).dt.strftime("%d/%m/%Y")
    df.loc[idx[75:], "OrderDate"] = pd.to_datetime(df.loc[idx[75:], "OrderDate"]).dt.strftime("%d %b %Y")
    df.loc[rng.choice(n, 40, replace=False), "OrderDate"] = "not available"
    for col, k in [("Quantity", 60), ("UnitPrice", 45), ("Discount_%", 80), ("Region", 50), ("Email", 30), ("CustomerName", 25)]:
        df.loc[rng.choice(n, k, replace=False), col] = np.nan
    df["Region"] = df["Region"].apply(lambda v: v if pd.isna(v) else rng.choice([v, v.lower(), v.upper(), " " + v + " "], p=[.6, .15, .15, .1]))
    df["Category"] = df["Category"].apply(lambda v: rng.choice([v, v.lower(), v + " ", v.upper()], p=[.6, .15, .15, .1]))
    df["PaymentMethod"] = df["PaymentMethod"].replace({"UPI": "upi"}).where(rng.random(n) > .1, "U.P.I")
    df["CustomerName"] = df["CustomerName"].apply(lambda v: v if pd.isna(v) else rng.choice([v, v.upper(), v.lower(), "  " + v]))
    df.loc[rng.choice(n, 12, replace=False), "Quantity"] = -3                     # invalid negatives
    df.loc[rng.choice(n, 8, replace=False), "UnitPrice"] = 999999                  # outlier prices
    df.loc[rng.choice(n, 10, replace=False), "Discount_%"] = 150                   # impossible discount
    df.loc[rng.choice(n, 5, replace=False), "Email"] = "invalid-email"
    df = pd.concat([df, df.sample(45, random_state=2)], ignore_index=True)         # exact duplicates
    return df.sample(frac=1, random_state=5).reset_index(drop=True)


# ------------------------------------------------------------ CLEANING PIPELINE
class CleaningLog:
    def __init__(self):
        self.rows = []

    def add(self, step, issue, count, action):
        self.rows.append({"Step": step, "Issue found": issue, "Rows/cells affected": int(count), "Action taken": action})

    def df(self):
        return pd.DataFrame(self.rows)


def clean(df: pd.DataFrame, log: CleaningLog) -> pd.DataFrame:
    df = df.copy()

    # 1. column names
    df.columns = [c.strip() for c in df.columns]

    # 2. exact duplicates, then duplicate IDs
    n = df.duplicated().sum(); df = df.drop_duplicates()
    log.add("1. Duplicates", "Exact duplicate rows", n, "Removed")
    n = df.duplicated(subset=ID_COL).sum(); df = df.drop_duplicates(subset=ID_COL, keep="first")
    log.add("1. Duplicates", f"Repeated {ID_COL}", n, "Kept first occurrence")

    # 3. text standardisation
    for c in TEXT_COLS:
        df[c] = df[c].astype("string").str.strip()
    df["CustomerName"] = df["CustomerName"].str.title()
    df["Email"] = df["Email"].str.lower()
    bad_email = (~df["Email"].fillna("").str.match(r"^[\w\.-]+@[\w\.-]+\.\w+$")) & df["Email"].notna()
    log.add("2. Text", "Invalid email format", bad_email.sum(), "Set to missing")
    df.loc[bad_email, "Email"] = pd.NA

    # 4. categorical standardisation
    before = {c: df[c].nunique() for c in CATEGORY_COLS}
    for c in CATEGORY_COLS:
        df[c] = df[c].astype("string").str.strip().str.title()
    df["PaymentMethod"] = df["PaymentMethod"].replace({"U.P.I": "UPI", "Upi": "UPI", "Netbanking": "NetBanking"})
    for c in CATEGORY_COLS:
        log.add("3. Categories", f"Inconsistent spelling/case in {c}", before[c] - df[c].nunique(),
                f"Standardised ({before[c]} -> {df[c].nunique()} unique values)")

    # 5. dates (mixed formats -> one format)
    def parse_date(v):
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d %b %Y"):
            try:
                return pd.to_datetime(v, format=fmt)
            except (ValueError, TypeError):
                continue
        return pd.NaT
    for c in DATE_COLS:
        parsed = df[c].apply(parse_date)
        log.add("4. Dates", f"Unparseable / non-date values in {c}", parsed.isna().sum() - df[c].isna().sum(),
                "Set to missing; mixed formats unified to YYYY-MM-DD")
        df[c] = parsed

    # 6. invalid values -> missing
    bad_q = df["Quantity"] <= 0
    log.add("5. Validation", "Quantity <= 0", bad_q.sum(), "Set to missing")
    df.loc[bad_q, "Quantity"] = np.nan
    bad_d = (df["Discount_%"] < 0) | (df["Discount_%"] > 100)
    log.add("5. Validation", "Discount outside 0-100%", bad_d.sum(), "Set to missing")
    df.loc[bad_d, "Discount_%"] = np.nan
    cap = df["UnitPrice"].quantile(0.99)
    q1, q3 = df["UnitPrice"].quantile([.25, .75]); upper = q3 + 3 * (q3 - q1)
    out = df["UnitPrice"] > upper
    log.add("5. Validation", f"Unit price outliers (> {upper:,.0f})", out.sum(), "Set to missing, then imputed")
    df.loc[out, "UnitPrice"] = np.nan

    # 7. missing values
    for c in NUMERIC_COLS:
        n = df[c].isna().sum()
        med = df[c].median()
        df[c] = df[c].fillna(med)
        log.add("6. Missing values", f"Missing {c}", n, f"Filled with median ({med:g})")
    for c in ["Region"]:
        n = df[c].isna().sum(); mode = df[c].mode()[0]
        df[c] = df[c].fillna("Unknown")
        log.add("6. Missing values", f"Missing {c}", n, "Filled with 'Unknown'")
    n = df["OrderDate"].isna().sum()
    df = df.dropna(subset=["OrderDate"])
    log.add("6. Missing values", "Missing OrderDate", n, "Dropped rows (cannot be trended without a date)")
    for c in ["Email", "CustomerName"]:
        n = df[c].isna().sum(); df[c] = df[c].fillna("Not provided")
        log.add("6. Missing values", f"Missing {c}", n, "Filled with 'Not provided'")

    # 8. derived columns
    df["Quantity"] = df["Quantity"].astype(int)
    df[REVENUE_COL] = (df["Quantity"] * df["UnitPrice"] * (1 - df["Discount_%"] / 100)).round(2)
    df["Month"] = df["OrderDate"].dt.to_period("M").astype(str)
    log.add("7. Derived", "Created Revenue and Month columns", len(df), "Added")
    return df.sort_values("OrderDate").reset_index(drop=True)


# ------------------------------------------------------------ REPORT
def build_summaries(df):
    kpi = pd.DataFrame({
        "Metric": ["Total orders", "Total revenue", "Average order value", "Units sold", "Unique customers", "Date range"],
        "Value": [f"{len(df):,}", f"{df[REVENUE_COL].sum():,.0f}", f"{df[REVENUE_COL].mean():,.0f}",
                  f"{df['Quantity'].sum():,}", f"{df.loc[df['CustomerName'] != 'Not provided', 'CustomerName'].nunique():,}",
                  f"{df['OrderDate'].min():%d %b %Y} to {df['OrderDate'].max():%d %b %Y}"],
    })
    by_cat = df.groupby("Category")[REVENUE_COL].agg(["sum", "count", "mean"]).round(0).sort_values("sum", ascending=False)
    by_cat.columns = ["Revenue", "Orders", "Avg order value"]
    by_reg = df.groupby("Region")[REVENUE_COL].agg(["sum", "count"]).round(0).sort_values("sum", ascending=False)
    by_reg.columns = ["Revenue", "Orders"]
    by_month = df.groupby("Month")[REVENUE_COL].sum().round(0).to_frame("Revenue")
    by_pay = df.groupby("PaymentMethod")[REVENUE_COL].agg(["sum", "count"]).round(0)
    by_pay.columns = ["Revenue", "Orders"]
    return kpi, by_cat, by_reg, by_month, by_pay


def make_charts(df, by_cat, by_reg, by_month, by_pay, raw, log_df):
    fig, ax = plt.subplots(figsize=(11, 4.5))
    by_month["Revenue"].plot(ax=ax, marker="o", color="#2563eb"); ax.set_title("Monthly revenue")
    ax.set_ylabel("Revenue"); ax.tick_params(axis="x", rotation=45)
    plt.tight_layout(); plt.savefig(f"{CHARTS}/01_monthly_revenue.png", dpi=120); plt.close()

    fig, ax = plt.subplots(1, 2, figsize=(12, 4.5))
    by_cat["Revenue"].plot.barh(ax=ax[0], color="#16a34a"); ax[0].set_title("Revenue by category"); ax[0].invert_yaxis()
    by_reg["Revenue"].plot.bar(ax=ax[1], color="#f59e0b", rot=0); ax[1].set_title("Revenue by region")
    plt.tight_layout(); plt.savefig(f"{CHARTS}/02_category_region.png", dpi=120); plt.close()

    plt.figure(figsize=(5.5, 5.5))
    plt.pie(by_pay["Revenue"], labels=by_pay.index, autopct="%1.0f%%", startangle=90, colors=sns.color_palette("Set2"))
    plt.title("Revenue by payment method"); plt.tight_layout()
    plt.savefig(f"{CHARTS}/03_payment_share.png", dpi=120); plt.close()

    # before-vs-after missing values
    miss_before = raw.isna().sum()
    miss_after = df.reindex(columns=raw.columns).isna().sum()
    comp = pd.DataFrame({"Before cleaning": miss_before, "After cleaning": miss_after})
    comp = comp[(comp > 0).any(axis=1)]
    comp.plot.bar(figsize=(9, 4.5), color=["#dc2626", "#16a34a"], rot=20)
    plt.title("Missing values per column, before vs after"); plt.tight_layout()
    plt.savefig(f"{CHARTS}/04_missing_before_after.png", dpi=120); plt.close()


def write_excel(path, kpi, by_cat, by_reg, by_month, by_pay, log_df, clean_df):
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        kpi.to_excel(xw, "Summary", index=False, startrow=2)
        by_cat.to_excel(xw, "Summary", startrow=len(kpi) + 6)
        by_reg.to_excel(xw, "By Region", startrow=2)
        by_month.to_excel(xw, "Monthly Trend", startrow=2)
        by_pay.to_excel(xw, "By Payment", startrow=2)
        log_df.to_excel(xw, "Cleaning Log", index=False, startrow=2)
        clean_df.to_excel(xw, "Clean Data", index=False)
    wb = load_workbook(path)
    head_fill = PatternFill("solid", fgColor="1E40AF")
    titles = {"Summary": "Sales Report - Key Metrics", "By Region": "Revenue by Region",
              "Monthly Trend": "Monthly Revenue", "By Payment": "Revenue by Payment Method",
              "Cleaning Log": "Data Cleaning Log"}
    for ws in wb.worksheets:
        if ws.title in titles:
            ws["A1"] = titles[ws.title]; ws["A1"].font = Font(size=14, bold=True, color="1E40AF")
            hdr_rows = [3] if ws.title != "Summary" else [3, len(kpi) + 7]
        else:
            hdr_rows = [1]
        for r in hdr_rows:
            for cell in ws[r]:
                if cell.value is not None:
                    cell.font = Font(bold=True, color="FFFFFF"); cell.fill = head_fill
                    cell.alignment = Alignment(horizontal="center")
        for i, col in enumerate(ws.columns, 1):
            width = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            ws.column_dimensions[get_column_letter(i)].width = min(width + 3, 60)
    ws = wb["Summary"]
    ws["A" + str(len(kpi) + 5)] = "Revenue by Category"; ws["A" + str(len(kpi) + 5)].font = Font(size=12, bold=True)
    for r in ws.iter_rows(min_row=len(kpi) + 8):
        for c in r:
            if isinstance(c.value, (int, float)): c.number_format = "#,##0"
    # embed charts
    ws2 = wb.create_sheet("Charts")
    ws2["A1"] = "Charts"; ws2["A1"].font = Font(size=14, bold=True, color="1E40AF")
    row = 3
    for f in ["01_monthly_revenue.png", "02_category_region.png", "03_payment_share.png", "04_missing_before_after.png"]:
        img = XLImage(os.path.join(CHARTS, f)); img.width, img.height = img.width * .55, img.height * .55
        ws2.add_image(img, f"A{row}"); row += 26
    wb.save(path)


# ------------------------------------------------------------ MAIN
def main():
    if len(sys.argv) > 1:
        raw = pd.read_csv(sys.argv[1])
        print("Loaded", sys.argv[1])
    else:
        raw = make_messy_data()
        raw.to_csv(os.path.join(OUT, "messy_sales_data.csv"), index=False)
        print("Generated messy sample data -> messy_sales_data.csv")
    print(f"BEFORE: {raw.shape[0]} rows, {int(raw.isna().sum().sum())} missing cells, "
          f"{int(raw.duplicated().sum())} duplicate rows")

    log = CleaningLog()
    cleaned = clean(raw, log)
    log_df = log.df()
    print(f"AFTER : {cleaned.shape[0]} rows, {int(cleaned[raw.columns].isna().sum().sum())} missing cells")
    print("\nCleaning log:\n", log_df.to_string(index=False))

    kpi, by_cat, by_reg, by_month, by_pay = build_summaries(cleaned)
    make_charts(cleaned, by_cat, by_reg, by_month, by_pay, raw, log_df)

    cleaned.to_csv(os.path.join(OUT, "clean_sales_data.csv"), index=False)
    log_df.to_csv(os.path.join(OUT, "cleaning_log.csv"), index=False)
    write_excel(os.path.join(OUT, "Sales_Report.xlsx"), kpi, by_cat, by_reg, by_month, by_pay, log_df, cleaned)
    print("\nDone. Outputs: clean_sales_data.csv, cleaning_log.csv, Sales_Report.xlsx, charts/")


if __name__ == "__main__":
    main()
