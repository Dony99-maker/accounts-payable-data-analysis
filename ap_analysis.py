# -*- coding: utf-8 -*-
"""
Created on Mon Feb 23 23:21:00 2026

@author: donyf
"""

# ==========================================
# ACCOUNTS PAYABLE DATA ANALYSIS (FULL CODE)
# Spyder / Python
# Uses your exact Excel file path
# ==========================================

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import os

# =========================
# 0) YOUR FILE PATH
# =========================
FILE_PATH = r"C:\Users\donyf\OneDrive\Desktop\AP_Project\Accounts-Payable.xlsx"

# Output folder = same folder as your Excel file
OUTPUT_DIR = os.path.dirname(FILE_PATH)
os.chdir(OUTPUT_DIR)

OUTPUT_EXCEL = "AP_Data_Analysis_Output.xlsx"

print("✅ Working directory:", os.getcwd())
print("✅ Loading file:", FILE_PATH)

# =========================
# 1) LOAD DATA
# =========================
df_raw = pd.read_excel(FILE_PATH)
print("✅ Loaded successfully!")
print("Shape:", df_raw.shape)
print("Columns:", list(df_raw.columns))
print(df_raw.head())

# =========================
# 2) STANDARDIZE COLUMN NAMES + AUTO MAP
# =========================
df = df_raw.copy()
df.columns = [c.strip().replace(" ", "").replace("_", "").lower() for c in df.columns]

def pick_col(possible):
    for p in possible:
        if p in df.columns:
            return p
    return None

c_invoice_id  = pick_col(["apid", "invoiceid", "invoice_id", "invno", "invoiceno", "id"])
c_vendor      = pick_col(["vendor", "supplier", "suppliername", "vendorname"])
c_invoice_dt  = pick_col(["invoicedate", "invoice_date", "invdate", "date"])
c_due_dt      = pick_col(["duedate", "due_date", "paymentduedate"])
c_amount      = pick_col(["amount", "invoiceamount", "invoice_amount", "total", "value"])
c_currency    = pick_col(["currency", "curr"])
c_status      = pick_col(["status", "paymentstatus", "invoicestatus"])
c_paid_dt     = pick_col(["paiddate", "paymentdate", "paydate"])
c_paid_amount = pick_col(["paidamount", "paid_amount", "amountpaid", "paidvalue", "paid"])

required = {
    "Invoice_ID": c_invoice_id,
    "Vendor": c_vendor,
    "Invoice_Date": c_invoice_dt,
    "Due_Date": c_due_dt,
    "Invoice_Amount": c_amount,
    "Status": c_status,
}
missing = [k for k, v in required.items() if v is None]
if missing:
    raise ValueError(
        f"\n❌ Missing required fields: {missing}\n"
        f"Your detected (standardized) columns are: {list(df.columns)}\n"
        f"Fix: rename Excel headers to something like APID, Vendor, InvoiceDate, DueDate, Amount, Status"
    )

rename_dict = {
    c_invoice_id: "Invoice_ID",
    c_vendor: "Vendor",
    c_invoice_dt: "Invoice_Date",
    c_due_dt: "Due_Date",
    c_amount: "Invoice_Amount",
    c_status: "Status",
}
if c_currency: rename_dict[c_currency] = "Currency"
if c_paid_dt: rename_dict[c_paid_dt] = "Paid_Date"
if c_paid_amount: rename_dict[c_paid_amount] = "Paid_Amount"

df = df.rename(columns=rename_dict)

# =========================
# 3) CLEAN DATA
# =========================
df["Invoice_Date"] = pd.to_datetime(df["Invoice_Date"], errors="coerce")
df["Due_Date"] = pd.to_datetime(df["Due_Date"], errors="coerce")

if "Paid_Date" in df.columns:
    df["Paid_Date"] = pd.to_datetime(df["Paid_Date"], errors="coerce")

df["Vendor"] = df["Vendor"].astype(str).str.strip()
df["Status"] = df["Status"].astype(str).str.strip()

df["Invoice_Amount"] = pd.to_numeric(df["Invoice_Amount"], errors="coerce")

# If Paid_Amount not present, infer (simple assumption for analysis)
if "Paid_Amount" not in df.columns:
    s = df["Status"].str.lower()
    df["Paid_Amount"] = np.where(s.str.contains("paid"), df["Invoice_Amount"], 0.0)
    df["Paid_Amount"] = np.where(s.str.contains("partial"), df["Invoice_Amount"] * 0.5, df["Paid_Amount"])
else:
    df["Paid_Amount"] = pd.to_numeric(df["Paid_Amount"], errors="coerce").fillna(0.0)

# For reporting (keep raw for exception checks)
df["Invoice_Amount_Abs"] = df["Invoice_Amount"].abs()

# Outstanding balance
df["Outstanding"] = (df["Invoice_Amount_Abs"] - df["Paid_Amount"]).round(2)

# Computed status based on amounts
df["Status_Computed"] = np.where(df["Outstanding"] <= 0.01, "Paid",
                          np.where(df["Paid_Amount"] > 0, "Partially Paid", "Unpaid"))

# =========================
# 4) AGING CALCULATION
# =========================
today = pd.Timestamp.today().normalize()

df["Days_Overdue"] = (today - df["Due_Date"]).dt.days
df["Days_Overdue"] = df["Days_Overdue"].fillna(0).astype(int)
df["Days_Overdue"] = df["Days_Overdue"].clip(lower=0)

bins = [-1, 0, 30, 60, 90, 10_000]
labels = ["Not Overdue", "1-30", "31-60", "61-90", "90+"]
df["Aging_Bucket"] = pd.cut(df["Days_Overdue"], bins=bins, labels=labels)

# =========================
# 5) EXCEPTIONS (QUALITY CHECKS)
# =========================
exceptions = []

# Duplicate invoices
dup_mask = df.duplicated(subset=["Invoice_ID"], keep=False)
if dup_mask.any():
    tmp = df.loc[dup_mask].copy()
    tmp["Exception"] = "Duplicate Invoice_ID"
    exceptions.append(tmp)

# Negative amounts
neg_mask = df["Invoice_Amount"].fillna(0) < 0
if neg_mask.any():
    tmp = df.loc[neg_mask].copy()
    tmp["Exception"] = "Negative Invoice_Amount (review required)"
    exceptions.append(tmp)

# Overpayment
overpay_mask = df["Paid_Amount"] > df["Invoice_Amount_Abs"].fillna(0) + 0.01
if overpay_mask.any():
    tmp = df.loc[overpay_mask].copy()
    tmp["Exception"] = "Overpayment (Paid_Amount > Invoice_Amount)"
    exceptions.append(tmp)

# Status mismatch (reported vs computed)
mismatch_mask = df["Status"].str.lower() != df["Status_Computed"].str.lower()
if mismatch_mask.any():
    tmp = df.loc[mismatch_mask].copy()
    tmp["Exception"] = "Status mismatch (Reported vs Computed)"
    exceptions.append(tmp)

exceptions_df = pd.concat(exceptions, ignore_index=True) if exceptions else pd.DataFrame()

# =========================
# 6) SUMMARY REPORTS
# =========================
# A) Overall totals
totals = pd.DataFrame({
    "Metric": ["Total Invoices (unique)", "Total Invoice Amount", "Total Paid Amount", "Total Outstanding"],
    "Value": [
        df["Invoice_ID"].nunique(),
        df["Invoice_Amount_Abs"].sum(),
        df["Paid_Amount"].sum(),
        df["Outstanding"].sum()
    ]
})

# B) Status summary
status_summary = (df.groupby("Status_Computed")
                    .agg(
                        Invoices=("Invoice_ID", "count"),
                        Total_Invoice=("Invoice_Amount_Abs", "sum"),
                        Total_Paid=("Paid_Amount", "sum"),
                        Total_Outstanding=("Outstanding", "sum")
                    )
                    .reset_index()
                    .sort_values("Invoices", ascending=False))

# C) Aging summary
aging_summary = (df.groupby("Aging_Bucket", dropna=False)
                   .agg(
                       Invoices=("Invoice_ID", "count"),
                       Total_Invoice=("Invoice_Amount_Abs", "sum"),
                       Total_Paid=("Paid_Amount", "sum"),
                       Total_Outstanding=("Outstanding", "sum")
                   )
                   .reset_index())

# D) Vendor summary
vendor_summary = (df.groupby("Vendor")
                    .agg(
                        Invoices=("Invoice_ID", "count"),
                        Total_Invoice=("Invoice_Amount_Abs", "sum"),
                        Total_Paid=("Paid_Amount", "sum"),
                        Total_Outstanding=("Outstanding", "sum")
                    )
                    .reset_index()
                    .sort_values("Total_Outstanding", ascending=False))

# E) Monthly invoice trend
df["Invoice_Month"] = df["Invoice_Date"].dt.to_period("M").astype(str)
monthly_invoice = (df.groupby("Invoice_Month")["Invoice_Amount_Abs"].sum()
                     .reset_index()
                     .sort_values("Invoice_Month"))

# F) Monthly paid trend (if Paid_Date exists)
monthly_paid = pd.DataFrame()
if "Paid_Date" in df.columns:
    df["Paid_Month"] = df["Paid_Date"].dt.to_period("M").astype(str)
    monthly_paid = (df.groupby("Paid_Month")["Paid_Amount"].sum()
                      .reset_index()
                      .sort_values("Paid_Month"))

# =========================
# 7) SAVE OUTPUTS (CSV + EXCEL)
# =========================
df.to_csv("ap_cleaned.csv", index=False)
totals.to_csv("ap_totals.csv", index=False)
status_summary.to_csv("ap_status_summary.csv", index=False)
aging_summary.to_csv("ap_aging_summary.csv", index=False)
vendor_summary.to_csv("ap_vendor_summary.csv", index=False)
monthly_invoice.to_csv("ap_monthly_invoice.csv", index=False)

if not monthly_paid.empty:
    monthly_paid.to_csv("ap_monthly_paid.csv", index=False)

if not exceptions_df.empty:
    exceptions_df.to_csv("ap_exceptions.csv", index=False)

with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    totals.to_excel(writer, sheet_name="Totals", index=False)
    status_summary.to_excel(writer, sheet_name="Status_Summary", index=False)
    aging_summary.to_excel(writer, sheet_name="Aging_Summary", index=False)
    vendor_summary.to_excel(writer, sheet_name="Vendor_Summary", index=False)
    monthly_invoice.to_excel(writer, sheet_name="Monthly_Invoice", index=False)
    if not monthly_paid.empty:
        monthly_paid.to_excel(writer, sheet_name="Monthly_Paid", index=False)
    if not exceptions_df.empty:
        exceptions_df.to_excel(writer, sheet_name="Exceptions", index=False)

print("\n✅ Saved outputs in:", OUTPUT_DIR)
print("✅ Excel report:", OUTPUT_EXCEL)

# =========================
# 8) CHARTS (PNG) FOR LINKEDIN
# =========================
# Chart 1: Status distribution
plt.figure()
plt.title("Invoice Status Distribution (Computed)")
plt.bar(status_summary["Status_Computed"].astype(str), status_summary["Invoices"])
plt.xlabel("Status")
plt.ylabel("Count")
plt.tight_layout()
plt.savefig("ap_status_distribution.png", dpi=200)
plt.show()

# Chart 2: Outstanding by aging bucket
plt.figure()
plt.title("Outstanding Amount by Aging Bucket")
plt.bar(aging_summary["Aging_Bucket"].astype(str), aging_summary["Total_Outstanding"])
plt.xticks(rotation=25, ha="right")
plt.ylabel("Total Outstanding")
plt.tight_layout()
plt.savefig("ap_outstanding_by_aging.png", dpi=200)
plt.show()

# Chart 3: Top 10 vendors by outstanding
top10 = vendor_summary.head(10)
plt.figure()
plt.title("Top 10 Vendors by Outstanding Amount")
plt.bar(top10["Vendor"].astype(str), top10["Total_Outstanding"])
plt.xticks(rotation=30, ha="right")
plt.ylabel("Outstanding")
plt.tight_layout()
plt.savefig("ap_top10_vendors_outstanding.png", dpi=200)
plt.show()

# Chart 4: Monthly invoice trend
plt.figure()
plt.title("Monthly Invoice Amount Trend")
plt.plot(monthly_invoice["Invoice_Month"].astype(str), monthly_invoice["Invoice_Amount_Abs"])
plt.xticks(rotation=45, ha="right")
plt.ylabel("Invoice Amount")
plt.tight_layout()
plt.savefig("ap_monthly_invoice_trend.png", dpi=200)
plt.show()

print("\n✅ Saved charts:")
print(" - ap_status_distribution.png")
print(" - ap_outstanding_by_aging.png")
print(" - ap_top10_vendors_outstanding.png")
print(" - ap_monthly_invoice_trend.png")

# =========================
# 9) QUICK INSIGHTS (FOR LINKEDIN CAPTION)
# =========================
total_unique_invoices = int(df["Invoice_ID"].nunique())
total_invoice_value = float(df["Invoice_Amount_Abs"].sum())
total_outstanding = float(df["Outstanding"].sum())
pct_unpaid = float((df["Status_Computed"].str.lower().eq("unpaid").mean() * 100).round(2))

top_vendor_name = vendor_summary.iloc[0]["Vendor"] if len(vendor_summary) else "N/A"
top_vendor_out = float(vendor_summary.iloc[0]["Total_Outstanding"]) if len(vendor_summary) else 0.0

print("\n📌 QUICK INSIGHTS:")
print("• Unique invoices:", total_unique_invoices)
print("• Total invoice value:", round(total_invoice_value, 2))
print("• Total outstanding:", round(total_outstanding, 2))
print("• Unpaid invoices (%):", pct_unpaid)
print("• Top vendor by outstanding:", top_vendor_name, "|", round(top_vendor_out, 2))
print("• Exceptions found:", 0 if exceptions_df.empty else len(exceptions_df))