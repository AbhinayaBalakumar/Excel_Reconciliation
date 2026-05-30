import pandas as pd
from thefuzz import fuzz

# --- Step 1: Load Excel files ---
print("Loading Excel files...")
company_df = pd.read_excel("company_ledger.xlsx")
bank_df = pd.read_excel("bank_statement.xlsx")

print(f"Company ledger: {len(company_df)} transactions")
print(f"Bank statement: {len(bank_df)} transactions")

# --- Step 2: Normalize data ---
print("\nNormalizing data...")

# Strip whitespace from string columns
for col in ["Description", "Reference"]:
    company_df[col] = company_df[col].astype(str).str.strip()
    bank_df[col] = bank_df[col].astype(str).str.strip()

# Uppercase reference IDs for consistent matching
company_df["Reference"] = company_df["Reference"].str.upper()
bank_df["Reference"] = bank_df["Reference"].str.upper()

# Ensure dates are datetime
company_df["Date"] = pd.to_datetime(company_df["Date"])
bank_df["Date"] = pd.to_datetime(bank_df["Date"])

# Round amounts to 2 decimal places
company_df["Amount"] = company_df["Amount"].round(2)
bank_df["Amount"] = bank_df["Amount"].round(2)

print("Data normalized successfully.")
print(f"  Company date range: {company_df['Date'].min().date()} to {company_df['Date'].max().date()}")
print(f"  Bank date range: {bank_df['Date'].min().date()} to {bank_df['Date'].max().date()}")

# --- Step 3: Exact matching on Reference + Amount ---
print("\nPerforming exact matching...")

merged = pd.merge(
    company_df,
    bank_df,
    on=["Reference", "Amount"],
    how="outer",
    suffixes=("_company", "_bank"),
    indicator=True,
)

# Categorize results
matched = merged[merged["_merge"] == "both"].copy()
unmatched_company = merged[merged["_merge"] == "left_only"].copy()
unmatched_bank = merged[merged["_merge"] == "right_only"].copy()

print(f"  Exact matches: {len(matched)}")
print(f"  Unmatched (company only): {len(unmatched_company)}")
print(f"  Unmatched (bank only): {len(unmatched_bank)}")

# --- Step 4: Tolerance matching for remaining unmatched ---
print("\nPerforming tolerance matching...")

tolerance_matches = []

for idx_c, row_c in unmatched_company.iterrows():
    for idx_b, row_b in unmatched_bank.iterrows():
        date_diff = abs((row_c["Date_company"] - row_b["Date_bank"]).days)
        amount_diff = abs(row_c["Amount"] - row_b["Amount"])

        if date_diff <= 1 and amount_diff <= 0.01:
            tolerance_matches.append({
                "Company_Date": row_c["Date_company"],
                "Bank_Date": row_b["Date_bank"],
                "Company_Description": row_c["Description_company"],
                "Bank_Description": row_b["Description_bank"],
                "Amount": row_c["Amount"],
                "Match_Type": "Tolerance",
            })
            unmatched_company = unmatched_company.drop(idx_c)
            unmatched_bank = unmatched_bank.drop(idx_b)
            break

tolerance_df = pd.DataFrame(tolerance_matches)
print(f"  Tolerance matches found: {len(tolerance_df)}")

# --- Step 5: Fuzzy description matching ---
print("\nPerforming fuzzy description matching...")

FUZZY_THRESHOLD = 80
fuzzy_matches = []

for idx_c, row_c in unmatched_company.iterrows():
    best_score = 0
    best_idx = None
    best_row = None

    for idx_b, row_b in unmatched_bank.iterrows():
        score = fuzz.token_sort_ratio(
            str(row_c["Description_company"]).lower(),
            str(row_b["Description_bank"]).lower(),
        )
        if score > best_score:
            best_score = score
            best_idx = idx_b
            best_row = row_b

    if best_score >= FUZZY_THRESHOLD and best_idx is not None:
        fuzzy_matches.append({
            "Company_Date": row_c["Date_company"],
            "Bank_Date": best_row["Date_bank"],
            "Company_Description": row_c["Description_company"],
            "Bank_Description": best_row["Description_bank"],
            "Company_Amount": row_c["Amount"],
            "Bank_Amount": best_row["Amount"],
            "Similarity_Score": best_score,
            "Match_Type": "Fuzzy",
        })
        unmatched_company = unmatched_company.drop(idx_c)
        unmatched_bank = unmatched_bank.drop(best_idx)

fuzzy_df = pd.DataFrame(fuzzy_matches)
print(f"  Fuzzy matches found: {len(fuzzy_df)}")

# --- Step 6: Clean up output DataFrames ---
# Clean matched output
matched_output = matched[["Date_company", "Description_company", "Amount", "Reference"]].copy()
matched_output.columns = ["Date", "Description", "Amount", "Reference"]

# Clean unmatched company output
unmatched_company_output = unmatched_company[["Date_company", "Description_company", "Amount", "Reference"]].copy()
unmatched_company_output.columns = ["Date", "Description", "Amount", "Reference"]

# Clean unmatched bank output
unmatched_bank_output = unmatched_bank[["Date_bank", "Description_bank", "Amount", "Reference"]].copy()
unmatched_bank_output.columns = ["Date", "Description", "Amount", "Reference"]

# --- Step 7: Generate reconciliation report ---
print("\nGenerating reconciliation report...")

total_company = len(company_df)
total_bank = len(bank_df)
total_matched = len(matched) + len(tolerance_df) + len(fuzzy_df)
match_rate = (total_matched / max(total_company, total_bank)) * 100
unmatched_company_total = unmatched_company_output["Amount"].sum()
unmatched_bank_total = unmatched_bank_output["Amount"].sum()

summary_data = {
    "Metric": [
        "Total Company Transactions",
        "Total Bank Transactions",
        "Exact Matches",
        "Tolerance Matches",
        "Fuzzy Matches",
        "Total Matched",
        "Match Rate (%)",
        "Unmatched Company Transactions",
        "Unmatched Bank Transactions",
        "Unmatched Company Amount",
        "Unmatched Bank Amount",
        "Reconciliation Status",
    ],
    "Value": [
        total_company,
        total_bank,
        len(matched),
        len(tolerance_df),
        len(fuzzy_df),
        total_matched,
        f"{match_rate:.1f}%",
        len(unmatched_company_output),
        len(unmatched_bank_output),
        f"${unmatched_company_total:,.2f}",
        f"${unmatched_bank_total:,.2f}",
        "BALANCED" if len(unmatched_company_output) == 0 and len(unmatched_bank_output) == 0 else "DISCREPANCY FOUND",
    ],
}
summary_df = pd.DataFrame(summary_data)

# Write to Excel with multiple sheets
with pd.ExcelWriter("reconciliation_report.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="Summary", index=False)
    matched_output.to_excel(writer, sheet_name="Matched", index=False)
    if not tolerance_df.empty:
        tolerance_df.to_excel(writer, sheet_name="Tolerance Matches", index=False)
    if not fuzzy_df.empty:
        fuzzy_df.to_excel(writer, sheet_name="Fuzzy Matches", index=False)
    unmatched_company_output.to_excel(writer, sheet_name="Unmatched Company", index=False)
    unmatched_bank_output.to_excel(writer, sheet_name="Unmatched Bank", index=False)

print("\n" + "=" * 50)
print("RECONCILIATION COMPLETE")
print("=" * 50)
print(f"Match Rate: {match_rate:.1f}%")
print(f"Total Matched: {total_matched} (Exact: {len(matched)}, Tolerance: {len(tolerance_df)}, Fuzzy: {len(fuzzy_df)})")
print(f"Unmatched Company: {len(unmatched_company_output)} (${unmatched_company_total:,.2f})")
print(f"Unmatched Bank: {len(unmatched_bank_output)} (${unmatched_bank_total:,.2f})")
print(f"\nReport saved to: reconciliation_report.xlsx")