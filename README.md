<img src="https://cdn.prod.website-files.com/677c400686e724409a5a7409/6790ad949cf622dc8dcd9fe4_nextwork-logo-leather.svg" alt="NextWork" width="300" />

# Automate Bank Reconciliation with Python

**Project Link:** [View Project](https://learn.nextwork.org/projects/83e77677-9b10-411b-99a0-d15988ec7d3b)

**Author:** Abhinaya Balakumar  
**Email:** balakumarabhinaya@gmail.com

---

![Image](https://learn.nextwork.org/overjoyed_pink_zealous_snake/uploads/83e77677-9b10-411b-99a0-d15988ec7d3b_n8uq7mqt)

## Automating Bank Reconciliation with Python

### Project overview and goals

In this project, I’m building a Python-based bank reconciliation tool that compares a company’s ledger against a bank statement in Excel, automatically identifies matched and unmatched transactions, and generates a structured reconciliation report with summary and discrepancy sheets.

## Building Realistic Financial Test Data

### Generating sample Excel files

In this step, I'm creating two Excel files with synthetic transaction data (a bank statement and a company ledger), including deliberate mismatches such as missing transactions, differing amounts, and inconsistent descriptions so that I can simulate real-world conditions and verify that my reconciliation logic works correctly.

![Image](https://learn.nextwork.org/overjoyed_pink_zealous_snake/uploads/83e77677-9b10-411b-99a0-d15988ec7d3b_brb9gy3i)

### Understanding the deliberate discrepancies

The company ledger has 20 transactions and the bank statement has 18 transactions because the bank has not yet processed two outstanding checks (TXN019 and TXN020), creating intentional missing entries that will be detected as discrepancies during reconciliation.

## Loading and Normalizing Transaction Data

### Setting up the reconciliation script

In this step, I'm setting up the main reconciliation script by loading both Excel files into pandas DataFrames and normalizing the data so that I can accurately compare and match transactions between the company ledger and bank statement.

![Image](https://learn.nextwork.org/overjoyed_pink_zealous_snake/uploads/83e77677-9b10-411b-99a0-d15988ec7d3b_9gqbxrw9)

### Why normalization matters for accurate matching

Normalization is important because it ensures both datasets follow consistent formatting rules before comparison. Without it, matching would fail when the same transaction is represented differently across systems (e.g., “txn001 ” vs “TXN001”, different date formats, or minor rounding differences in amounts), leading to false discrepancies.

## Matching Transactions and Flagging Discrepancies

### Exact and tolerance-based matching strategies

In this step, I'm implementing the core matching logic by comparing the company ledger and bank statement DataFrames using exact and tolerance-based rules so that I can identify matched transactions and isolate any discrepancies between the two sources.

![Image](https://learn.nextwork.org/overjoyed_pink_zealous_snake/uploads/83e77677-9b10-411b-99a0-d15988ec7d3b_imngkzwt)

### Interpreting merge indicator categories

I learned that “both” means the transaction exists in both the company ledger and bank statement (a successful match), “left_only” means the transaction exists only in the company ledger (missing or not yet cleared by the bank), and “right_only” means the transaction exists only in the bank statement (an unrecorded or unknown transaction in the company ledger).

## Generating the Multi-Sheet Reconciliation Report

### Writing results to Excel with pandas ExcelWriter

In this step, I'm generating a clean, human-readable reconciliation report by formatting matched and unmatched transaction data and calculating summary metrics so that I can clearly communicate financial discrepancies and provide an actionable Excel report for analysis.

### Reading the reconciliation summary

The Summary sheet shows that the match rate is 90.0%, and the unmatched transactions are the two outstanding company ledger entries (TXN019 and TXN020), while there are no unmatched bank transactions.

## Adding Fuzzy Description Matching

### Handling real-world merchant name variations

In this project extension, I added fuzzy matching which compares transaction descriptions based on similarity rather than requiring exact text matches. This helps because real-world financial data often contains inconsistent naming conventions across systems, such as abbreviations, formatting differences, or vendor name variations, allowing the reconciliation tool to correctly match transactions that would otherwise be flagged as discrepancies under exact matching alone.

## Reflections and Key Takeaways

### Tools and concepts mastered

The key tools I used include Python, pandas for data manipulation, openpyxl for Excel file handling, and thefuzz for fuzzy string matching. Key concepts I learned include data cleaning and normalization, merging datasets using pandas, exact and tolerance-based matching strategies, handling real-world data inconsistencies, and generating multi-sheet Excel reports for structured data analysis and reconciliation.

### Time and challenges

This project took me approximately 1 hour.

I did this project today to learn how to automate financial data reconciliation using Python by loading, cleaning, and comparing Excel datasets to identify discrepancies efficiently. Another skill I want to learn is building more advanced data pipelines that include real-time data processing, error handling at scale, and more sophisticated matching techniques like machine learning-based anomaly detection.

---

*Built with [NextWork](https://learn.nextwork.org) - [View this project](https://learn.nextwork.org/projects/83e77677-9b10-411b-99a0-d15988ec7d3b)*
