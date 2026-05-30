import pandas as pd
from datetime import datetime, timedelta

# Create company ledger data
ledger_data = {
    "Date": [
        datetime(2026, 5, 1), datetime(2026, 5, 2), datetime(2026, 5, 3),
        datetime(2026, 5, 4), datetime(2026, 5, 5), datetime(2026, 5, 6),
        datetime(2026, 5, 7), datetime(2026, 5, 8), datetime(2026, 5, 9),
        datetime(2026, 5, 10), datetime(2026, 5, 11), datetime(2026, 5, 12),
        datetime(2026, 5, 13), datetime(2026, 5, 14), datetime(2026, 5, 15),
        datetime(2026, 5, 16), datetime(2026, 5, 17), datetime(2026, 5, 18),
        datetime(2026, 5, 19), datetime(2026, 5, 20),
    ],
    "Description": [
        "Office Supplies", "Client Payment - Acme Corp", "Internet Service",
        "Employee Payroll", "Software License", "Client Payment - Beta Inc",
        "Rent Payment", "Utility Bill", "Marketing Campaign",
        "Client Payment - Gamma LLC", "Travel Expense", "Insurance Premium",
        "Office Catering", "Client Payment - Delta Co", "Phone Bill",
        "Equipment Purchase", "Consulting Fee", "Client Payment - Echo Ltd",
        "Outstanding Check #1042", "Outstanding Check #1043",
    ],
    "Amount": [
        -150.00, 5000.00, -89.99,
        -12000.00, -299.00, 3500.00,
        -2500.00, -175.50, -1200.00,
        7500.00, -450.00, -800.00,
        -125.00, 2800.00, -65.00,
        -3200.00, -500.00, 4200.00,
        -750.00, -1100.00,
    ],
    "Reference": [
        "TXN001", "TXN002", "TXN003",
        "TXN004", "TXN005", "TXN006",
        "TXN007", "TXN008", "TXN009",
        "TXN010", "TXN011", "TXN012",
        "TXN013", "TXN014", "TXN015",
        "TXN016", "TXN017", "TXN018",
        "TXN019", "TXN020",
    ],
}

# Create bank statement data (18 transactions - missing 2 outstanding checks, has 1 bank fee)
bank_data = {
    "Date": [
        datetime(2026, 5, 1), datetime(2026, 5, 2), datetime(2026, 5, 3),
        datetime(2026, 5, 4), datetime(2026, 5, 5), datetime(2026, 5, 6),
        datetime(2026, 5, 7), datetime(2026, 5, 8), datetime(2026, 5, 9),
        datetime(2026, 5, 10), datetime(2026, 5, 11), datetime(2026, 5, 12),
        datetime(2026, 5, 13), datetime(2026, 5, 14), datetime(2026, 5, 15),
        datetime(2026, 5, 16), datetime(2026, 5, 17), datetime(2026, 5, 18),
    ],
    "Description": [
        "OFFICE SUPPLIES STORE", "ACME CORP PAYMENT", "ISP MONTHLY",
        "PAYROLL BATCH", "SOFTWARE CO", "BETA INC TRANSFER",
        "RENT - LANDLORD", "ELECTRIC COMPANY", "MKTG AGENCY",
        "GAMMA LLC WIRE", "TRAVEL BOOKING", "INSURANCE CO",
        "CATERING SERVICE", "DELTA CO TRANSFER", "PHONE CARRIER",
        "EQUIPMENT VENDOR", "CONSULTING FIRM", "ECHO LTD TRANSFER",
    ],
    "Amount": [
        -150.00, 5000.00, -89.99,
        -12000.00, -299.00, 3500.00,
        -2500.00, -175.50, -1200.00,
        7500.00, -450.00, -800.00,
        -125.00, 2800.00, -65.00,
        -3200.00, -500.00, 4200.00,
    ],
    "Reference": [
        "TXN001", "TXN002", "TXN003",
        "TXN004", "TXN005", "TXN006",
        "TXN007", "TXN008", "TXN009",
        "TXN010", "TXN011", "TXN012",
        "TXN013", "TXN014", "TXN015",
        "TXN016", "TXN017", "TXN018",
    ],
}

# Create DataFrames
ledger_df = pd.DataFrame(ledger_data)
bank_df = pd.DataFrame(bank_data)

# Save to Excel
ledger_df.to_excel("company_ledger.xlsx", index=False)
bank_df.to_excel("bank_statement.xlsx", index=False)

print("Sample data created successfully!")
print(f"  company_ledger.xlsx: {len(ledger_df)} transactions")
print(f"  bank_statement.xlsx: {len(bank_df)} transactions")