
# Bank Statement Analysis Toolkit

A practical collection of bank statement analysis resources, Python examples, financial calculators, data processing techniques and mortgage income calculation guides.

Designed for developers, mortgage brokers, loan officers, accountants, bookkeepers and financial professionals working with PDF bank statements and transaction data.

Maintained by the team behind [StatementSight](https://www.statementsight.com/), a bank statement analysis platform for converting PDF statements into structured financial data and calculating estimated mortgage qualifying income.

This repository contains standalone educational examples and resources, not the StatementSight application's source code.

## Table of Contents

- [Overview](#overview)
- [Bank statement processing workflow](#bank-statement-processing-workflow)
- [Sample transaction data](#sample-transaction-data)
- [Bank statement analysis with Python](#bank-statement-analysis-with-python)
- [Mortgage income calculation](#mortgage-income-calculation)
- [Bank statement analysis in Excel](#bank-statement-analysis-in-excel)
- [Bank statement reconciliation](#bank-statement-reconciliation)
- [Transaction categorization](#transaction-categorization)
- [Free bank statement tools](#free-bank-statement-tools)
- [PDF to Excel and CSV conversion](#pdf-to-excel-and-csv-conversion)
- [Mortgage underwriting checklist](#mortgage-underwriting-checklist)
- [Guides and educational resources](#guides-and-educational-resources)
- [Developer resources](#developer-resources)
- [Data privacy and security](#data-privacy-and-security)
- [Frequently asked questions](#frequently-asked-questions)
- [Contributing](#contributing)

## Overview

Bank statements contain useful financial information, but they are often distributed as PDF documents that are difficult to analyze programmatically.

Common challenges include:

- Extracting transaction dates, descriptions and amounts.
- Combining statements from multiple bank accounts.
- Identifying income and non-income deposits.
- Detecting missing or duplicate transactions.
- Reconciling opening and closing balances.
- Calculating monthly income.
- Identifying unusual financial activity.
- Preparing structured financial reports.

These resources explain how to approach these tasks using Python, spreadsheets and browser-based financial tools.

## Bank statement processing workflow

A typical bank statement processing pipeline follows this structure:

```text
PDF Bank Statements
        |
        v
Document Extraction
        |
        v
Transaction Normalization
        |
        v
Data Validation
        |
        v
Transaction Categorization
        |
        v
Balance Reconciliation
        |
        v
Financial Analysis
        |
        v
Excel / CSV / Financial Reports
```

### Step 1: Collect statements

Gather statements for the required financial period, including every page and account relevant to the analysis.

### Step 2: Extract transactions

Extract structured information such as:

- Transaction date
- Transaction description
- Counterparty
- Credit amount
- Debit amount
- Running balance
- Account identifier
- Source statement

### Step 3: Normalize transaction data

Use consistent date formats and decimal values. Store credits as positive amounts and debits as negative amounts.

### Step 4: Validate transactions

Check statement balances, missing periods and possible duplicates before calculating financial metrics.

### Step 5: Export and analyze

Export the validated information to Excel or CSV for reporting and further analysis.

For an automated alternative, see the [StatementSight bank statement to Excel converter](https://www.statementsight.com/features/bank-statement-to-excel).

## Sample transaction data

The following CSV contains entirely fictional transactions for demonstration purposes.

Save it as `transactions.csv`.

```csv
date,description,amount,category
2026-01-05,Client A,10000.00,income
2026-01-12,Own savings transfer,2000.00,own_transfer
2026-01-20,Office expenses,-3000.00,expense
2026-02-05,Client B,12000.00,income
2026-02-12,Vendor refund,1000.00,refund
2026-02-20,Operating expenses,-4000.00,expense
2026-03-05,Client A,8000.00,income
2026-03-12,Unidentified deposit,5000.00,needs_review
2026-03-20,Operating expenses,-2500.00,expense
```

This simplified data format is intended for the examples below. It is not the exact export schema of the hosted StatementSight application.

## Bank statement analysis with Python

Python provides useful tools for processing structured financial information.

The following example uses Python's standard library and Decimal arithmetic to avoid common floating-point rounding issues in financial calculations.

Save it as `analyze.py` in the same directory as `transactions.csv`.

```python
import csv
from collections import defaultdict
from decimal import Decimal
from datetime import date

monthly_income = defaultdict(lambda: Decimal("0.00"))

total_credits = Decimal("0.00")
total_debits = Decimal("0.00")
eligible_income = Decimal("0.00")

with open("transactions.csv", newline="", encoding="utf-8") as file:
    reader = csv.DictReader(file)

    for row in reader:
        amount = Decimal(row["amount"])
        transaction_date = date.fromisoformat(row["date"])
        category = row["category"]

        month = transaction_date.strftime("%Y-%m")

        if amount > 0:
            total_credits += amount
        elif amount < 0:
            total_debits += abs(amount)

        if category == "income" and amount > 0:
            eligible_income += amount
            monthly_income[month] += amount

net_cash_flow = total_credits - total_debits

print("Financial Summary")
print("-" * 30)

print(f"Total credits: ${total_credits:,.2f}")
print(f"Total debits: ${total_debits:,.2f}")
print(f"Net cash flow: ${net_cash_flow:,.2f}")
print(f"Eligible income: ${eligible_income:,.2f}")

print("\nMonthly Eligible Income")

for month, income in sorted(monthly_income.items()):
    print(f"{month}: ${income:,.2f}")
```

Run the example:

```bash
python analyze.py
```

Expected output:

```text
Financial Summary
------------------------------
Total credits: $38,000.00
Total debits: $9,500.00
Net cash flow: $28,500.00
Eligible income: $30,000.00

Monthly Eligible Income
2026-01: $10,000.00
2026-02: $12,000.00
2026-03: $8,000.00
```

Notice that transfers, refunds and unidentified deposits contribute to cash flow but are excluded from eligible income in this example.

Production implementations should also validate account ownership, statement periods, currencies, source documents and transaction classifications.

## Mortgage income calculation

Mortgage lenders may use bank statements to assess self-employed borrowers under certain bank statement loan programs.

A simplified business bank statement income calculation can be expressed as:

```text
Eligible deposits
----------------- × (1 - Expense factor) × Ownership share
  Months covered

= Estimated qualifying monthly income
```

### Example calculation

| Parameter | Value |
| --- | --- |
| Total eligible deposits | $30,000 |
| Verified months covered | 3 |
| Expense factor | 50% |
| Business ownership | 80% |
| Estimated monthly income | $4,000 |

Python implementation:

```python
from decimal import Decimal

eligible_deposits = Decimal("30000.00")
months_covered = 3
expense_factor = Decimal("0.50")
ownership_share = Decimal("0.80")

if months_covered <= 0:
    raise ValueError("Months covered must be positive")

if not Decimal("0") <= expense_factor <= Decimal("1"):
    raise ValueError("Invalid expense factor")

if not Decimal("0") <= ownership_share <= Decimal("1"):
    raise ValueError("Invalid ownership share")

monthly_income = (
    eligible_deposits
    / months_covered
    * (Decimal("1") - expense_factor)
    * ownership_share
)

print(f"Estimated monthly income: ${monthly_income:,.2f}")
```

Expected output:

```text
Estimated monthly income: $4,000.00
```

The three-month period is used only to demonstrate the formula. Actual bank statement mortgage programs commonly require 12 or 24 months of documentation, subject to lender requirements.

Missing statements must be investigated rather than treated as zero-income months or silently ignored.

Expense factors, eligible deposits and ownership adjustments depend on the lender's current underwriting guidelines.

Useful resources:

- [Free bank statement income calculator](https://www.statementsight.com/tools/bank-statement-income-calculator)
- [Bank statement income analysis software](https://www.statementsight.com/features/bank-statement-income-analysis)
- [How to calculate bank statement income in Excel](https://www.statementsight.com/guides/calculate-bank-statement-income-in-excel)

## Bank statement analysis in Excel

Bank statement transactions can be organized into four basic columns.

| Date | Description | Amount | Category |
| --- | --- | --- | --- |
| 2026-01-05 | Client A | 10000 | income |
| 2026-01-12 | Own savings transfer | 2000 | own_transfer |
| 2026-01-20 | Office expenses | -3000 | expense |

Assuming amounts are in column C and categories are in column D, the following formulas can be used.

### Calculate total deposits

```excel
=SUMIF(C2:C1000,">0",C2:C1000)
```

### Calculate total withdrawals

```excel
=-SUMIF(C2:C1000,"<0",C2:C1000)
```

### Calculate eligible income

```excel
=SUMIFS(C2:C1000,D2:D1000,"income",C2:C1000,">0")
```

### Calculate net cash flow

```excel
=SUM(C2:C1000)
```

### Calculate estimated qualifying monthly income

Assuming:

- F2 contains eligible deposits.
- F3 contains verified months covered.
- F4 contains the expense percentage.
- F5 contains the ownership percentage.

```excel
=IF(F3>0,(F2/F3)*(1-F4)*F5,"Review period")
```

For large transaction datasets, Excel PivotTables can also help summarize credits, debits and income by month, counterparty or category.

For more examples, read the [bank statement income calculation guide for Excel](https://www.statementsight.com/guides/calculate-bank-statement-income-in-excel).

## Bank statement reconciliation

Balance reconciliation is an important part of validating extracted financial information.

The basic relationship is:

```text
Opening Balance + Credits - Debits = Closing Balance
```

Example:

| Item | Amount |
| --- | ---: |
| Opening balance | $5,000 |
| Total credits | $38,000 |
| Total debits | $9,500 |
| Expected closing balance | $33,500 |

Python example:

```python
from decimal import Decimal

opening_balance = Decimal("5000.00")
credits = Decimal("38000.00")
debits = Decimal("9500.00")
reported_closing_balance = Decimal("33500.00")

expected_closing_balance = opening_balance + credits - debits

difference = (
    expected_closing_balance - reported_closing_balance
)

if difference == Decimal("0.00"):
    print("Balance reconciled successfully")
else:
    print(f"Balance discrepancy: ${difference:,.2f}")
```

This example demonstrates aggregate reconciliation for one account. Real-world implementations should reconcile each statement individually, verify running balances where available and check continuity between consecutive statements.

A matching closing balance does not prove that every transaction is correct or that a statement is authentic.

Useful resources:

- [Free bank reconciliation calculator](https://www.statementsight.com/tools/bank-reconciliation-calculator)
- [How to check bank statements for missing or duplicate transactions](https://www.statementsight.com/guides/how-to-check-bank-statements-for-missing-transactions)
- [Average daily balance calculator](https://www.statementsight.com/tools/average-daily-balance-calculator)

## Transaction categorization

Not every deposit represents income.

For example, a transfer between two accounts owned by the same borrower can inflate apparent income if counted more than once.

A basic transaction categorization model may include:

| Category | Example | Income treatment in this example |
| --- | --- | --- |
| Business income | Client payment | Include |
| Own-account transfer | Savings to checking | Exclude |
| Loan proceeds | Business loan deposit | Exclude |
| Refund | Vendor reimbursement | Exclude |
| Reversal | Returned transaction | Exclude |
| Investment income | Interest or dividends | Review separately |
| Gift | Family gift | Review separately |
| Needs review | Unknown deposit | Exclude until verified |

Classification should be reviewed against the underlying transaction evidence and the relevant lender's requirements.

Some lender programs treat transfers or other income sources differently. A universal classification rule should not be assumed.

### Rule-based classification example

```python
def suggest_category(description, amount):
    text = description.lower()

    if amount < 0:
        return "expense"

    if "refund" in text or "reversal" in text:
        return "refund"

    if "transfer" in text:
        return "needs_review"

    if "loan proceeds" in text:
        return "loan"

    return "needs_review"
```

This is a basic suggestion mechanism, not a reliable income classification model. Transaction descriptions alone are insufficient to establish account ownership or the true source of funds.

Human review remains necessary.

## Free bank statement tools

StatementSight provides browser-based financial calculators and document utilities. These tools are designed to run locally in the browser without requiring an account.

### Financial calculators

| Tool | Purpose |
| --- | --- |
| [Bank Statement Income Calculator](https://www.statementsight.com/tools/bank-statement-income-calculator) | Estimate monthly bank statement income using lender-specific assumptions. |
| [Debt-to-Income Ratio Calculator](https://www.statementsight.com/tools/debt-to-income-ratio-calculator) | Calculate the relationship between monthly debts and income. |
| [Average Daily Balance Calculator](https://www.statementsight.com/tools/average-daily-balance-calculator) | Calculate an account's average daily balance. |
| [Bank Reconciliation Calculator](https://www.statementsight.com/tools/bank-reconciliation-calculator) | Compare bank balances and accounting records. |
| [Large Deposit Calculator](https://www.statementsight.com/tools/large-deposit-calculator) | Review deposits against applicable conventional mortgage criteria. |
| [Rental Income Calculator](https://www.statementsight.com/tools/rental-income-calculator) | Estimate rental income for mortgage documentation. |

### PDF and mortgage document utilities

| Tool | Purpose |
| --- | --- |
| [Bank Statement PDF Password Remover](https://www.statementsight.com/tools/remove-password-from-bank-statement-pdf) | Remove a PDF password when you know the password and are authorized to modify the document. |
| [Bank Statement Redaction Tool](https://www.statementsight.com/tools/redact-bank-statement) | Redact sensitive information before sharing documents. |
| [Letter of Explanation Generator](https://www.statementsight.com/tools/letter-of-explanation-generator) | Prepare a draft explanation for large deposits. |
| [Mortgage Gift Letter Generator](https://www.statementsight.com/tools/gift-letter-for-mortgage) | Prepare a gift letter for review and signature. |

Browse the complete collection: [Free Bank Statement Tools](https://www.statementsight.com/tools).

## PDF to Excel and CSV conversion

Bank statements can be converted into structured formats for financial analysis, reporting and accounting workflows.

### PDF to Excel

Excel is useful when users need:

- Multiple worksheets.
- Financial formulas.
- Transaction filtering.
- PivotTables.
- Summaries grouped by counterparty.
- Statement-level balance checks.

Resource: [Bank Statement to Excel Converter](https://www.statementsight.com/features/bank-statement-to-excel)

### PDF to CSV

CSV is useful when users need:

- Python-based data processing.
- Database imports.
- Financial data pipelines.
- Spreadsheet interoperability.
- Transaction-level analysis.

Resource: [Bank Statement to CSV Converter](https://www.statementsight.com/features/bank-statement-to-csv)

### Merge multiple bank statements

Combining statements can make it easier to analyze financial activity across months and bank accounts.

When merging statements:

1. Retain each transaction's source statement.
2. Identify the account associated with each transaction.
3. Normalize dates and transaction amounts.
4. Preserve transactions with the same date and amount unless they are confirmed duplicates.
5. Keep different currencies separate unless an appropriate conversion method is applied.
6. Verify the balances of each source statement.
7. Investigate missing statement periods.

Resource: [Merge Multiple Bank Statements](https://www.statementsight.com/features/merge-bank-statements)

## Mortgage underwriting checklist

The following checklist can help prepare a bank statement mortgage file for professional review.

### Document completeness

- [ ] All required statement months are available.
- [ ] Each statement includes all necessary pages.
- [ ] Account ownership has been reviewed.
- [ ] Statement periods are consecutive.
- [ ] Missing statements have been requested.

### Transaction review

- [ ] Deposits are grouped by payer where practical.
- [ ] Business income is identified.
- [ ] Own-account transfers are reviewed.
- [ ] Loan proceeds and refunds are identified.
- [ ] Unclear deposits are documented.
- [ ] Large deposits are reviewed under the applicable program rules.
- [ ] Possible circular transfers are investigated.

### Financial validation

- [ ] Opening and closing balances reconcile.
- [ ] Running balances are checked where available.
- [ ] Duplicate transactions are reviewed.
- [ ] NSF and overdraft fees are identified.
- [ ] Income trends are reviewed.
- [ ] Relevant recurring debt payments are investigated.

### Income calculation

- [ ] Eligible deposits are verified.
- [ ] The lender's required statement period is confirmed.
- [ ] The appropriate expense factor is applied.
- [ ] Business ownership is confirmed.
- [ ] Income calculations are documented.
- [ ] Supporting explanations are collected.

This checklist is educational and does not replace lender underwriting requirements.

Read the complete [borrower bank statement review checklist](https://www.statementsight.com/guides/how-to-review-borrower-bank-statements).

## Guides and educational resources

### Mortgage and income analysis

- [How to review a borrower's bank statements](https://www.statementsight.com/guides/how-to-review-borrower-bank-statements)
- [How to calculate bank statement income in Excel](https://www.statementsight.com/guides/calculate-bank-statement-income-in-excel)
- [How to get 12 or 24 months of bank statements](https://www.statementsight.com/guides/how-to-get-12-months-of-bank-statements)

### Financial data processing

- [How to identify missing or duplicate bank transactions](https://www.statementsight.com/guides/how-to-check-bank-statements-for-missing-transactions)
- [Convert PDF bank statements to Excel](https://www.statementsight.com/features/bank-statement-to-excel)
- [Convert PDF bank statements to CSV](https://www.statementsight.com/features/bank-statement-to-csv)
- [Merge multiple bank statements](https://www.statementsight.com/features/merge-bank-statements)

### Additional resources

- [Bank Statement Guides](https://www.statementsight.com/guides)
- [Accounting Data Import Guides](https://www.statementsight.com/integrations)
- [Frequently Asked Questions](https://www.statementsight.com/faq)

## Developer resources

The following libraries and documentation are useful when building financial data processing workflows.

| Resource | Purpose |
| --- | --- |
| [Python](https://www.python.org/) | Financial data processing and automation. |
| [Python Decimal](https://docs.python.org/3/library/decimal.html) | Decimal arithmetic for monetary values. |
| [Python CSV](https://docs.python.org/3/library/csv.html) | Reading and writing CSV data. |
| [Pandas](https://pandas.pydata.org/) | Data cleaning, grouping and financial analysis. |
| [OpenPyXL](https://openpyxl.readthedocs.io/) | Reading and writing Excel workbooks. |
| [PDFPlumber](https://github.com/jsvine/pdfplumber) | Extracting text and tables from PDF documents. |
| [PyMuPDF](https://github.com/pymupdf/PyMuPDF) | PDF document processing and extraction. |
| [DuckDB](https://duckdb.org/) | SQL-based analysis of structured datasets. |
| [SQLite](https://www.sqlite.org/) | Lightweight transaction data storage. |

### Mortgage industry references

- [Fannie Mae Selling Guide](https://selling-guide.fanniemae.com/)
- [Freddie Mac Seller/Servicer Guide](https://guide.freddiemac.com/)
- [Consumer Financial Protection Bureau](https://www.consumerfinance.gov/)

Conventional mortgage guidance should not be assumed to apply directly to every non-QM bank statement loan program.

## Data privacy and security

Bank statements contain highly sensitive personal and financial information.

When developing financial data processing applications:

- Never upload real customer bank statements to public GitHub repositories.
- Use synthetic transaction data for examples and testing.
- Avoid exposing bank account numbers.
- Encrypt financial data during storage and transmission.
- Restrict access to authorized users.
- Avoid logging sensitive transaction descriptions unnecessarily.
- Protect PDF passwords and authentication credentials.
- Remove temporary documents when no longer needed.
- Review third-party document processing providers.
- Implement appropriate data retention and deletion procedures.

### CSV injection prevention

Transaction descriptions may contain characters that spreadsheet applications interpret as formulas.

When exporting untrusted text to CSV, consider escaping potentially dangerous formula prefixes.

```python
def spreadsheet_safe_text(value):
    value = str(value)

    if value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value

    return value
```

Apply this only to untrusted text fields, not legitimate numeric amounts.

This is a basic precaution, not a complete guarantee against CSV injection across all spreadsheet applications.

Reference: [OWASP CSV Injection](https://owasp.org/www-community/attacks/CSV_Injection)

For information about StatementSight's hosted service, see its published [Security and Data Handling](https://www.statementsight.com/security) documentation.

## Frequently asked questions

### Can bank statements be converted to Excel?

Yes. PDF transaction data can be extracted and organized into Excel workbooks containing transaction rows, totals and balance summaries.

Extraction quality depends on the document format and should be validated against the original statements.

### Can multiple bank statements be combined?

Yes. Transactions from different months and accounts can be consolidated into a structured dataset while retaining their original source information.

### Can Python analyze bank statements?

Yes. Python can process extracted transaction data using libraries such as CSV, Decimal and Pandas.

PDF extraction requires additional tools and document-specific validation.

### How is bank statement income calculated?

Eligible deposits are typically averaged over the required statement period, with relevant expense and ownership adjustments according to the lender's program.

### Are all bank deposits considered income?

No. Transfers, refunds, loan proceeds and other non-income deposits may need to be excluded or assessed separately.

### Can a balance check detect fraudulent bank statements?

No. Balance reconciliation checks mathematical consistency, not document authenticity.

Additional verification is required to establish whether a statement is genuine.

### Does this repository contain a complete PDF extraction application?

No. It contains sample data, educational code, calculation examples and links to relevant financial resources.

### Does StatementSight replace mortgage underwriting?

No. StatementSight helps prepare and analyze financial information. The lender and underwriter remain responsible for the final lending decision.

## Contributing

Contributions are welcome through GitHub issues and pull requests.

Useful contributions include:

- Additional bank statement analysis examples.
- Synthetic financial datasets.
- Better transaction validation methods.
- Excel and CSV processing examples.
- Financial calculation improvements.
- Documentation corrections.
- Data privacy and security improvements.
- Additional educational resources.

Please use fictional data in every contribution.

Do not submit real bank statements, account numbers, personal financial information, borrower documents, credentials or confidential business data.

## About StatementSight

[StatementSight](https://www.statementsight.com/) is a bank statement analysis platform built for mortgage brokers, loan officers and financial professionals.

Its hosted application supports:

- Bank statement income analysis.
- PDF bank statement to Excel conversion.
- PDF bank statement to CSV conversion.
- Multiple statement consolidation.
- Transaction grouping by counterparty.
- Income and non-income deposit classification.
- Statement balance checks.
- Financial review flags.
- Downloadable income worksheets.

The platform is designed to help professionals prepare structured financial information while retaining control over deposit classifications and lender assumptions.

### Official resources

- [StatementSight Website](https://www.statementsight.com/)
- [All Product Features](https://www.statementsight.com/features)
- [Free Financial Tools](https://www.statementsight.com/tools)
- [Bank Statement Guides](https://www.statementsight.com/guides)
- [Security and Data Handling](https://www.statementsight.com/security)
- [Pricing](https://www.statementsight.com/pricing)
- [FAQ](https://www.statementsight.com/faq)

---

Maintained by the StatementSight team.

All sample transactions and financial datasets in this repository are fictional.

This repository is provided for educational and informational purposes. It does not constitute financial, legal, tax, accounting or mortgage lending advice.

StatementSight is not a lender and is not affiliated with any bank. All income calculations and financial results require appropriate professional review.
