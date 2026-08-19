# Bank Customer Details Report (Excel)

An end-to-end Excel data cleaning and analysis project on a ~3,000-row bank customer dataset, integrating customer, account, loan, and transaction data from multiple worksheets into a single unified view.

## What it does

Consolidates data spread across separate worksheets (Customer, Accounts, Loan, Transaction, Transaction Time) into one clean, unified `All_customer_details` sheet, then analyzes account distribution, transaction patterns, and customer balances/rewards.

## Data cleaning

- **Duplicates:** Identified and removed duplicate `Customer_id` and account number entries using Conditional Formatting and manual review
- **Formatting issues:** Removed invisible characters and extra spaces using `TRIM` and `CLEAN`
- **Currency standardization:** Converted inconsistent number formats to proper currency (₦), including replacing commas with decimal points via Find & Replace
- **Date standardization:** Normalized inconsistent date formats across sheets
- **Text cleanup:** Used `SUBSTITUTE` to strip stray characters (e.g. a leading "N" prefix in the loan column)

## Data integration

- Used **VLOOKUP** to pull Account Type, Opening Balance, Bank Loan (with `IFERROR` fallback to 0 for customers without loans), and transaction details into the unified sheet, using Account Number as the join key
- Built two **calculated fields**:
  - **Balance** — Bank Deposit minus Savings Deposit
  - **Reward** — a 2% bonus applied via `IF` logic to customers with a current balance above ₦500,000

## Analysis & visualization

- **Pivot tables** summarizing:
  - Account Type distribution (Domiciliary, Savings, Joint, Current, Fixed Deposit, Corporate — 3,000 accounts total)
  - Transaction Type distribution (Cash Withdrawal, Checks, Loan Payment, Money Deposit, Money Transfer, Online Payment)
- **Charts:** a column chart for account type distribution and a bar chart for transaction type distribution

## Tools & functions used

Conditional Formatting, VLOOKUP, IFERROR, IF, TRIM, CLEAN, SUBSTITUTE, Find & Replace, Pivot Tables, Charts.

## File

`DNS_EXCEL_PROJECT-BANK_CUSTOMER_DETAILS.xlsx` — open in Excel or Google Sheets to explore all sheets, formulas, and pivot tables directly.

---
Built by [Nwadigo Praise Akachukwu](https://www.linkedin.com/in/praisenwadigo) · [Portfolio](https://github.com/Ptechsoft)
