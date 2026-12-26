
<h1 align="center">Financial Statements & Accounting Model</h1>

<h3 align="center">
End-to-End Accounting Cycle | Financial Modeling | Financial Reporting & Analysis
</h3>

<p align="center">
  <img src="https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white">
  <img src="https://img.shields.io/badge/Financial_Accounting-14213D?style=for-the-badge">
  <img src="https://img.shields.io/badge/Financial_Modeling-2563EB?style=for-the-badge">
  <img src="https://img.shields.io/badge/Data_Validation-15803D?style=for-the-badge">
</p>

<p align="center">
  <b>Transforming Business Transactions into Integrated Financial Statements and Actionable Financial Insights</b>
</p>

<p align="center">
  <a href="./Financial_Statements_Project_Solved.xlsx"><b>Download Excel Workbook</b></a> •
  <a href="#financial-performance-highlights">Financial Highlights</a> •
  <a href="#accounting-workflow">Accounting Workflow</a> •
  <a href="#key-business-insights">Business Insights</a>
</p>

---

## Executive Summary

This project presents an end-to-end financial accounting and reporting model developed using Microsoft Excel.

The model demonstrates how business transactions can be transformed into structured accounting records, double-entry journal postings, general ledger balances, trial balances, and integrated financial statements.

The primary objective is to establish a transparent, formula-driven financial reporting workflow that supports business performance evaluation, financial position analysis, cash flow monitoring, and internal data validation.

The project incorporates three fundamental financial statements:

- Income Statement (Profit & Loss Statement)
- Balance Sheet (Statement of Financial Position)
- Cash Flow Statement (Indirect Method)

The model also includes reconciliation controls to evaluate numerical consistency throughout the accounting process.

---

## Project Profile

| Project Attribute | Description |
| :--- | :--- |
| Project Name | Financial Statements & Accounting Model |
| Business Case | Professionals Legacy Pvt Limited |
| Reporting Period | July – August 2023 |
| Reporting Currency | PKR |
| Development Platform | Microsoft Excel |
| Project Category | Financial Accounting & Analytics |
| Model Structure | Formula-Driven Integrated Accounting Model |
| Total Worksheets | 10 |
| Source Transactions | 14 |
| Journal Postings | 28 |
| Classified Accounts | 15 |
| Financial Statements | 3 |
| Reconciliation Controls | 5 |

---

## Business Problem

Organizations need accurate and structured financial information to evaluate financial performance, monitor liquidity, manage resources, and support management decision-making.

Unstructured accounting records and repetitive manual calculations can increase the risk of inconsistencies between financial statements.

This project addresses the problem by connecting transaction records, account classifications, monthly accounting balances, financial statements, and validation controls within a single Excel workbook.

---

## Project Objectives

- Establish a structured accounting workflow.
- Record business transactions using double-entry accounting principles.
- Classify accounts according to their financial nature.
- Generate debit and credit journal postings.
- Maintain account-wise general ledger balances.
- Prepare monthly and cumulative trial balances.
- Develop three integrated financial statements.
- Evaluate profitability and financial position.
- Analyze operating, investing, and financing cash flows.
- Implement financial reconciliation controls.
- Communicate financial results through structured reporting.

---

## Financial Performance Highlights

<div align="center">

| Total Revenue | Gross Profit | Net Profit |
| :---: | :---: | :---: |
| **PKR 1.225M** | **PKR 735K** | **PKR 332.5K** |

| Closing Assets | Closing Cash & Bank | Gross Profit Margin |
| :---: | :---: | :---: |
| **PKR 6.225M** | **PKR 4.415M** | **60.00%** |

| Worksheets | Journal Postings | Validation Controls |
| :---: | :---: | :---: |
| **10** | **28** | **5/5 Passed** |

</div>

![Financial Statement Summary](./01-financial-statement-summary.png)

---

## Accounting Workflow

The accounting model follows a structured process from transaction recording to financial statement preparation and reconciliation.

```mermaid
flowchart TD
    A[Business Transactions] --> B[Double-Entry Journal]
    X[Chart of Accounts] --> B
    B --> C[General Ledger]
    C --> D[Trial Balance]
    D --> E[Income Statement]
    D --> F[Balance Sheet]
    E --> F
    E --> G[Cash Flow Statement]
    F --> G
    E --> H[Financial Performance Summary]
    F --> H
    G --> H
    D --> I[Financial Reconciliation]
    F --> I
    G --> I
```

### Workflow Explanation

| Stage | Process | Output |
| :--- | :--- | :--- |
| 01 | Record source transactions | Structured transaction records |
| 02 | Map account codes | Classified accounting records |
| 03 | Generate journal postings | Double-entry journal |
| 04 | Aggregate transactions by account | General ledger |
| 05 | Consolidate monthly balances | Trial balance |
| 06 | Calculate revenue and expenses | Income statement |
| 07 | Calculate assets and liabilities | Balance sheet |
| 08 | Classify cash movements | Cash flow statement |
| 09 | Validate financial relationships | Reconciliation checks |
| 10 | Consolidate financial results | Project summary |

---

## 1. Source Transactions & Chart of Accounts

The model begins with 14 business transactions covering business financing, operating activities, inventory-related transactions, expenses, and other accounting events.

Each transaction is assigned standardized debit and credit account codes.

### Account Classifications

- Assets
- Liabilities
- Owner's Equity
- Revenue
- Cost of Goods Sold
- Operating Expenses
- Income Tax Expense

The Chart of Accounts contains 15 classified accounts and supports consistent transaction mapping throughout the accounting workflow.

---

## 2. Double-Entry Journal

Every source transaction generates corresponding debit and credit postings according to its accounting classification.

![Double-Entry Journal](./06-double-entry-journal.png)

### Journal Summary

| Metric | Result |
| :--- | ---: |
| Source Transactions | 14 |
| Journal Postings | 28 |
| Total Debits | PKR 10,117,500 |
| Total Credits | PKR 10,117,500 |
| Debit-Credit Difference | 0 |

### Technical Implementation

- Transaction references
- Standardized account codes
- Account mapping using VLOOKUP
- Formula-driven debit and credit values
- Cross-worksheet data integration

The journal maintains equal debit and credit totals across the supplied transactions.

---

## 3. General Ledger

The General Ledger consolidates accounting transactions by individual account.

Each account maintains a running balance calculated from its cumulative debit and credit movements.

### Ledger Features

- Account-wise transaction classification
- Running debit and credit balances
- Formula-driven account aggregation
- Transaction traceability
- Integration with monthly trial balance

### Excel Formula Example

```excel
=SUMIF($C$6:C6,C6,$E$6:E6)-SUMIF($C$6:C6,C6,$F$6:F6)
```

This formula calculates the cumulative net balance for the corresponding account.

---

## 4. Trial Balance

The Trial Balance consolidates account-level balances and validates debit-credit equality for the reporting period.

![Trial Balance](./05-trial-balance.png)

### Monthly Trial Balance Results

| Reporting Period | Total Debits | Total Credits | Difference |
| :--- | ---: | ---: | ---: |
| July 2023 | 9,830,000 | 9,830,000 | 0 |
| August 2023 | 287,500 | 287,500 | 0 |
| Combined | 10,117,500 | 10,117,500 | 0 |

The model demonstrates consistent debit-credit equality for both months.

### Calculation Methodology

- Debit and credit aggregation using SUMIFS
- Account-specific transaction filtering
- Monthly date-range calculations
- Closing balance calculation
- Cross-sheet financial references

---

## 5. Income Statement

The Income Statement evaluates business profitability by measuring revenue, direct costs, gross profit, operating expenses, taxation, and net income.

![Income Statement](./02-income-statement.png)

### Detailed Profitability Analysis

All amounts are expressed in PKR.

| Financial Particulars | July 2023 | August 2023 | Combined |
| :--- | ---: | ---: | ---: |
| Sales Revenue | 1,225,000 | 0 | 1,225,000 |
| Cost of Goods Sold | 490,000 | 0 | 490,000 |
| Gross Profit | 735,000 | 0 | 735,000 |
| Operating Expenses | 115,000 | 145,000 | 260,000 |
| Profit Before Tax | 620,000 | -145,000 | 475,000 |
| Income Tax Expense | 0 | 142,500 | 142,500 |
| Net Profit / Loss | 620,000 | -287,500 | 332,500 |

### Profitability KPIs

The following ratios are calculated from the reported workbook results.

| KPI | Combined Result |
| :--- | ---: |
| Gross Profit Margin | 60.00% |
| Net Profit Margin | 27.14% |
| Profit Before Tax Margin | 38.78% |
| Operating Expense to Revenue Ratio | 21.22% |

### Financial Interpretation

The business generated positive profitability in July. However, August recorded a loss due to operating expenses and accrued taxation without corresponding recorded revenue.

Despite the August loss, the combined reporting period remained profitable.

---

## 6. Balance Sheet

The Balance Sheet presents the financial position of the company at the end of each reporting period.

The model calculates assets, liabilities, retained financial results, and owner's equity.

![Balance Sheet](./03-balance-sheet.png)

### Assets, Liabilities & Equity

| Financial Particulars | July 2023 | August 2023 |
| :--- | ---: | ---: |
| Current Assets | 6,120,000 | 5,975,000 |
| Non-Current Assets | 250,000 | 250,000 |
| Total Assets | 6,370,000 | 6,225,000 |
| Total Liabilities | 750,000 | 892,500 |
| Owner's Capital | 5,000,000 | 5,000,000 |
| Total Equity | 5,620,000 | 5,332,500 |
| Total Liabilities & Equity | 6,370,000 | 6,225,000 |
| Balance Difference | 0 | 0 |

### Accounting Equation

**Assets = Liabilities + Owner's Equity**

The accounting equation remains balanced at the end of both reporting months.

### Financial Interpretation

Total equity declined between July and August due to the net loss recorded during August.

The company also experienced an increase in liabilities following the recognition of accrued income tax.

---

## 7. Cash Flow Statement

The Cash Flow Statement was prepared using the indirect method.

The statement classifies cash movements into operating, investing, and financing activities.

![Cash Flow Statement](./04-cash-flow-statement.png)

### Cash Flow Analysis

| Cash Flow Category | July | August | Combined |
| :--- | ---: | ---: | ---: |
| Operating Activities | -190,000 | -145,000 | -335,000 |
| Investing Activities | -250,000 | 0 | -250,000 |
| Financing Activities | 5,000,000 | 0 | 5,000,000 |
| Net Change in Cash | 4,560,000 | -145,000 | 4,415,000 |

### Closing Cash Position

**PKR 4,415,000**

### Financial Interpretation

The company generated negative operating cash flow despite reporting positive cumulative net income.

This difference demonstrates why profitability and cash generation should be evaluated together.

The company's closing cash position was largely supported by the owner's capital contribution rather than positive operating cash generation.

---

## 8. Supplementary Liquidity Analysis

The following financial indicators are derived separately from the Balance Sheet values for analytical interpretation.

They supplement the workbook's core financial statement outputs.

| Liquidity Indicator | July 2023 | August 2023 |
| :--- | ---: | ---: |
| Current Ratio | 8.16x | 6.69x |
| Working Capital | 5,370,000 | 5,082,500 |
| Cash and Bank Balance | 4,560,000 | 4,415,000 |

### Calculation Formulas

- Current Ratio = Current Assets / Current Liabilities
- Working Capital = Current Assets - Current Liabilities

### Business Insight

The company maintained positive working capital during both months. However, the decline in the current ratio and cash balance indicates weaker short-term financial coverage in August.

---

## 9. Financial Reconciliation & Validation

The accounting model includes reconciliation controls to evaluate numerical consistency between transactions, ledger balances, trial balances, and financial statements.

![Financial Reconciliation Checks](./07-financial-reconciliation-checks.png)

### Reconciliation Results

| Validation Control | July | August |
| :--- | :---: | :---: |
| Journal Debit-Credit Equality | PASS | PASS |
| Trial Balance Closing Difference | PASS | PASS |
| Balance Sheet Accounting Equation | PASS | PASS |
| Cash Flow and Balance Sheet Reconciliation | PASS | PASS |
| Cash Movement and Ledger Reconciliation | PASS | PASS |

### Validation Formula Example

```excel
=IF(AND(ABS(B6)<0.01,ABS(C6)<0.01),"PASS","REVIEW")
```

### Final Validation Result

All five reconciliation controls passed for both reporting periods.

These checks establish numerical consistency within the supplied dataset but do not constitute an independent financial audit.

---

## Excel Functions & Technical Expertise

| Excel Function / Technique | Application |
| :--- | :--- |
| VLOOKUP | Account-code mapping |
| SUM | Financial totals and subtotals |
| SUMIF | Single-condition account aggregation |
| SUMIFS | Account-wise and period-specific aggregation |
| IF | Conditional validation |
| AND | Multiple-condition validation |
| ABS | Absolute reconciliation difference |
| Absolute Cell References | Structured formula ranges |
| Cross-Sheet References | Financial statement integration |
| Running Balances | General ledger calculation |
| Conditional Status Checks | Financial data validation |
| Structured Tables | Financial presentation |

---

## Formula Reference

### Account Mapping

```excel
=VLOOKUP(D6,'Chart of Accounts'!$A$6:$D$20,2,FALSE)
```

### Gross Profit

```excel
=B6-B7
```

### Total Operating Expenses

```excel
=SUM(B10:B13)
```

### Net Profit

```excel
=B15-B16
```

### Balance Sheet Reconciliation

```excel
=B12-B21
```

### Cash Flow Reconciliation

```excel
=B21-B22
```

The examples above correspond to their respective worksheets and demonstrate how the model integrates financial calculations across multiple reporting components.

---

## Workbook Architecture

| Worksheet | Primary Function |
| :--- | :--- |
| Project | Financial summary and assumptions |
| Transactions | Source business transaction records |
| Chart of Accounts | Account mapping and classification |
| Journal | Double-entry journal postings |
| Ledger | Account-wise running balances |
| Trial Balance | Monthly and cumulative accounting balances |
| Income Statement | Profitability reporting |
| Balance Sheet | Financial position reporting |
| Cash Flow | Cash movement reporting |
| Checks | Financial reconciliation controls |

---

## Key Business Insights

### Profitability

The company generated a combined net profit of PKR 332,500 with a gross profit margin of 60%.

### Revenue Performance

All recorded sales revenue occurred in July. August recorded no sales revenue while continuing to recognize expenses.

### Cash Flow

Operating cash flow remained negative across both months, highlighting a difference between accounting profitability and operating cash generation.

### Financial Position

Closing assets amounted to PKR 6,225,000, while closing equity declined to PKR 5,332,500.

### Financing Dependence

The owner's capital contribution of PKR 5,000,000 was the primary source of financing during the case-study period.

### Liquidity

Working capital remained positive, although liquidity indicators weakened during August.

### Financial Data Consistency

The journal, trial balance, balance sheet, and cash flow relationships passed all five reconciliation controls.

---

## Business Recommendations

- Monitor cash flow alongside reported profitability.
- Investigate periods with recorded expenses but no corresponding revenue.
- Strengthen working capital management.
- Review inventory and receivables collection practices.
- Maintain appropriate operating cash reserves.
- Monitor financing dependency.
- Review operating expenses and cost behavior regularly.
- Reconcile accounting balances before preparing management reports.
- Establish consistent monthly financial performance monitoring.

---

## Practical Business Applications

This model demonstrates accounting and analytical techniques relevant to:

- Financial Accounting
- Financial Reporting
- Management Accounting
- Financial Planning & Analysis
- Business Performance Evaluation
- Working Capital Analysis
- Accounting Reconciliation
- Management Information Systems
- Small Business Financial Reporting

---

## Data Source & Accounting Assumptions

This project is based on an instructional financial accounting case study covering July and August 2023.

Important case-study assumptions include:

- Sales values follow the worked journal instead of the differing initial exercise figures.
- Computer equipment is capitalized.
- Depreciation is not included because the source case does not provide a depreciation entry.
- Income tax is recognized as an accrued expense and liability.
- Transfers between cash and bank accounts do not change total cash.
- Financial results are based exclusively on the supplied case-study transactions.

---

## Model Limitations

- The reporting period covers two months only.
- Financial outputs depend on the completeness and accuracy of source transactions.
- Formula ranges and date criteria are predefined.
- Additional transactions or reporting periods may require formula adjustments.
- No independent audit or external financial verification was performed.
- The workbook is a historical reporting model rather than a forward-looking financial forecast.

---

## Future Enhancement Opportunities

Potential improvements for future versions include:

- Expandable Excel Tables and dynamic reporting ranges
- Automated transaction imports through Power Query
- Monthly financial dashboards
- Budget versus Actual Analysis
- Multi-period financial ratio analysis
- Financial forecasting and scenario modeling
- Power BI reporting integration
- Enhanced accounting error detection
- Automated management reporting

These are proposed enhancements rather than features already implemented in the current workbook.

---

## Repository Structure

```text
Financial-Statements-Accounting-Model/
│
├── Financial_Statements_Project_Solved.xlsx
│
├── 01-financial-statement-summary.png
├── 02-income-statement.png
├── 03-balance-sheet.png
├── 04-cash-flow-statement.png
├── 05-trial-balance.png
├── 06-double-entry-journal.png
├── 07-financial-reconciliation-checks.png
│
└── README.md
```

---

## How to Explore the Project

1. Download the Excel workbook from this repository.
2. Open the file using Microsoft Excel.
3. Review the source Transactions worksheet.
4. Explore the Chart of Accounts and Journal.
5. Review account-wise ledger calculations.
6. Verify the monthly Trial Balance.
7. Analyze the three financial statements.
8. Review the reconciliation controls.
9. Explore the financial performance summary.

[Download Complete Excel Workbook](./Financial_Statements_Project_Solved.xlsx)

---

## Skills Demonstrated

### Financial & Accounting Skills

- Financial Statement Analysis
- Financial Accounting
- Financial Reporting
- Financial Modeling
- Double-Entry Accounting
- General Ledger Management
- Trial Balance Preparation
- Income Statement Preparation
- Balance Sheet Preparation
- Cash Flow Analysis
- Profitability Analysis
- Working Capital Analysis
- Financial Reconciliation

### Technical & Analytical Skills

- Microsoft Excel
- Formula-Driven Calculations
- Advanced Conditional Aggregation
- Lookup Functions
- Data Classification
- Cross-Worksheet Integration
- Data Validation
- Structured Model Development
- Financial Data Interpretation
- Business Insight Generation

---

## Project Conclusion

This project demonstrates the transformation of source-level business transactions into integrated financial reporting outputs through a structured Excel-based accounting workflow.

By combining financial accounting principles, spreadsheet modeling, financial performance analysis, and reconciliation controls, the project illustrates practical capabilities in financial analytics and business reporting.

The final model highlights the importance of accurate accounting records, transparent calculations, and consistent financial data validation in supporting informed business decisions.

---

<div align="center">

## Project Author

### Junaed Bogdadi

**Financial Analytics | Data Analysis | Microsoft Excel | Financial Modeling**

<a href="https://github.com/junaed-bogdadi">
<img src="https://img.shields.io/badge/GitHub-View_My_Portfolio-181717?style=for-the-badge&logo=github&logoColor=white">
</a>

---

*Turning Financial Data into Meaningful Business Insights.*

</div>
