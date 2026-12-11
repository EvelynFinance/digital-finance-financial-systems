# Payment Reconciliation & Exception Management

## Background

In banking operations, reconciliation was an important part of my daily work. When transaction records did not match, we needed to investigate the differences, identify the cause, and take appropriate action.

For this project, I wanted to explore similar challenges in modern payment operations, including missing payment records, duplicate clearing records, incorrect amounts, and unresolved exceptions.

## Project Objective

My goal is to develop a repeatable reconciliation process that helps identify payment discrepancies, supports exception investigation, and improves financial controls.

This project uses simulated payment and clearing data to demonstrate common reconciliation challenges. No actual customer or confidential banking data is included.

## Version 1 — Excel Reconciliation Prototype

**Status:** Completed — December 2026

[Download the Excel Workbook](./Payment_Reconciliation_V1_Excel.xlsx)

### Business Requirements

- Compare internal payment records with external clearing records.
- Identify missing records, amount discrepancies, and potential duplicates.
- Record exceptions and support investigation and corrective actions.
- Track exception ownership and resolution status.
- Provide a financial control summary.
- Test reconciliation logic and document system limitations.

### Process Workflow

1. Prepare internal payment and external clearing data.
2. Match records using transaction IDs.
3. Compare payment amounts and clearing record counts.
4. Identify and classify discrepancies.
5. Record exceptions and document investigation findings.
6. Assign responsibility and track resolution status.
7. Review financial control metrics.

### Workbook Structure

| Worksheet | Purpose |
|---|---|
| 01_Internal_Payments | Internal payment records |
| 02_External_Clearing | External clearing records |
| 03_Reconciliation | Transaction matching and discrepancy identification |
| 04_Exception_Log | Exception investigation and resolution tracking |
| 05_Control_Summary | Financial and operational control metrics |
| 06_Test_Cases | Functional and regression testing documentation |
| 07_System_Limitations | Current limitations and future improvements |

### Technical Implementation

- SUMIF and COUNTIF
- XLOOKUP and FILTER for initial exception extraction
- IF and AND logical functions
- SUMPRODUCT and ABS
- Data Validation
- Conditional Formatting
- Formula-driven financial reporting
- Fixed-value exception snapshots to preserve record integrity

### Reconciliation Results

| Metric | Result |
|---|---:|
| Internal payment records | 10 |
| External clearing records | 11 |
| Total unique transaction IDs | 11 |
| Total internal payment amount | $7,350.00 |
| Total external clearing amount | $7,120.00 |
| Net reconciliation difference | $230.00 |
| Gross absolute difference | $1,830.00 |
| Matched transactions | 7 |
| Identified exceptions | 4 |
| Match rate | 63.64% |

### Exception Management

The prototype identifies four types of exceptions:

- Amount Mismatch
- Missing Clearing
- Potential Duplicate
- Missing Internal

The Exception Log records the identified date, financial difference, simulated root cause, proposed corrective action, assigned owner, investigation status, and resolution date.

The investigation findings and corrective actions are hypothetical examples created for this project.

### Financial Controls

The prototype incorporates the following controls:

- Transaction-level amount comparison
- Potential duplicate clearing detection
- Missing record identification
- Standardized exception status options
- Stable exception records
- Net and gross discrepancy reporting
- Outstanding and resolved exception monitoring

### Testing and Defect Remediation

Nine test cases were documented and passed during manual testing.

Testing covered transaction matching, exception identification, financial calculations, and exception status updates.

During the technical review, I identified and corrected issues involving hardcoded financial totals, dynamic exception records, and formatting rule coverage.

Regression testing was performed after these corrections to verify that existing functions continued to work as expected.

### Current Limitations

- Manual transaction ID preparation
- Fixed reconciliation and summary ranges
- Manual exception log updates
- No currency validation
- No internal duplicate detection
- No mandatory resolution date validation
- No independent settlement verification

This workbook is a learning prototype, not a production-ready financial system.

## Development Plan

| Version | Technology | Status |
|---|---|---|
| V1 | Excel formulas | Completed |
| V1 Enhancement | Excel Power Query | Planned |
| V2 | SQL | Planned |
| V3 | Python | Planned |

Future versions will build on the same business scenario to improve data processing, reconciliation automation, exception tracking, and financial controls.

## Professional Learning

Through this project, I am applying my banking operations experience to financial systems development while strengthening my technical skills in data processing, business requirements, financial automation, and system testing.
