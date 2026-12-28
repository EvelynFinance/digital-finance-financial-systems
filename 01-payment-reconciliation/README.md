# Payment Reconciliation & Exception Management

## Project Overview

This project demonstrates how payment reconciliation rules and financial controls can help identify transaction discrepancies and support exception investigation.

Using simulated internal payment and external clearing records, I developed an Excel reconciliation prototype that identifies missing transactions, amount mismatches, and potential duplicate records.

### Key Results

- Reviewed 11 unique transaction IDs during reconciliation.
- Identified 7 matched transactions and 4 exceptions.
- Calculated a net reconciliation difference of $230 and a gross absolute difference of $1,830.
- Documented and passed 9 manual test cases.
- Developed an exception log to track investigation findings, corrective actions, ownership, and resolution status.

**Tools:** Microsoft Excel

**Status:** Excel prototype completed — December 2026

**Data:** Simulated transaction records

## Background

During my years in banking operations, reconciliation was an important part of my daily work. When transaction records did not match, I needed to investigate the differences, identify the cause, and take appropriate action.

As I began learning more about modern payment systems, I became interested in how technology could reduce manual reconciliation work while maintaining effective financial controls.

I started this project to explore that question and connect my banking experience with the technical skills I'm developing.

## Industry Research and Project Motivation

Before starting this project, I researched reported payment processing incidents and common reconciliation problems in the financial services industry.

One issue that caught my attention was duplicate clearing records. A duplicate record does not necessarily mean that a payment was processed twice. Further investigation is needed to determine what actually happened.

This led me to consider several questions:

- How can a system identify payment discrepancies efficiently?
- How can operations teams distinguish duplicate records from actual duplicate payments?
- How can missing records and incorrect payment amounts be detected?
- How can exceptions be tracked without losing investigation history?

Since I did not have access to the original transaction-level data, I created a simulated dataset based on common payment reconciliation problems.

The purpose is not to reproduce a specific company's incident, but to explore how reconciliation rules and financial controls can help address similar operational challenges.

## Project Objective

My goal is to build a repeatable reconciliation process that identifies payment discrepancies, supports exception investigation, and improves financial controls.

I also want to understand how different technologies can reduce manual work and improve the reconciliation process.

## Business Scenario and Data Design

The scenario involves a financial institution comparing its internal payment records with records received from an external clearing provider.

I designed the dataset with both normal transactions and exceptions to test different reconciliation rules.

The dataset contains:

- 10 internal payment records
- 11 external clearing records
- 11 unique transaction IDs
- 7 matched transactions
- 4 exception scenarios

### Exception Scenarios

| Transaction ID | Scenario | Control Objective |
|----------------|----------|-------------------|
| TX002 | Amount Mismatch | Identify differences between internal and external payment amounts |
| TX003 | Missing Clearing | Identify internal payments without corresponding clearing records |
| TX004 | Potential Duplicate | Identify multiple clearing records associated with the same transaction |
| TX011 | Missing Internal | Identify external clearing records without corresponding internal payment records |

The seven matched transactions provide a baseline for testing normal reconciliation results.

All transaction data is simulated. Investigation findings and corrective actions are hypothetical. No actual customer or confidential banking data is included.

I plan to use the same baseline dataset in Excel, SQL, and Python so I can compare how each tool handles the same reconciliation problems.

## Version 1 — Excel Reconciliation Prototype

**Status: Completed — December 2026**

[Download the Excel Workbook (.xlsx)](./Payment_Reconciliation_V1_Excel.xlsx?raw=true)

<!-- Retain the original Excel workbook download link here. -->

Open the workbook in Microsoft Excel to explore the formulas, reconciliation results, exception log, financial controls, and test cases.

### Business Requirements

- Compare internal payment records with external clearing records.
- Identify missing records, amount discrepancies, and potential duplicates.
- Record exceptions and document investigation findings.
- Track exception ownership and resolution status.
- Provide financial and operational control metrics.
- Test reconciliation rules and document system limitations.

### Process Workflow

1. Prepare internal payment and external clearing data.
2. Match records using transaction IDs.
3. Compare payment amounts and clearing record counts.
4. Identify and classify discrepancies.
5. Record exceptions and investigate potential causes.
6. Document corrective actions and assign responsibility.
7. Track exception resolution status.
8. Review financial control metrics.

### Workbook Structure

| Worksheet | Purpose |
|-----------|---------|
| 01_Internal_Payments | Internal payment records |
| 02_External_Clearing | External clearing records |
| 03_Reconciliation | Transaction matching and discrepancy identification |
| 04_Exception_Log | Exception investigation and resolution tracking |
| 05_Control_Summary | Financial and operational control metrics |
| 06_Test_Cases | Functional and regression testing documentation |
| 07_System_Limitations | Current limitations and future improvements |

## Technical Implementation

I used the following Excel functions and features to build the prototype:

| Function or Feature | Purpose |
|---------------------|---------|
| SUM and SUMIF | Calculate payment totals and transaction-level amounts |
| COUNTIF and COUNTA | Count records, identify potential duplicates, and calculate control metrics |
| IF and AND | Apply reconciliation rules |
| XLOOKUP and FILTER | Extract initial exception records during development |
| SUMPRODUCT and ABS | Calculate the gross absolute difference |
| Data Validation | Standardize exception status options |
| Conditional Formatting | Highlight reconciliation results and exception statuses |
| Paste Special — Values | Preserve exception records and investigation history |

The reconciliation calculations and financial control metrics update automatically when existing source amounts change.

The exception records are maintained separately to preserve investigation history.

## Reconciliation Results

| Metric | Result |
|--------|--------|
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
| Outstanding exceptions | 4 |
| Resolved exceptions | 0 |

One important observation is that the net difference alone does not show the full extent of the discrepancies.

Although the net difference is only $230, the gross absolute difference is $1,830 because positive and negative transaction differences offset each other.

This is why I included both metrics in the Control Summary.

## Visual Demonstration

The following screenshots show the reconciliation results, exception tracking, and financial control metrics using the simulated dataset.

### Reconciliation Results

The reconciliation worksheet identifies seven matched transactions and four exceptions.

![Reconciliation Results](./screenshot/reconciliation_results.png)

### Exception Log

The Exception Log shows how I documented hypothetical root causes, proposed corrective actions, assigned owners, and tracked investigation status.

![Exception Log](./screenshot/exception_log.png)

### Control Summary

The Control Summary provides an overview of payment totals, reconciliation differences, match rate, and outstanding exceptions.

![Control Summary](./screenshot/control_summary.png)

## Exception Management

I created an Exception Log to track each discrepancy from identification through investigation and resolution.

The log includes:

- Exception ID and transaction ID
- Exception type
- Financial difference
- Identified date
- Root cause
- Corrective action
- Assigned owner
- Investigation status
- Resolution date

I established five standardized status options:

- Open
- In Progress
- Pending External Response
- Pending Verification
- Resolved

Each of the four exceptions has a hypothetical root cause and a proposed corrective action.

For example, when investigating a potential duplicate clearing record, I would first verify whether the actual settlement occurred once or twice before requesting a correction.

For a missing internal record, I would work with the payment operations and financial systems teams to investigate the cause and restore the record through an approved process.

These examples reflect the investigation and control principles I used in banking operations.

## Financial Controls

The prototype includes the following controls:

- Transaction-level amount comparison
- Potential duplicate clearing detection
- Missing record identification
- Standardized exception status options
- Stable exception records
- Net and gross discrepancy reporting
- Outstanding and resolved exception monitoring

During development, I learned that not every part of a financial process should update automatically.

Financial calculations need to reflect changes in source data, but investigation records need to remain associated with the correct transactions.

I therefore kept the reconciliation calculations formula-driven and converted the initial exception records into fixed-value snapshots.

This reduces the risk of transaction IDs shifting while investigation notes remain in their original rows.

## Testing and Defect Remediation

I documented and performed nine manual test cases.

| Test ID | Test Scenario | Result |
|---------|---------------|--------|
| TC001 | Matched Transaction Testing | Pass |
| TC002 | Amount Mismatch Testing | Pass |
| TC003 | Missing Clearing Testing | Pass |
| TC004 | Potential Duplicate Testing | Pass |
| TC005 | Missing Internal Testing | Pass |
| TC006 | Exception Status Update Testing | Pass |
| TC007 | Baseline Regression Testing | Pass |
| TC008 | Dynamic Calculation Testing | Pass |
| TC009 | Exception Workflow Regression Testing | Pass |

During testing and technical review, several issues were identified:

- Some financial totals contained fixed values instead of formulas.
- Dynamic exception records could create a data integrity risk.
- Data Validation and Conditional Formatting did not cover the intended range for future exception records.
- A redundant Conditional Formatting rule was identified.

I corrected these issues and performed regression testing to check that the existing functions continued to work as expected.

For the dynamic calculation test, I temporarily changed the internal payment amount for TX001 from $500 to $600. The reconciliation status changed from Matched to Amount Mismatch, and the Control Summary updated accordingly.

For the exception workflow test, I temporarily changed an exception status from In Progress to Resolved and verified that the outstanding and resolved exception counts updated correctly.

After testing, I restored the original payment amount and exception status.

All nine documented test cases passed.

## Current System Limitations

The current Excel prototype works with the defined dataset, but there are several areas that need improvement.

| Current Limitation | Future Improvement |
|--------------------|-------------------|
| Manual transaction ID entry | Automated transaction ID extraction |
| Fixed reconciliation and summary ranges | Dynamic data ranges |
| Manual exception log updates | Automated exception tracking |
| No currency validation | Currency matching controls |
| No internal duplicate detection | Internal duplicate detection |
| No mandatory resolution date | Exception closure validation |
| No independent settlement verification | Settlement data integration |

Another limitation is that changing an exception status to Resolved does not automatically correct the underlying financial discrepancy.

In an actual financial system, exception closure should require verification of the corrective action and appropriate supporting documentation.

This workbook is a learning prototype, not a production-ready financial system.

## Development Plan

| Version | Technology | Status |
|---------|------------|--------|
| V1 | Excel formulas | Completed |
| V1 Enhancement | Power Query | Planned |
| V2 | SQL | Planned |
| V3 | Python | Planned |

### V1 Enhancement — Power Query

My next step is to explore how Power Query can reduce manual data preparation and improve the reconciliation workflow.

- Automate data import and transformation.
- Improve transaction ID extraction and matching.
- Reduce manual processing.
- Develop a refreshable reconciliation workflow.

### V2 — SQL

I plan to use SQL to implement the same reconciliation rules in a structured database environment.

- Create internal payment and external clearing tables.
- Match transaction records using SQL queries.
- Identify missing records, amount discrepancies, and potential duplicates.
- Generate financial control metrics.

### V3 — Python

I plan to use Python to develop a more automated reconciliation engine.

- Implement reusable reconciliation rules.
- Automate exception identification and reporting.
- Improve data validation and exception tracking.
- Expand testing and financial controls.

By using the same baseline dataset, I will be able to compare the results and understand the advantages and limitations of each approach.

## Professional Learning

This project helped me connect my banking operations experience with financial systems development.

One of the most valuable lessons was understanding the difference between automating calculations and preserving financial records.

A process can be automated, but it still needs appropriate controls to maintain data integrity.

I also gained practical experience in translating business requirements into reconciliation rules, identifying technical issues, documenting test results, and improving the prototype after testing.

Through future versions of this project, I hope to develop a better understanding of how technology can improve payment operations, reduce manual work, and strengthen financial controls.

My long-term goal is to combine my operational experience with technical skills to support business process improvement, financial automation, and financial systems transformation.

## Related Work

[Back to Financial & Business Operations Portfolio](../)
