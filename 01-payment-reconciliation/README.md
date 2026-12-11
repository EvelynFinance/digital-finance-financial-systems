# Payment Reconciliation & Exception Management

## Background

In banking operations, reconciliation was an important part of my daily work. When transaction records did not match, we needed to investigate the differences, identify the cause, and take appropriate action.

For this project, I wanted to explore similar challenges in modern payment operations while applying my banking experience to financial systems development and automation.

## Industry Research and Project Motivation

Before developing this project, I explored reported payment processing incidents and common reconciliation challenges in the financial services industry.

One area of interest was duplicate clearing records, which raised several operational questions:

- How can financial institutions identify payment discrepancies efficiently?
- How can operations teams distinguish duplicate clearing records from actual duplicate payments?
- How can missing records and incorrect payment amounts be detected?
- How can exception investigation and resolution be managed effectively?

Since original transaction-level data was not available to me, I created a simulated dataset to explore these challenges in a controlled environment.

Rather than reproducing a specific company's incident, this project focuses on developing practical reconciliation rules and financial controls that can be applied to similar payment operations scenarios.

## Project Objective

My goal is to develop a repeatable reconciliation process that helps identify payment discrepancies, supports exception investigation, and improves financial controls.

The project also allows me to explore how different technologies can improve traditional financial operations and reduce manual processing.

## Business Scenario and Data Design

The simulated business scenario involves a financial institution reconciling its internal payment records against records received from an external clearing provider.

The dataset contains:

- 10 internal payment records
- 11 external clearing records
- 11 unique transaction IDs
- 7 matched transactions
- 4 intentionally introduced exception scenarios

### Exception Scenarios

| Transaction ID | Scenario | Control Objective |
|---|---|---|
| TX002 | Amount Mismatch | Identify differences between internal and external payment amounts |
| TX003 | Missing Clearing | Identify internal payments without corresponding clearing records |
| TX004 | Potential Duplicate | Identify multiple clearing records associated with the same transaction |
| TX011 | Missing Internal | Identify external clearing records without corresponding internal payment records |

The remaining seven transactions represent normal matched records and serve as a baseline for testing.

All transaction records, investigation findings, and corrective actions are simulated. No actual customer or confidential banking data is included.

The same business scenario and baseline dataset will be used across Excel, SQL, and Python versions to support consistent testing and comparison of different technical approaches.

## Version 1 — Excel Reconciliation Prototype

**Status:** Completed — December 2026

[Download the Excel Workbook](./Payment_Reconciliation_V1_Excel.xlsx)

### Business Requirements

- Compare internal payment records with external clearing records.
- Identify missing records, amount discrepancies, and potential duplicates.
- Record exceptions and support investigation and corrective actions.
- Track exception ownership and resolution status.
- Provide financial and operational control metrics.
- Test reconciliation logic and document system limitations.

### Process Workflow

1. Prepare internal payment and external clearing data.
2. Match records using transaction IDs.
3. Compare payment amounts and clearing record counts.
4. Identify and classify discrepancies.
5. Record exceptions and document investigation findings.
6. Assign responsibility and track resolution status.
7. Review financial control metrics.
8. Test system functionality and correct identified issues.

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

The Excel prototype was developed using the following functions and features:

- SUMIF and COUNTIF
- IF and AND logical functions
- XLOOKUP and FILTER for initial exception extraction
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
| Outstanding exceptions | 4 |
| Resolved exceptions | 0 |

The net reconciliation difference represents the difference between total internal payments and total external clearing amounts.

The gross absolute difference represents the combined absolute value of individual transaction discrepancies. Monitoring both metrics helps identify discrepancies that may otherwise offset each other in the net total.

### Exception Management

The Exception Log records the following information:

- Exception ID and transaction ID
- Exception type
- Financial difference
- Identified date
- Root cause
- Corrective action
- Assigned owner
- Investigation status
- Resolution date

The workflow includes five standardized status options:

- Open
- In Progress
- Pending External Response
- Pending Verification
- Resolved

The investigation findings and corrective actions are hypothetical examples designed to demonstrate how payment operations teams may investigate and manage different types of exceptions.

A potential duplicate clearing record does not necessarily indicate that funds were transferred twice. Additional investigation and settlement verification would be required to determine the actual financial impact.

### Financial Controls

The prototype incorporates the following controls:

- Transaction-level amount comparison
- Potential duplicate clearing detection
- Missing record identification
- Standardized exception status options
- Stable exception records to preserve investigation history
- Net and gross discrepancy reporting
- Outstanding and resolved exception monitoring

During development, I distinguished between information that should update automatically and information that should remain stable for investigation and historical recordkeeping.

Financial calculations remain formula-driven, while exception records are preserved as fixed-value snapshots to reduce the risk of investigation notes becoming associated with incorrect transactions.

### Testing and Defect Remediation

Nine test cases were documented and passed during manual testing.

| Test ID | Test Scenario | Result |
|---|---|---|
| TC001 | Matched Transaction Testing | Pass |
| TC002 | Amount Mismatch Testing | Pass |
| TC003 | Missing Clearing Testing | Pass |
| TC004 | Potential Duplicate Testing | Pass |
| TC005 | Missing Internal Testing | Pass |
| TC006 | Exception Status Update Testing | Pass |
| TC007 | Baseline Regression Testing | Pass |
| TC008 | Dynamic Calculation Testing | Pass |
| TC009 | Exception Workflow Regression Testing | Pass |

During the technical review, several issues were identified and corrected:

- Hardcoded financial totals were replaced with dynamic formulas.
- Dynamic exception records were converted into fixed-value snapshots to preserve data integrity.
- Data Validation and Conditional Formatting coverage was extended.
- A redundant Conditional Formatting rule was removed.

Regression testing was performed after these corrections to verify that existing functions continued to work as expected.

Temporary changes to payment amounts and exception statuses were restored after testing.

### Current System Limitations

| Current Limitation | Future Improvement |
|---|---|
| Manual transaction ID entry | Automated transaction ID extraction |
| Fixed reconciliation and summary ranges | Dynamic data ranges |
| Manual exception log updates | Automated exception tracking |
| No currency validation | Currency matching controls |
| No internal duplicate detection | Internal duplicate detection |
| No mandatory resolution date | Exception closure validation |
| No independent settlement verification | Settlement data integration |

The current prototype can identify discrepancies and track exception management activities. However, changing an exception status does not automatically correct the underlying financial discrepancy.

This workbook is a learning prototype, not a production-ready financial system.

## Development Plan

| Version | Technology | Status |
|---|---|---|
| V1 | Excel formulas | Completed |
| V1 Enhancement | Excel Power Query | Planned |
| V2 | SQL | Planned |
| V3 | Python | Planned |

### V1 Enhancement — Power Query

- Automate data import and transformation.
- Improve transaction matching and data preparation.
- Reduce manual processing.
- Explore refreshable reconciliation workflows.

### V2 — SQL

- Develop structured transaction tables.
- Implement reconciliation logic using SQL queries.
- Identify missing records, amount discrepancies, and potential duplicates.
- Generate financial control metrics.

### V3 — Python

- Develop a more automated reconciliation engine.
- Implement reusable reconciliation rules.
- Automate exception identification and reporting.
- Expand testing and financial controls.

Each version will build on the same business scenario and baseline dataset, allowing me to evaluate different technical approaches while maintaining consistent business requirements.

## Professional Learning

Through this project, I am applying my banking and financial operations experience to financial systems development.

The project helps me strengthen my understanding of:

- Payment operations and reconciliation
- Business requirements analysis
- Financial process mapping
- Exception management
- Financial controls and data integrity
- Financial automation
- Functional and regression testing
- Technical documentation

My long-term goal is to combine my banking operations experience with modern financial technology to support financial systems transformation, process improvement, and payment modernization.
