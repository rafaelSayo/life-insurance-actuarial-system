# Automated Life Insurance Pricing and Valuation System

An Excel-based actuarial system developed using **Microsoft Excel 2021 and VBA** to automate the pricing and reserve valuation of a 10-year term life insurance product.

## Project Overview

This project demonstrates the application of actuarial mathematics in life insurance pricing and valuation. It calculates the net single premium, annual net premium, projected cash flows, and prospective policy reserves using a mortality basis and an assumed annual effective interest rate.

The workbook also includes automated reporting, PDF export, and sensitivity analysis to examine how changes in financial assumptions affect the results.

## Key Features

- **Automated premium calculation** – Calculates the net single premium and annual net premium using the equivalence principle.
- **Cash flow projection** – Projects expected premium income and death benefit payments throughout the policy term.
- **Prospective reserve valuation** – Calculates policy reserves at different policy durations.
- **Sensitivity analysis** – Examines the effect of changes in interest rates and sum insured on premiums and reserves.
- **Automated validation** – Checks whether the present values of expected premiums and death benefits are consistent with the equivalence principle.
- **PDF report generation** – Exports the actuarial report directly from the workbook.
- **Dashboard** – Presents key policy information, actuarial results, and visualizations.

## Product Specifications

| Parameter | Assumption |
|---|---|
| Insurance product | 10-year term life insurance |
| Premium frequency | Annual |
| Premium payment timing | Beginning of each year, while alive |
| Death benefit | Paid at the end of the year of death |
| Valuation method | Prospective reserve method |
| Pricing principle | Equivalence principle |
| Interest rate | 5% annual effective |
| Sum insured | ₱1,000,000 |
| Entry age | 30 |
| Expenses | Excluded |

## Actuarial Methodology

### 1. Net Premium Calculation

The annual net premium is calculated using the equivalence principle:

\[
P=\frac{\operatorname{EPV}(\text{Future Benefits})}
{\operatorname{EPV}(\text{Premium Annuity})}
\]

The expected present value of death benefits is calculated using the probability of surviving to each policy year and subsequently dying during that year.

Premiums are assumed to be payable annually in advance while the policyholder is alive.

### 2. Cash Flow Projection

The system projects expected premium income and death benefit payments for each policy year.

Expected premium income:

\[
P\cdot {}_kp_x
\]

Expected death claims:

\[
S\cdot {}_kp_x\cdot q_{x+k}
\]

where \(P\) is the annual net premium, \(S\) is the sum insured, and the mortality probabilities are based on the configured mortality table.

### 3. Prospective Reserve Valuation

The prospective reserve is calculated as:

\[
{}_tV=
\operatorname{EPV}(\text{Future Benefits})
-
\operatorname{EPV}(\text{Future Premiums})
\]

The valuation convention used in this workbook measures reserves immediately before the premium due at the beginning of each policy year.

### 4. Sensitivity Analysis

The VBA module automatically recalculates the model under different assumptions for:

- Annual effective interest rates.
- Sum insured amounts.

The resulting annual net premiums and maximum policy reserves are recorded for comparison.

## Workbook Structure

| Worksheet | Description |
|---|---|
| Dashboard | Displays key actuarial results and charts. |
| Policy Input | Contains the policyholder and product assumptions. |
| Mortality Table | Stores the mortality assumptions and calculated probabilities. |
| Premium Calculation | Calculates the net single and annual net premiums. |
| Cashflow Projection | Projects expected premiums and death benefit payments. |
| Reserve Valuation | Calculates prospective policy reserves. |
| Reports | Summarizes the actuarial results and validation checks. |
| Sensitivity Analysis | Presents results under alternative financial assumptions. |

## Technologies Used

- Microsoft Excel 2021
- Visual Basic for Applications (VBA)
- Excel formulas and functions
- Actuarial mathematics
- Data visualization

## How to Use

1. Open `Life_Insurance_Actuarial_System.xlsm` in Microsoft Excel.
2. Enable macros when prompted.
3. Navigate to the **Policy Input** worksheet.
4. Enter the policy assumptions.
5. Run the `CalculateSystem` macro to perform the actuarial calculations.
6. Review the results in the Dashboard, Premium Calculation, Cashflow Projection, and Reserve Valuation worksheets.
7. Run `RunSensitivityAnalysis` to evaluate changes in interest rates and sum insured.
8. Use the PDF export macro to generate the actuarial report.

**Note:** The current workbook is designed for a 10-year term insurance product. Its calculation schedules are built around this policy term.

## Model Limitations

- The model calculates net premiums and does not include acquisition expenses, maintenance expenses, commissions, taxes, or profit margins.
- Mortality and interest assumptions are deterministic.
- The model considers a single-life term insurance contract.
- The current version supports a fixed 10-year policy term.
- The mortality basis and its parameterization must be checked against the intended published mortality source before being identified as an official standard table.

## Project Objective

The objective of this project is to demonstrate how actuarial concepts can be translated into a functional Excel-based system. It combines life insurance mathematics, spreadsheet modeling, automation, and sensitivity analysis in a single workbook.

---

**Developed as an actuarial modeling and automation portfolio project.**
