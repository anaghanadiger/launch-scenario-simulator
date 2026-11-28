# Launch Scenario Simulator (Excel + VBA)

A financial decision-support tool that answers one business question:

**Should a pharmaceutical company launch Drug X for Condition Y in India, and does the proposed price make the launch commercially viable?**

> **Disclaimer:** Drug X and Condition Y are hypothetical. All inputs are illustrative assumptions, not actual market data or a commercial forecast. The objective is to demonstrate financial modelling and business decision logic.

## Project Overview

This project evaluates the five-year commercial feasibility of a hypothetical pharmaceutical product using Excel financial modelling and VBA automation.

It runs three scenarios (Low, Base and High), calculates financial outcomes, evaluates pricing sensitivity and generates an automated launch recommendation.

## What It Does

- Runs three scenarios through a patient funnel: addressable patients → diagnosed patients → treated patients → peak market share.
- Applies a five-year uptake ramp to estimate annual patients on therapy.
- Calculates five-year revenue, contribution and net value after launch investment.
- Combines scenario outcomes using probability weights to calculate expected net value.
- Returns a rule-based recommendation: **GO, GO WITH CAUTION or NO-GO**.
- Validates input assumptions before running the simulation.
- Automates scenario calculations and exports the Summary sheet as a PDF.

## Decision Rule

| Decision | Criteria |
|---|---|
| GO | Expected net value > 0 AND Base-case net value > 0 |
| GO WITH CAUTION | Expected net value > 0 BUT Base-case net value ≤ 0 |
| NO-GO | Expected net value ≤ 0 |

## Results (Illustrative Assumptions)

The following results are based on an annual net price of ₹120,000 per patient.

| Scenario | Peak patients on therapy | 5-year revenue (₹ million) | 5-year contribution (₹ million) | Net value (₹ million) |
|---|---:|---:|---:|---:|
| Low | 1,200 | 504 | 201.6 | -398.4 |
| Base | 6,000 | 2,520 | 1,008 | 408 |
| High | 18,000 | 7,560 | 3,024 | 2,424 |

### Key Financial Outcomes

- **Expected net value:** ₹710.4 million
- **Base-case net value:** ₹408 million
- **Initial launch investment:** ₹600 million
- **Scenario weights:** Low 25%, Base 50%, High 25%
- **Model recommendation:** GO
- **Base-case break-even annual net price:** Approximately ₹71,429 per patient per year.

### Pricing Sensitivity Analysis

The simulator was tested at three annual net prices to evaluate how pricing changes affect the launch decision.

| Annual net price | Expected net value (₹ million) | Base-case net value (₹ million) | Decision |
|---|---:|---:|---|
| ₹120,000 | 710.4 | 408 | GO |
| ₹60,000 | 55.2 | -96 | GO WITH CAUTION |
| ₹40,000 | -163.2 | -264 | NO-GO |

**Key insight:** A positive probability-weighted expected value does not necessarily mean the Base scenario is profitable. The model distinguishes between overall expected value and Base-case financial viability.

## How to Use

1. Download `Drug_X_Launch_Simulator.xlsm`.
2. Open it in desktop Microsoft Excel and enable macros for this trusted workbook.
3. Navigate to the `Inputs` sheet and edit the assumptions.
4. Open the `Summary` sheet.
5. Click **RUN SCENARIOS** to calculate Low, Base and High outcomes.
6. Review the financial results and automated launch recommendation.
7. Click **EXPORT PDF** to generate the decision summary.

## Project Structure

```text
pharma-launch-scenario-simulator/
│
├── README.md
│
├── Excel_Model/
│   └── Drug_X_Launch_Simulator.xlsm
│
├── Reports/
│   └── Drug_X_Launch_Summary.pdf
│
└── Screenshots/
    ├── 01_GO.png
    ├── 02_Input_Assumptions.png
    ├── 03_VBA_Automation.png
    ├── 05_Model.png
    ├── 06_Go_With_Caution.png
    └── 07_No_Go.png
```

## How It Works

### 1. Inputs Sheet
- Defines Low, Base and High assumptions.
- Includes addressable patients, diagnosis rate, treatment rate, market share, annual net price, contribution margin and launch investment.
- Includes scenario weights and a five-year uptake ramp.
- Provides a rationale for each illustrative assumption.

![Input Assumptions](Screenshots/Inputs.png)

### 2. Model Sheet
- Uses an INDEX formula to retrieve assumptions based on the selected scenario.
- Calculates peak patients on therapy.
- Projects annual patients, revenue and contribution over five years.
- Calculates total revenue, contribution and net value after launch investment.

![Model](Screenshots/Model.png)

### 3. Summary Sheet
- Compares all three scenarios.
- Calculates probability-weighted expected net value using SUMPRODUCT.
- Evaluates Base-case net value.
- Applies the automated decision rule.
- Displays a scenario comparison chart and management summary.

![Executive Summary](Screenshots/GO.png)

### 4. VBA Automation

The project includes three main VBA procedures:

| Procedure | Function |
|---|---|
| `RunScenarios` | Automatically switches between Low, Base and High scenarios and records results. |
| `InputsAreValid` | Validates numerical inputs, percentage assumptions, scenario weights and uptake rates. |
| `ExportSummaryPDF` | Exports the Summary sheet as a PDF report. |

![VBA Automation](Screenshots/VBA.png)

## Limitations

- All assumptions are illustrative and are not sourced from actual epidemiological or pharmaceutical market datasets.
- Drug X and Condition Y are hypothetical.
- The model does not account for taxes, discounted cash flows, competitor entry, patent expiry, generics or market access delays.
- Contribution margin and annual net price are held constant over the five-year period.
- The model uses a simplified contribution-based financial assessment rather than a complete investment appraisal.
- Macros require desktop Excel with VBA support.

## Future Improvements

- Incorporate sourced epidemiological and market data.
- Add a tornado chart for sensitivity analysis.
- Introduce NPV calculations using a discount rate.
- Model competitor entry and price erosion.
- Include additional scenarios for launch investment and market access delays.

## Skills Demonstrated

Excel Financial Modelling | VBA Automation | Scenario Analysis | Sensitivity Analysis | Patient Funnel Modelling | Revenue Forecasting | Business Decision Analysis | Data Validation

---

**Built by Anagha Nadiger**

www.linkedin.com/in/anagha-nadiger
