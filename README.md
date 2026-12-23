# Financial-Model-Builder
Excel VBA add-in that imports company financials from PDF, Excel or SQL and builds a five-year forecast, DCF valuation and scenario analysis.
# Financial Model Builder

An Excel VBA add-in that turns reported company financials into a linked five-year forecast and DCF valuation.

## Features
- Imports financials from PDF, Excel or a SQL database, or by manual entry
- Links the income statement, balance sheet and cash flow
- Forecasts revenue by segment, working capital, fixed assets, debt and equity
- Values the company by DCF, with an exit-multiple cross-check
- Compares Base, Bull and Bear scenarios
- Tests value per share across a WACC and terminal growth grid
- Runs 23 automated integrity checks
- Includes a summary page, 8 live charts and a memo template

## Example: Orient Electric Limited
Based on reported figures for FY2023 to FY2025, with forecasts for FY2026E to FY2030E.

| Output | Bear | Base | Bull |
|---|---|---|---|
| FY2030E revenue (Rs crore) | 4,078 | 4,911 | 5,620 |
| FY2030E EBIT margin | 4.2% | 5.7% | 6.7% |
| DCF value per share (Rs) | 27.54 | 65.05 | 85.53 |

Key assumptions: WACC 13.36%, terminal growth 5%. The reference share price is Rs 175.98 (Dec 11, 2026).

The exit-multiple method (18x EV/EBITDA) gives Rs 197.54 per share in the Base case. The gap shows how sensitive the valuation is to the terminal value method.

## Files
| File | Purpose |
|---|---|
| `FinancialModelBuilder.xlam` | The add-in |
| `FinancialModelBuilder.bas` | VBA source code |
| `ThisWorkbook_code.txt` | Workbook code for building the add-in |
| `FinancialModelBuilder_v2_setup.xlsx` | Setup file and template |
| `Orient_Electric_Model.xlsx` | Completed example |

## Installation
Requires Windows desktop Excel 2016 or later.

1. Download `FinancialModelBuilder.xlam`.
2. Right-click the file > Properties > tick **Unblock**, if shown.
3. In Excel, go to File > Options > Add-ins > Excel Add-ins > Go > Browse, then select the file.
4. Restart Excel and open **Add-ins > Financial Model**.

## How to use
1. Create a new model from the template and clear the example figures.
2. Enter the company details on the Input tab.
3. Import the financials and review every row.
4. Apply names, then review the suggested drivers and assumptions.
5. Run the checks and view the Summary and Charts tabs.

## Limitations
- Scanned PDFs need OCR before import.
- Operating cash flow and capex are derived when no cash flow statement is supplied.
- FY2023 segment revenue in the example is an estimate.
- Forecast and valuation inputs are analyst assumptions.

## Disclaimer
For educational purposes only. Not investment advice.

## Author
**GD Sarath**
[LinkedIn](https://www.linkedin.com/in/gd-sarath) | [GitHub](https://github.com/gdsarath)
