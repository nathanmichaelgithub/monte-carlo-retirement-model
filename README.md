# Retirement Monte Carlo Simulation (John Opal case study)

A Monte Carlo model of a client's retirement outcome. It runs alongside a deterministic Excel model and turns its single-point answer into a range of outcomes. All figures are in today's money (real terms).

The script reads every input from the **Assumptions** tab of the Excel workbook. That way the spreadsheet and the simulation always use the same numbers.

## What it does

- **Market returns:** simulates monthly returns for global equities and global bonds. The returns are drawn from a correlated lognormal distribution using the volatility and correlation set on the Assumptions tab.
- **Accumulation:** grows each pot with its own asset mix (SIPP 60/40, ISA 80/20) until retirement. Each pot is rebalanced monthly, fees are taken monthly and contributions are paid at the end of each month.
- **Drawdown:** from retirement, the pots are treated as one portfolio. Income is withdrawn yearly, and the State Pension (if switched on) reduces what has to be taken from the pots.
- **Sustainable income:** for every path, it solves for the level income that would run the pots down to exactly £0 at age 100. The spread of those incomes gives the probability that any chosen income lasts to 100.
- **Model check:** the Assumptions-tab returns are treated as *expected* returns, so the average across all paths should match the Excel answer. The median comes out lower because of volatility drag, and the report explains why.

## Results

**Range of outcomes when taking the Excel income from 65 (with State Pension from 68)**

![Fan chart of remaining pot by age](mc_fan_chart.png)

The median path (dark blue) runs out before 90, while the Excel average-return path (orange) lasts to 100. This is volatility drag: the average is pulled up by a few very good paths, so the typical outcome sits below it.

**Chance each income level lasts to age 100**

![Probability of income lasting to 100](mc_success_curve.png)

Retiring at 67 instead of 65, and counting the State Pension, both move the curve to the right. The dotted lines mark the Pensions UK *Moderate* and *Comfortable* retirement standards.

## Files

| File | Purpose |
|------|---------|
| `monte_carlo.py` | Core engine: loads inputs, simulates paths, solves sustainable income, closed-form Excel check |
| `run_mc_report.py` | Runs the scenarios, produces charts and writes a **Monte Carlo** sheet back into the workbook |
| `requirements.txt` | Python dependencies |

## Scenarios in the report

- A) Retire at 65, savings only
- B) Retire at 65, with State Pension from 68
- Retire at 67, with State Pension

## Outputs

- `mc_fan_chart.png`: 10th–90th percentile fan of the remaining pot, set against the Excel average-return path
- `mc_success_curve.png`: chance that each income level lasts to age 100, with the Pensions UK *Moderate* and *Comfortable* benchmarks marked
- A **Monte Carlo** sheet in the workbook containing:
  - pot values at retirement
  - sustainable income by percentile
  - the income the client could plan on at 50%, 75% and 90% confidence
  - model checks

## Usage

```bash
pip install -r requirements.txt

# Quick summary in the terminal (optional retirement age)
python monte_carlo.py John_Opal_Retirement_Model.xlsx 65

# Full report: charts + Monte Carlo sheet written into the workbook
python run_mc_report.py John_Opal_Retirement_Model.xlsx
```

The workbook (`John_Opal_Retirement_Model.xlsx`) isn't included in this repository. To run the scripts, place it in the same folder. Its Assumptions tab must contain:

- the retirement age and end age
- equity and bond returns
- fees
- the State Pension settings
- pot balances, contributions and equity weights
- equity and bond volatility and their correlation
- the number of simulations and the random seed

## Tech

Python · NumPy · openpyxl · Matplotlib
