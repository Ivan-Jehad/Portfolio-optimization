# Portfolio Optimizer

A Python tool that constructs the efficient frontier for any stock portfolio, identifies the maximum Sharpe ratio allocation, and exports a full analysis report to Excel.

## What It Does

- Fetches historical price data for any list of stocks via Yahoo Finance
- Runs 10,000 Monte Carlo simulations to map the full space of possible portfolios
- Solves for the optimal portfolio by maximizing the Sharpe ratio using convex optimization
- Calculates the efficient frontier, the mathematically optimal risk/return curve
- Exports everything to a formatted Excel report with a scatter chart and auto-opens it

## Output

The Excel report includes:

- Asset statistics (annualized return and volatility per ticker)
- Optimal portfolio weights and metrics (return, volatility, Sharpe ratio)
- Efficient frontier data table
- Monte Carlo simulation sample
- Scatter chart with grey dots (random portfolios), red line (efficient frontier), and gold star (optimal portfolio)

## Getting Started

### Prerequisites

```bash
pip install pandas numpy scipy yfinance openpyxl
```

### Run

```bash
python portfolio_optimizer.py
```

You will be prompted to input tickers one of three ways:

1. Manual: type comma-separated tickers (e.g. `AAPL,MSFT,GOOG`)
2. Excel file: point to a `.xlsx` file with tickers in column A
3. Default: uses `AAPL, MSFT, GOOG, AMZN, TSLA, NVDA`

## How It Works

### 1. Data Collection
Downloads 3 years of adjusted close prices using `yfinance`, forward-fills minor gaps, and drops tickers with insufficient data.

### 2. Monte Carlo Simulation
Generates 10,000 random weight combinations and computes each portfolio's annualized return, volatility, and Sharpe ratio.

### 3. Efficient Frontier
Uses `scipy.optimize.minimize` with equality constraints to find the minimum-variance portfolio at each target return level, tracing the optimal curve.

### 4. Optimal Portfolio
Maximizes the Sharpe ratio using SLSQP optimization:

```
Sharpe Ratio = (Portfolio Return - Risk-Free Rate) / Portfolio Volatility
```

Default risk-free rate: 2% (configurable in `RISK_FREE_RATE`)

## Configuration

```python
RISK_FREE_RATE = 0.02           # Annualized risk-free rate
MONTE_CARLO_SIMULATIONS = 10000 # Number of random portfolios
LOOKBACK_YEARS = 3              # Historical data window
```

## Example Output

```
OPTIMAL PORTFOLIO FOUND:
   Ticker        Weight
   ---------- ----------
   AAPL         32.14%
   MSFT         41.87%
   NVDA         26.01%

   Expected Return:     28.43%
   Expected Volatility: 19.76%
   Sharpe Ratio:        1.336
```

## Limitations

- Uses historical returns as a proxy for expected future returns
- Long-only constraint (no short selling)
- Does not account for transaction costs or taxes
- Yahoo Finance data quality may vary for less liquid tickers
