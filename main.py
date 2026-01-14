import pandas as pd
import numpy as np
import yfinance as yf
from scipy.optimize import minimize
import openpyxl
from openpyxl import Workbook
from openpyxl.chart import ScatterChart, Reference, Series
from datetime import datetime, timedelta
import warnings
import sys
import os
import subprocess
import webbrowser

warnings.filterwarnings('ignore')

# ==================== CONFIGURATION ====================
EXCEL_FILE_NAME = "Portfolio_Optimizer.xlsx"
RISK_FREE_RATE = 0.02  # 2% annual
MONTE_CARLO_SIMULATIONS = 10000
LOOKBACK_YEARS = 3


def get_tickers_from_user():
    """Get tickers from user input or Excel file"""
    print("\n" + "=" * 50)
    print("PORTFOLIO OPTIMIZER - TICKER INPUT")
    print("=" * 50)
    print("\nHow would you like to input tickers?")
    print("1. Type tickers manually (separated by commas)")
    print("2. Read from Excel file")
    print("3. Use default example tickers")

    choice = input("\nEnter choice (1, 2, or 3): ").strip()

    if choice == "1":
        ticker_input = input("\nEnter stock tickers (comma-separated, e.g., AAPL,MSFT,GOOG): ").strip()
        tickers = [ticker.strip().upper() for ticker in ticker_input.split(",") if ticker.strip()]

        if not tickers:
            print("⚠️ No valid tickers entered. Using default example.")
            return ["AAPL", "MSFT", "GOOG"]

        print(f"\n✅ You entered {len(tickers)} tickers: {', '.join(tickers)}")
        return tickers

    elif choice == "2":
        excel_path = input("\nEnter Excel file path (or press Enter for default 'tickers.xlsx'): ").strip()

        if not excel_path:
            excel_path = "tickers.xlsx"

        try:
            if not os.path.exists(excel_path):
                print(f"⚠️ File '{excel_path}' not found.")
                print("Creating a template Excel file with example tickers...")

                template_wb = Workbook()
                template_ws = template_wb.active
                template_ws.title = "Tickers"
                template_ws['A1'] = "TICKER_LIST"
                template_ws['A2'] = "AAPL"
                template_ws['A3'] = "MSFT"
                template_ws['A4'] = "GOOG"

                template_wb.save(excel_path)
                print(f"✅ Template created: '{excel_path}'")
                print("Please edit this file with your tickers and run the program again.")
                sys.exit(0)

            print(f"📖 Reading tickers from '{excel_path}'...")

            try:
                df = pd.read_excel(excel_path, header=None)
                tickers = df.iloc[:, 0].dropna().astype(str).str.strip().str.upper().tolist()
                tickers = [t for t in tickers if
                           t and not any(word in t.lower() for word in ['ticker', 'symbol', 'header'])]

                if not tickers:
                    raise ValueError("No valid tickers found")

            except Exception as e:
                print(f"⚠️ Error reading tickers: {e}")
                print("Trying alternative reading method...")

                df = pd.read_excel(excel_path)
                for col in df.columns:
                    if any(word in str(col).lower() for word in ['ticker', 'symbol', 'stock']):
                        tickers = df[col].dropna().astype(str).str.strip().str.upper().tolist()
                        break
                else:
                    tickers = df.iloc[:, 0].dropna().astype(str).str.strip().str.upper().tolist()

            if not tickers:
                print("❌ No valid tickers found in Excel file.")
                print("Using default example tickers instead.")
                return ["AAPL", "MSFT", "GOOG"]

            print(f"✅ Found {len(tickers)} tickers: {', '.join(tickers[:10])}" +
                  ("..." if len(tickers) > 10 else ""))
            return tickers

        except Exception as e:
            print(f"❌ Error reading Excel file: {e}")
            print("Using default example tickers instead.")
            return ["AAPL", "MSFT", "GOOG"]

    elif choice == "3":
        default_tickers = ["AAPL", "MSFT", "GOOG", "AMZN", "TSLA", "NVDA"]
        print(f"\n✅ Using default example tickers: {', '.join(default_tickers)}")
        return default_tickers

    else:
        print("⚠️ Invalid choice. Using default example tickers.")
        return ["AAPL", "MSFT", "GOOG"]


def fetch_stock_data(tickers):
    """Download historical adjusted close prices for given tickers"""
    print(f"\n📥 Downloading data for {len(tickers)} tickers...")
    print("This may take a moment for large portfolios...")

    end_date = datetime.now()
    start_date = end_date - timedelta(days=LOOKBACK_YEARS * 365)

    try:
        print(f"   Downloading from {start_date.date()} to {end_date.date()}...")
        data = yf.download(tickers, start=start_date, end=end_date, progress=False, group_by='ticker')

        if data.empty:
            print("❌ No data downloaded. Check your ticker symbols.")
            return None

        if len(tickers) > 1:
            print("   Processing multiple tickers data structure...")
            adj_close_data = {}

            for ticker in tickers:
                if ticker in data.columns.get_level_values(0):
                    try:
                        adj_close_data[ticker] = data[ticker]['Adj Close']
                    except:
                        try:
                            adj_close_data[ticker] = data[ticker].iloc[:, -2]
                        except:
                            print(f"   ⚠️ Could not extract 'Adj Close' for {ticker}, using 'Close'")
                            adj_close_data[ticker] = data[ticker]['Close']
                else:
                    print(f"   ⚠️ Ticker {ticker} not found in downloaded data")

            if not adj_close_data:
                print("❌ No valid data extracted for any ticker.")
                return None

            price_data = pd.DataFrame(adj_close_data)

        else:
            print("   Processing single ticker data structure...")
            ticker = tickers[0]

            if 'Adj Close' in data.columns:
                price_data = pd.DataFrame({ticker: data['Adj Close']})
            elif 'Close' in data.columns:
                print(f"   ⚠️ Using 'Close' price instead of 'Adj Close' for {ticker}")
                price_data = pd.DataFrame({ticker: data['Close']})
            else:
                print(f"❌ No price data found for {ticker}")
                return None

        price_data = price_data.dropna(how='all')

        if price_data.empty:
            print("❌ No data after cleaning.")
            return None

        missing_pct = price_data.isnull().sum().sum() / (price_data.shape[0] * price_data.shape[1]) * 100
        if missing_pct > 20:
            print(f"⚠️ High missing data: {missing_pct:.1f}%")

        price_data = price_data.ffill(limit=5)
        price_data = price_data.dropna()

        if price_data.shape[1] < 2:
            print(f"⚠️ Only {price_data.shape[1]} valid ticker(s). Need at least 2 for portfolio optimization.")
            if price_data.shape[1] == 1:
                print(f"   Only {price_data.columns[0]} has valid data.")

        print(f"✅ Successfully processed {price_data.shape[1]} out of {len(tickers)} tickers")
        print(
            f"📅 Date range: {price_data.index[0].strftime('%Y-%m-%d')} to {price_data.index[-1].strftime('%Y-%m-%d')}")
        print(f"📊 Data points: {price_data.shape[0]} days")

        return price_data

    except Exception as e:
        print(f"❌ Error downloading data: {e}")
        print("Trying alternative download method...")

        try:
            print("   Trying sequential download...")
            all_data = {}

            for ticker in tickers:
                try:
                    print(f"   Downloading {ticker}...", end=" ")
                    ticker_data = yf.download(ticker, start=start_date, end=end_date, progress=False)

                    if not ticker_data.empty and 'Adj Close' in ticker_data.columns:
                        all_data[ticker] = ticker_data['Adj Close']
                        print("✅")
                    elif not ticker_data.empty and 'Close' in ticker_data.columns:
                        all_data[ticker] = ticker_data['Close']
                        print("✅ (using Close)")
                    else:
                        print("❌")

                except Exception as ticker_error:
                    print(f"❌ Error: {ticker_error}")

            if len(all_data) < 2:
                print(f"❌ Only got {len(all_data)} valid ticker(s). Need at least 2.")
                return None

            price_data = pd.DataFrame(all_data)
            price_data = price_data.dropna()

            print(f"✅ Alternative method got {price_data.shape[1]} tickers")
            return price_data

        except Exception as alt_error:
            print(f"❌ Alternative method also failed: {alt_error}")
            return None


def calculate_statistics(price_data):
    """Calculate daily returns, mean returns, and covariance matrix"""
    print("\n📊 Calculating statistics...")

    daily_returns = price_data.pct_change().dropna()
    mean_returns = daily_returns.mean() * 252
    cov_matrix = daily_returns.cov() * 252

    return daily_returns, mean_returns, cov_matrix


def simulate_portfolios(mean_returns, cov_matrix, num_portfolios=MONTE_CARLO_SIMULATIONS):
    """Run Monte Carlo simulation to generate random portfolios"""
    print(f"\n🎲 Running {num_portfolios:,} portfolio simulations...")
    print("   (This shows the 'cloud' of all possible portfolios)")

    num_assets = len(mean_returns)
    results = np.zeros((num_portfolios, 3))
    weight_records = []

    for i in range(num_portfolios):
        # Generate random weights that sum to 1
        weights = np.random.random(num_assets)
        weights /= np.sum(weights)

        # Calculate portfolio statistics
        portfolio_return = np.dot(weights, mean_returns)
        portfolio_risk = np.sqrt(np.dot(weights.T, np.dot(cov_matrix, weights)))
        sharpe_ratio = (portfolio_return - RISK_FREE_RATE) / portfolio_risk if portfolio_risk > 0 else 0

        # Store results
        results[i] = [portfolio_return, portfolio_risk, sharpe_ratio]
        weight_records.append(weights)

        # Show progress for large simulations
        if num_portfolios > 10000 and i % 10000 == 0 and i > 0:
            print(f"   Completed {i:,} simulations...")

    print("   Monte Carlo simulation complete - showing possible portfolios")
    return results, weight_records


def find_optimal_portfolio(mean_returns, cov_matrix):
    """Find portfolio with maximum Sharpe ratio using optimization"""
    print("🔍 Finding optimal portfolio (max Sharpe ratio)...")

    num_assets = len(mean_returns)
    constraints = ({'type': 'eq', 'fun': lambda x: np.sum(x) - 1})
    bounds = tuple((0, 1) for _ in range(num_assets))
    init_guess = num_assets * [1. / num_assets]

    def negative_sharpe(weights):
        portfolio_return = np.dot(weights, mean_returns)
        portfolio_risk = np.sqrt(np.dot(weights.T, np.dot(cov_matrix, weights)))
        return -(portfolio_return - RISK_FREE_RATE) / portfolio_risk

    try:
        result = minimize(negative_sharpe, init_guess,
                          method='SLSQP', bounds=bounds,
                          constraints=constraints)

        if not result.success:
            print(f"⚠️ Optimization warning: {result.message}")

        optimal_weights = result.x
        optimal_return = np.dot(optimal_weights, mean_returns)
        optimal_risk = np.sqrt(np.dot(optimal_weights.T, np.dot(cov_matrix, optimal_weights)))
        optimal_sharpe = (optimal_return - RISK_FREE_RATE) / optimal_risk

        return optimal_weights, optimal_return, optimal_risk, optimal_sharpe

    except Exception as e:
        print(f"❌ Optimization error: {e}")
        # Return equal weights as fallback
        equal_weights = np.array([1. / num_assets] * num_assets)
        opt_return = np.dot(equal_weights, mean_returns)
        opt_risk = np.sqrt(np.dot(equal_weights.T, np.dot(cov_matrix, equal_weights)))
        opt_sharpe = (opt_return - RISK_FREE_RATE) / opt_risk
        return equal_weights, opt_return, opt_risk, opt_sharpe


def generate_efficient_frontier(mean_returns, cov_matrix, target_returns):
    """Calculate minimum risk for given target returns"""
    print("📐 Calculating efficient frontier...")
    print("   (This finds the mathematically optimal risk-return tradeoff)")

    num_assets = len(mean_returns)
    frontier_data = []

    def portfolio_volatility(weights):
        return np.sqrt(np.dot(weights.T, np.dot(cov_matrix, weights)))

    for i, target_return in enumerate(target_returns):
        # Constraints: weights sum to 1 and achieve target return
        constraints = [
            {'type': 'eq', 'fun': lambda x: np.sum(x) - 1},
            {'type': 'eq', 'fun': lambda x: np.dot(x, mean_returns) - target_return}
        ]
        bounds = tuple((0, 1) for _ in range(num_assets))
        init_guess = num_assets * [1. / num_assets]

        # Find minimum risk for this target return
        result = minimize(portfolio_volatility, init_guess,
                          method='SLSQP', bounds=bounds,
                          constraints=constraints)

        if result.success:
            frontier_data.append({
                'return': target_return,
                'risk': result.fun,
                'weights': result.x
            })

        # Show progress
        if len(target_returns) > 10 and i % 5 == 0:
            print(f"   Calculated {i + 1}/{len(target_returns)} frontier points...")

    print("   Efficient frontier calculated - this is the optimal curve")
    return pd.DataFrame(frontier_data)


def write_to_excel(tickers, mean_returns, cov_matrix,
                   simulation_results, weight_records,
                   optimal_weights, optimal_return, optimal_risk, optimal_sharpe,
                   frontier_df):
    print("\n💾 Writing results to Excel...")

    wb = Workbook()
    ws = wb.active
    ws.title = "Portfolio Optimization"

    current_row = 1

    # ===== TITLE =====
    ws.cell(row=current_row, column=1, value="PORTFOLIO OPTIMIZER")
    ws.cell(row=current_row, column=1).font = openpyxl.styles.Font(bold=True, size=14)
    current_row += 2

    # ===== INPUT SECTION =====
    ws.cell(row=current_row, column=1, value="INPUT SECTION")
    ws.cell(row=current_row, column=1).font = openpyxl.styles.Font(bold=True)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Ticker List")
    for col, ticker in enumerate(tickers, start=2):
        ws.cell(row=current_row, column=col, value=ticker)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Number of Portfolios")
    ws.cell(row=current_row, column=2, value=MONTE_CARLO_SIMULATIONS)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Risk-Free Rate")
    ws.cell(row=current_row, column=2, value=f"{RISK_FREE_RATE * 100:.1f}%")
    current_row += 1

    ws.cell(row=current_row, column=1, value="Lookback Years")
    ws.cell(row=current_row, column=2, value=LOOKBACK_YEARS)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Analysis Date")
    ws.cell(row=current_row, column=2, value=datetime.now().strftime("%Y-%m-%d %H:%M"))
    current_row += 2

    # ===== ASSET STATISTICS =====
    ws.cell(row=current_row, column=1, value="ASSET STATISTICS")
    ws.cell(row=current_row, column=1).font = openpyxl.styles.Font(bold=True)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Ticker")
    ws.cell(row=current_row, column=2, value="Annual Return")
    ws.cell(row=current_row, column=3, value="Annual Volatility")
    current_row += 1

    for ticker in tickers:
        ws.cell(row=current_row, column=1, value=ticker)
        ws.cell(row=current_row, column=2, value=f"{mean_returns[ticker] * 100:.2f}%")
        vol = np.sqrt(cov_matrix.loc[ticker, ticker])
        ws.cell(row=current_row, column=3, value=f"{vol * 100:.2f}%")
        current_row += 1

    current_row += 1  # Add spacing

    # ===== OPTIMAL PORTFOLIO =====
    ws.cell(row=current_row, column=1, value="OPTIMAL PORTFOLIO (Max Sharpe Ratio)")
    ws.cell(row=current_row, column=1).font = openpyxl.styles.Font(bold=True)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Ticker")
    ws.cell(row=current_row, column=2, value="Weight %")
    current_row += 1

    for ticker, weight in zip(tickers, optimal_weights):
        ws.cell(row=current_row, column=1, value=ticker)
        ws.cell(row=current_row, column=2, value=f"{weight * 100:.2f}%")
        current_row += 1

    optimal_metrics_start = current_row
    ws.cell(row=current_row, column=1, value="Expected Annual Return")
    ws.cell(row=current_row, column=2, value=f"{optimal_return * 100:.2f}%")
    current_row += 1

    ws.cell(row=current_row, column=1, value="Expected Annual Volatility")
    ws.cell(row=current_row, column=2, value=f"{optimal_risk * 100:.2f}%")
    current_row += 1

    ws.cell(row=current_row, column=1, value="Sharpe Ratio")
    ws.cell(row=current_row, column=2, value=f"{optimal_sharpe:.3f}")
    current_row += 2

    # ===== EFFICIENT FRONTIER DATA =====
    ws.cell(row=current_row, column=1, value="EFFICIENT FRONTIER DATA")
    ws.cell(row=current_row, column=1).font = openpyxl.styles.Font(bold=True)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Target Return")
    ws.cell(row=current_row, column=2, value="Minimum Risk")
    ws.cell(row=current_row, column=3, value="Sharpe Ratio")
    current_row += 1

    frontier_start_row = current_row

    for _, data in frontier_df.iterrows():
        ws.cell(row=current_row, column=1, value=f"{data['return'] * 100:.2f}%")
        ws.cell(row=current_row, column=2, value=f"{data['risk'] * 100:.2f}%")
        sharpe = (data['return'] - RISK_FREE_RATE) / data['risk'] if data['risk'] > 0 else 0
        ws.cell(row=current_row, column=3, value=f"{sharpe:.3f}")
        current_row += 1

    current_row += 1

    # ===== MONTE CARLO SIMULATION DATA =====
    ws.cell(row=current_row, column=1, value="MONTE CARLO SIMULATION (Sample)")
    ws.cell(row=current_row, column=1).font = openpyxl.styles.Font(bold=True)
    current_row += 1

    ws.cell(row=current_row, column=1, value="Simulation #")
    ws.cell(row=current_row, column=2, value="Return")
    ws.cell(row=current_row, column=3, value="Risk")
    ws.cell(row=current_row, column=4, value="Sharpe")
    current_row += 1

    monte_start_row = current_row

    display_samples = min(100, len(simulation_results))
    for i in range(display_samples):
        ws.cell(row=current_row, column=1, value=i + 1)
        ws.cell(row=current_row, column=2, value=f"{simulation_results[i, 0] * 100:.2f}%")
        ws.cell(row=current_row, column=3, value=f"{simulation_results[i, 1] * 100:.2f}%")
        ws.cell(row=current_row, column=4, value=f"{simulation_results[i, 2]:.3f}")
        current_row += 1

    # ===== CREATE CHART =====
    try:
        chart = ScatterChart()
        chart.title = "Efficient Frontier"
        chart.x_axis.title = "Risk (Annual Volatility)"
        chart.y_axis.title = "Return (Annual)"
        chart.width = 20
        chart.height = 12

        # Add Monte Carlo simulations (grey dots - background)
        if display_samples > 0:
            x_data = Reference(ws, min_col=3, min_row=monte_start_row,
                               max_row=monte_start_row + display_samples - 1)
            y_data = Reference(ws, min_col=2, min_row=monte_start_row,
                               max_row=monte_start_row + display_samples - 1)
            series = Series(y_data, x_data, title="Random Portfolios")
            series.marker.symbol = "circle"
            series.marker.graphicalProperties.solidFill = "DDDDDD"  # Light grey
            series.marker.graphicalProperties.line.noFill = True
            series.marker.size = 2
            chart.series.append(series)

        # Add efficient frontier (red line - optimal)
        if len(frontier_df) > 0:
            x_frontier = Reference(ws, min_col=2, min_row=frontier_start_row,
                                   max_row=frontier_start_row + len(frontier_df) - 1)
            y_frontier = Reference(ws, min_col=1, min_row=frontier_start_row,
                                   max_row=frontier_start_row + len(frontier_df) - 1)
            frontier_series = Series(y_frontier, x_frontier, title="Efficient Frontier")
            frontier_series.graphicalProperties.line.width = 30000  # Thicker line
            frontier_series.graphicalProperties.line.solidFill = "FF0000"  # Red
            frontier_series.marker = None
            chart.series.append(frontier_series)

        # Add optimal portfolio (gold star - best)
        x_opt = Reference(ws, min_col=2, min_row=optimal_metrics_start, max_row=optimal_metrics_start)
        y_opt = Reference(ws, min_col=2, min_row=optimal_metrics_start - 1, max_row=optimal_metrics_start - 1)
        opt_series = Series(y_opt, x_opt, title="Optimal Portfolio")
        opt_series.marker.symbol = "star"
        opt_series.marker.graphicalProperties.solidFill = "FFD700"  # Gold
        opt_series.marker.graphicalProperties.line.solidFill = "000000"
        opt_series.marker.size = 12
        chart.series.append(opt_series)

        # Place chart starting at column F, row 3
        ws.add_chart(chart, "F3")

    except Exception as e:
        print(f"⚠️ Could not create chart: {e}")

    # ===== FORMATTING =====
    # Format percentages
    from openpyxl.styles import numbers
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=4):
        for cell in row:
            if isinstance(cell.value, str) and '%' in cell.value and cell.value.count('%') == 1:
                try:
                    num_value = float(cell.value.replace('%', '')) / 100
                    cell.value = num_value
                    cell.number_format = '0.00%'
                except:
                    pass

    # Adjust column widths
    for column in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
        ws.column_dimensions[column].width = 20

    # Add borders to important sections
    from openpyxl.styles import Border, Side, PatternFill

    thin_border = Border(left=Side(style='thin'),
                         right=Side(style='thin'),
                         top=Side(style='thin'),
                         bottom=Side(style='thin'))

    # Apply borders to headers
    for row in range(1, current_row):
        if ws.cell(row=row, column=1).value and "SECTION" in str(ws.cell(row=row, column=1).value):
            for col in range(1, 6):
                ws.cell(row=row, column=col).border = thin_border

    wb.save(EXCEL_FILE_NAME)
    print(f"✅ Results saved to '{EXCEL_FILE_NAME}'")


def open_excel_file(file_path):
    """Automatically open Excel file based on operating system"""
    print("\n🚀 Opening Excel file automatically...")

    if not os.path.exists(file_path):
        print(f"❌ File not found: {file_path}")
        return False

    try:
        # Windows
        if os.name == 'nt':
            os.startfile(file_path)
            print(f"✅ Excel opened on Windows: {file_path}")
            return True

        # macOS
        elif os.name == 'posix':
            # Check if we're on macOS (Darwin)
            if sys.platform == 'darwin':
                subprocess.run(['open', file_path])
                print(f"✅ Excel opened on macOS: {file_path}")
                return True
            # Linux
            else:
                subprocess.run(['xdg-open', file_path])
                print(f"✅ File opened on Linux: {file_path}")
                return True

        # Fallback for any other OS
        else:
            abs_path = os.path.abspath(file_path)
            webbrowser.open(f'file://{abs_path}')
            print(f"✅ File opened in default application: {file_path}")
            return True

    except Exception as e:
        print(f"⚠️ Could not open Excel automatically: {e}")
        print(f"   Please manually open: {file_path}")
        return False


# ==================== MAIN EXECUTION ====================
if __name__ == "__main__":
    print("\n" + "=" * 60)
    print("PORTFOLIO OPTIMIZER - COMPLETE VERSION")
    print("=" * 60)
    print("📊 Creates efficient frontier for ANY number of stocks")
    print("🎲 Includes Monte Carlo simulation for context")
    print("📈 Automatically opens Excel with results")
    print("=" * 60)

    # Step 1: Get tickers from user
    USER_TICKERS = get_tickers_from_user()

    if len(USER_TICKERS) < 2:
        print("❌ Need at least 2 tickers for portfolio optimization.")
        print("Please run the program again with more tickers.")
        sys.exit(1)

    # Step 2: Fetch data and calculate statistics
    price_data = fetch_stock_data(USER_TICKERS)

    if price_data is None:
        print("❌ Failed to download data.")
        print("\n💡 TROUBLESHOOTING TIPS:")
        print("1. Check your internet connection")
        print("2. Verify ticker symbols are correct")
        print("3. Try fewer tickers (3-5 to start)")
        print("4. Try common tickers like AAPL, MSFT, GOOG")
        print("5. Wait a few minutes and try again (Yahoo Finance can be busy)")
        sys.exit(1)

    # Update tickers list with successfully downloaded tickers
    USER_TICKERS = price_data.columns.tolist()

    print(f"\n✅ Analyzing {len(USER_TICKERS)} assets:")

    daily_returns, mean_returns, cov_matrix = calculate_statistics(price_data)

    # Step 3: Display asset statistics
    print(f"\n📈 ASSET STATISTICS (Annualized):")
    print(f"   {'Ticker':8s} {'Return':>10s} {'Risk':>10s}")
    print(f"   {'-' * 8} {'-' * 10} {'-' * 10}")
    for ticker in USER_TICKERS:
        ret = mean_returns[ticker]
        vol = np.sqrt(cov_matrix.loc[ticker, ticker])
        print(f"   {ticker:8s} {ret * 100:9.2f}% {vol * 100:9.2f}%")

    # Step 4: Run Monte Carlo simulation
    print(f"\n🎲 MONTE CARLO SIMULATION:")
    print("   Purpose: Shows ALL possible portfolios (grey dots)")
    print("   Helps visualize where the optimal frontier lies")

    simulation_results, weight_records = simulate_portfolios(
        mean_returns, cov_matrix, MONTE_CARLO_SIMULATIONS
    )

    # Step 5: Find optimal portfolio
    print(f"\n🔍 FINDING OPTIMAL PORTFOLIO:")
    print("   Method: Maximizes Sharpe Ratio (Return per unit of Risk)")
    print("   This is the mathematically 'best' portfolio")

    optimal_weights, opt_return, opt_risk, opt_sharpe = find_optimal_portfolio(
        mean_returns, cov_matrix
    )

    # Step 6: Generate efficient frontier
    print(f"\n📐 CALCULATING EFFICIENT FRONTIER:")
    print("   This is the OPTIMAL risk-return tradeoff curve")
    print("   Every point on this curve is mathematically optimal")

    target_returns = np.linspace(
        mean_returns.min() * 0.7,
        mean_returns.max() * 1.3,
        25  # More points for smoother curve
    )
    frontier_df = generate_efficient_frontier(mean_returns, cov_matrix, target_returns)

    # Step 7: Display optimal portfolio
    print(f"\n✨ OPTIMAL PORTFOLIO FOUND:")
    print(f"   {'Ticker':10s} {'Weight':>10s}")
    print(f"   {'-' * 10} {'-' * 10}")
    for ticker, weight in zip(USER_TICKERS, optimal_weights):
        if weight > 0.001:  # Show only weights > 0.1%
            print(f"   {ticker:10s} {weight * 100:9.2f}%")

    print(f"\n   Expected Return:    {opt_return * 100:.2f}%")
    print(f"   Expected Volatility: {opt_risk * 100:.2f}%")
    print(f"   Sharpe Ratio:       {opt_sharpe:.3f}")

    # Step 8: Write everything to Excel
    write_to_excel(
        USER_TICKERS, mean_returns, cov_matrix,
        simulation_results, weight_records,
        optimal_weights, opt_return, opt_risk, opt_sharpe,
        frontier_df
    )

    # Step 9: Auto-open Excel file
    open_excel_file(EXCEL_FILE_NAME)

    # Step 10: Final summary
    print("\n" + "=" * 60)
    print("ANALYSIS COMPLETE!")
    print("=" * 60)
    print(f"\n📊 Results saved to: {os.path.abspath(EXCEL_FILE_NAME)}")

    print(f"\n📈 WHAT YOU'RE SEEING IN EXCEL:")
    print("   1. GREY DOTS - Random portfolios from Monte Carlo")
    print("   2. RED LINE - Efficient Frontier (optimal portfolios)")
    print("   3. GOLD STAR - Your optimal portfolio (max Sharpe)")

    print(f"\n🎯 INTERPRETATION GUIDE:")
    print("   • Higher on chart = Higher returns")
    print("   • Further right = Higher risk")
    print("   • Efficient frontier = Best possible trade-off")
    print("   • Optimal portfolio = Best risk-adjusted return")

    print("\n🔄 To analyze different tickers, simply run this script again.")

    # Keep window open on Windows
    if os.name == 'nt':
        input("\nPress Enter to exit...")