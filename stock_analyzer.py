"""
Stock Earnings Analyzer
========================
Recreates the logic from the user's Excel sheet (sbac12.xlsx):

  Forecasted Price (this quarter) =
        (EPS this quarter / EPS same quarter last year)
        * Real Price (same quarter last year)
        * 1.03

  Coefficient = Real Price (this quarter) / Forecasted Price (this quarter)

  EPS % Change (YoY) = (EPS this quarter - EPS same quarter last year)
                        / EPS same quarter last year * 100
        e.g. Q1 2025 EPS = 4, Q1 2026 EPS = 5 -> +25%

  Price % Change (YoY) = (Price this quarter - Price same quarter last year)
                          / Price same quarter last year * 100
        e.g. Q1 2025 price = 100, Q1 2026 price = 107 -> +7%

Data source:
  - EPS (actual, per quarter) & price data -> Yahoo Finance via yfinance

USAGE:
    python stock_analyzer.py

The script will ask you which ticker(s) to analyze (comma-separated),
then print a table for each one with these columns, grouped so all the
price info sits together:
    Earning Quarter | Report Timing | EPS | EPS Change % (YoY) |
    Close Price (Before Earnings) | Close Price (After Earnings) |
    Price Change % (Reaction) | Open Price (After Earnings) |
    Price Change % (YoY) | Forecasted Price | Coefficient

  IMPORTANT -- Before/After earnings prices depend on WHEN the report was
  released (this is auto-detected per quarter from Yahoo's earnings
  timestamp and shown in "Report Timing"):
      BMO (Before Market Open, e.g. Target/Walmart typically report ~6-8am):
          Close Price (Before Earnings) = previous trading day's close
          Open/Close Price (After Earnings) = SAME day's open/close
      AMC (After Market Close, e.g. most tech companies):
          Close Price (Before Earnings) = SAME day's close (market
              hadn't reacted yet)
          Open/Close Price (After Earnings) = NEXT trading day's open/close
  Getting this wrong (treating every report as AMC) previously caused
  distorted numbers for BMO reporters, since that day's close already
  included the market's reaction and was wrongly used as the "before"
  baseline.

  - "Price Change % (Reaction)": % move from the "before" close to the
    "after" close (e.g. "+8.82%"). This is the earnings-reaction move.
  - "EPS Change % (YoY)": EPS this quarter vs. the SAME quarter one year
    earlier (e.g. Q1 2025 EPS 4 -> Q1 2026 EPS 5 = "+25%").
  - "Price Change % (YoY)": "Close Price (After Earnings)" this quarter
    vs. the same quarter one year earlier (e.g. 100 -> 107 = "+7%").

PREDICTION SECTION (upcoming, not-yet-reported quarter):
    After the main table, a second small table forecasts the NEXT
    quarter's price under 5 EPS-beat scenarios: Consensus (0%), +5%,
    +10%, +15%, +20%.

    For each scenario:
        eps_scenario = eps_estimate_consensus * (1 + beat% / 100)
        Forecasted Price = (eps_scenario / EPS same quarter last year)
                            * Open Price (day after earnings, same
                              quarter last year)

    Then that Forecasted Price is also shown multiplied by:
        - the MAX coefficient seen across ALL 16 historical quarters
        - the MIN coefficient seen across ALL 16 historical quarters
        - the MAX coefficient seen only in the SAME quarter historically
          (e.g. only prior Q3's, if predicting Q3)
        - the MIN coefficient seen only in the SAME quarter historically

    EPS consensus comes from Yahoo Finance's analyst estimate for the
    next unreported earnings date. If Yahoo has no upcoming date/estimate
    for a ticker, the prediction section is skipped for that ticker with
    a printed note (main historical table still prints normally).

CURRENT PRICE:
    At the end of every report (after the historical table and the
    prediction table), the script prints the stock's live/most-recent
    price -- e.g. "Current price for AAPL (as of 2026-08-17 14:32:05):
    $101.00". This is fetched fresh at run time, separate from the
    historical earnings-date prices above.
"""

import sys
import datetime as dt

import yfinance as yf
import pandas as pd

N_QUARTERS = 16  # how many quarters back we want

# Shared column rename map used by both the terminal table and Excel export
COLUMN_RENAME_MAP = {
    "quarter_label": "Earning Quarter",
    "eps_actual": "EPS",
    "eps_vs_consensus_display": "EPS vs Consensus",
    "eps_change_pct_display": "EPS Change % (YoY)",
    "earnings_day_close": "Close Price (Before Earnings)",
    "real_price": "Close Price (After Earnings)",
    "day_pct_change_display": "Price Change % (Reaction)",
    "open_price_next_day": "Open Price (After Earnings)",
    "price_change_pct_yoy_display": "Price Change % (YoY)",
    "forecasted_price": "Forecasted Price",
    "coefficient": "Coefficient",
}


# --------------------------------------------------------------------------
# 1. EPS history + earnings dates (Yahoo Finance via yfinance)
# --------------------------------------------------------------------------
def get_eps_history(ticker: str, n_quarters: int = N_QUARTERS) -> pd.DataFrame:
    """
    Returns a DataFrame with columns: quarter_label, earnings_date, eps_actual
    sorted most-recent-first. Uses yfinance's get_earnings_dates(), which
    (unlike quarterly_earnings) can go back further than ~4-5 quarters for
    many tickers, but availability still depends on what Yahoo publishes
    for that specific stock.
    """
    tk = yf.Ticker(ticker)

    # limit must cover future + past events; ask generously
    df = tk.get_earnings_dates(limit=n_quarters + 8)

    if df is None or df.empty:
        raise ValueError(
            f"No earnings-date data returned by Yahoo Finance for '{ticker}'. "
            "Check the ticker symbol."
        )

    # Keep only rows with an actual reported EPS (drops future/unreported dates)
    df = df.dropna(subset=["Reported EPS"])
    df = df.sort_index(ascending=False)  # most recent first
    df = df.head(n_quarters)

    records = []
    for earnings_date, row in df.iterrows():
        records.append(
            {
                "earnings_date": earnings_date.tz_localize(None)
                if earnings_date.tzinfo
                else earnings_date,
                "eps_actual": row["Reported EPS"],
                "eps_estimate_yahoo": row.get("EPS Estimate", None),
            }
        )

    out = pd.DataFrame(records)
    out["quarter_label"] = out["earnings_date"].apply(_quarter_label)
    return out


def _quarter_label(date) -> str:
    q = (date.month - 1) // 3 + 1
    return f"Q{q} {date.year}"


# --------------------------------------------------------------------------
# 2. Price details around the earnings date (BMO / AMC aware)
# --------------------------------------------------------------------------
def classify_report_timing(earnings_date) -> str:
    """
    Classifies whether an earnings report was released Before Market Open
    (BMO) or After Market Close (AMC), using the time component Yahoo
    Finance provides on the earnings timestamp.

        hour < 12  -> "BMO"  (e.g. Target typically reports ~6-8am)
        hour >= 12 -> "AMC"
        no time info (midnight/00:00) -> "unknown", treated like AMC as a
            safe default (same-day close = unaffected baseline)

    This matters because the "before" and "after" prices are DIFFERENT
    depending on timing:
        BMO: before = previous trading day's close
             after  = same day's open & close
        AMC: before = same day's close (market hadn't reacted yet)
             after  = next trading day's open & close
    """
    hour = earnings_date.hour
    if hour == 0:
        return "unknown"
    return "BMO" if hour < 12 else "AMC"


def get_earnings_reaction_prices(earnings_date, price_history: pd.DataFrame):
    """
    Returns a dict with:
        before_close  - closing price BEFORE the market had a chance to
                         react to the earnings report
        after_open    - opening price of the first session where the
                         market COULD react
        after_close   - closing price of that same reaction session
        timing        - "BMO" / "AMC" / "unknown"
    or None if there isn't enough price history around the date.
    """
    timing = classify_report_timing(earnings_date)
    day = earnings_date.date()

    if timing == "BMO":
        before_rows = price_history[price_history.index.date < day]
        after_rows = price_history[price_history.index.date == day]
        if after_rows.empty:
            # Rare: earnings_date itself wasn't a trading day in our
            # history window -> fall back to the next available day.
            after_rows = price_history[price_history.index.date >= day]
    else:  # "AMC" or "unknown" -> same-day close is the safe baseline
        before_rows = price_history[price_history.index.date <= day]
        after_rows = price_history[price_history.index.date > day]

    if before_rows.empty or after_rows.empty:
        return None

    return {
        "before_close": round(float(before_rows.iloc[-1]["Close"]), 2),
        "after_open": round(float(after_rows.iloc[0]["Open"]), 2),
        "after_close": round(float(after_rows.iloc[0]["Close"]), 2),
        "timing": timing,
    }


def format_pct(value):
    """Formats a numeric percent as '+6.8%' / '-5.4%' / 'N/A'."""
    if value is None:
        return "N/A"
    sign = "+" if value >= 0 else ""
    return f"{sign}{value}%"


# --------------------------------------------------------------------------
# 3. Forecasted price + coefficient (exact Excel formula)
#    + EPS/Price YoY % change (same quarter, one year earlier)
# --------------------------------------------------------------------------
def compute_forecast_and_coefficient(df: pd.DataFrame) -> pd.DataFrame:
    """
    df must be sorted most-recent-first and have columns:
        eps_actual, real_price
    Adds: forecasted_price, coefficient, eps_change_pct, price_change_pct_yoy

    Row i+4 = same calendar quarter, one year earlier (4 rows down since
    data is quarterly and sorted newest-first).

        forecast[i] = (eps[i] / eps[i+4]) * real_price[i+4] * 1.03
        coefficient[i] = real_price[i] / forecast[i]
        eps_change_pct[i]   = (eps[i] - eps[i+4]) / eps[i+4] * 100
        price_change_pct[i] = (real_price[i] - real_price[i+4]) / real_price[i+4] * 100
    """
    df = df.reset_index(drop=True)
    forecasts = [None] * len(df)
    coefficients = [None] * len(df)
    eps_change_pcts = [None] * len(df)
    price_change_pcts = [None] * len(df)

    for i in range(len(df)):
        j = i + 4  # same quarter, prior year
        if j >= len(df):
            continue
        eps_i = df.loc[i, "eps_actual"]
        eps_j = df.loc[j, "eps_actual"]
        price_i = df.loc[i, "real_price"]
        price_j = df.loc[j, "real_price"]

        if eps_j not in (None, 0):
            eps_change_pcts[i] = round((eps_i - eps_j) / eps_j * 100, 2)

        if price_i is not None and price_j not in (None, 0):
            price_change_pcts[i] = round((price_i - price_j) / price_j * 100, 2)

        if eps_j in (None, 0) or price_j is None:
            continue
        forecast = (eps_i / eps_j) * price_j * 1.03
        forecasts[i] = round(forecast, 2)
        if price_i is not None and forecast:
            coefficients[i] = round(price_i / forecast, 4)

    df["forecasted_price"] = forecasts
    df["coefficient"] = coefficients
    df["eps_change_pct"] = eps_change_pcts
    df["price_change_pct_yoy"] = price_change_pcts
    return df


# --------------------------------------------------------------------------
# 4. Orchestration for one ticker
# --------------------------------------------------------------------------
def get_upcoming_quarter_estimate(ticker: str):
    """
    Finds the next (not-yet-reported) earnings date and its analyst
    consensus EPS estimate from Yahoo Finance.
    Returns a dict {earnings_date, eps_estimate, quarter_label} or None
    if Yahoo doesn't have an upcoming date/estimate for this ticker.
    """
    tk = yf.Ticker(ticker)
    df = tk.get_earnings_dates(limit=12)
    if df is None or df.empty:
        return None

    now = pd.Timestamp.now(tz=df.index.tz) if df.index.tz else pd.Timestamp.now()
    future = df[df.index > now].sort_index(ascending=True)
    if future.empty:
        return None

    earnings_date = future.index[0]
    if earnings_date.tzinfo:
        earnings_date = earnings_date.tz_localize(None)
    eps_estimate = future.iloc[0].get("EPS Estimate", None)
    if eps_estimate is None or pd.isna(eps_estimate):
        return None

    return {
        "earnings_date": earnings_date,
        "eps_estimate": float(eps_estimate),
        "quarter_label": _quarter_label(earnings_date),
    }


def build_prediction_table(result_df: pd.DataFrame, upcoming: dict):
    """
    Builds the "Prediction (Upcoming Quarter)" table.

    For beat scenarios of 0% (consensus), +5%, +10%, +15%, +20%:
        eps_scenario = eps_estimate * (1 + beat / 100)
        forecasted_price = (eps_scenario / eps_actual_same_quarter_last_year)
                            * open_price_next_day_same_quarter_last_year

    Then for each scenario, also shows forecasted_price multiplied by:
        - MAX coefficient across ALL quarters in the historical table
        - MIN coefficient across ALL quarters in the historical table
        - MAX coefficient across only the SAME quarter in prior years
        - MIN coefficient across only the SAME quarter in prior years

    Returns (prediction_df, quarter_label) or (None, None) if the needed
    same-quarter-last-year data isn't available in result_df.
    """
    q_label = upcoming["quarter_label"]  # e.g. "Q3 2026"
    q_num = int(q_label.split()[0][1])
    q_year = int(q_label.split()[1])
    same_q_last_year_label = f"Q{q_num} {q_year - 1}"

    match = result_df[result_df["quarter_label"] == same_q_last_year_label]
    if match.empty:
        print(
            f"  [prediction] No data found for {same_q_last_year_label} "
            f"(needed as the year-ago baseline for {q_label}) -> skipping prediction."
        )
        return None, None

    eps_prior = match.iloc[0]["eps_actual"]
    open_price_prior = match.iloc[0]["open_price_next_day"]

    coeffs_all = result_df["coefficient"].dropna()
    max_coef_all = coeffs_all.max() if not coeffs_all.empty else None
    min_coef_all = coeffs_all.min() if not coeffs_all.empty else None

    same_q_mask = result_df["quarter_label"].str.startswith(f"Q{q_num} ")
    coeffs_sq = result_df.loc[same_q_mask, "coefficient"].dropna()
    max_coef_sq = coeffs_sq.max() if not coeffs_sq.empty else None
    min_coef_sq = coeffs_sq.min() if not coeffs_sq.empty else None

    rows = []
    for beat in (0, 5, 10, 15, 20):
        eps_scenario = round(upcoming["eps_estimate"] * (1 + beat / 100), 4)

        if eps_prior not in (None, 0) and open_price_prior is not None:
            forecast_price = round((eps_scenario / eps_prior) * open_price_prior, 2)
        else:
            forecast_price = None

        def scaled(coef):
            if forecast_price is not None and coef is not None:
                return round(forecast_price * coef, 2)
            return None

        rows.append(
            {
                "scenario": "Consensus (0%)" if beat == 0 else f"+{beat}% Beat",
                "eps_estimate": eps_scenario,
                "forecasted_price": forecast_price,
                "price_x_max_coef_all": scaled(max_coef_all),
                "price_x_min_coef_all": scaled(min_coef_all),
                "price_x_max_coef_same_q": scaled(max_coef_sq),
                "price_x_min_coef_same_q": scaled(min_coef_sq),
            }
        )

    return pd.DataFrame(rows), q_label


def print_prediction_table(ticker: str, pred_df: pd.DataFrame, q_label: str):
    display_df = pred_df.rename(
        columns={
            "scenario": "EPS Scenario",
            "eps_estimate": "EPS Estimate",
            "forecasted_price": "Forecasted Price",
            "price_x_max_coef_all": "Price x Max Coef (All)",
            "price_x_min_coef_all": "Price x Min Coef (All)",
            "price_x_max_coef_same_q": "Price x Max Coef (Same Q)",
            "price_x_min_coef_same_q": "Price x Min Coef (Same Q)",
        }
    )
    print(f"\n--- {ticker} : Prediction for {q_label} (upcoming, not yet reported) ---")
    print(display_df.to_string(index=False))


def analyze_ticker(ticker: str):
    ticker = ticker.strip().upper()
    print(f"\n{'=' * 70}\nAnalyzing {ticker}\n{'=' * 70}")

    print("Fetching EPS/earnings-date history (Yahoo Finance)...")
    eps_df = get_eps_history(ticker)

    earliest_needed = eps_df["earnings_date"].min() - dt.timedelta(days=10)
    latest_needed = eps_df["earnings_date"].max() + dt.timedelta(days=15)

    print("Fetching price history around each earnings date...")
    tk = yf.Ticker(ticker)
    price_hist = tk.history(start=earliest_needed, end=latest_needed)
    if price_hist.empty:
        raise ValueError(f"No price history returned for '{ticker}'.")

    real_prices = []
    open_after_prices = []
    before_closes = []
    day_pct_changes = []
    timings = []
    for _, row in eps_df.iterrows():
        reaction = get_earnings_reaction_prices(row["earnings_date"], price_hist)
        if reaction is None:
            real_prices.append(None)
            open_after_prices.append(None)
            before_closes.append(None)
            day_pct_changes.append(None)
            timings.append("unknown")
            continue

        real_prices.append(reaction["after_close"])
        open_after_prices.append(reaction["after_open"])
        before_closes.append(reaction["before_close"])
        timings.append(reaction["timing"])

        before = reaction["before_close"]
        after = reaction["after_close"]
        if before and after and before != 0:
            pct_change = round((after - before) / before * 100, 2)
        else:
            pct_change = None
        day_pct_changes.append(pct_change)

    eps_df["real_price"] = real_prices  # close price AFTER the market reacted
    eps_df["open_price_next_day"] = open_after_prices  # open price AFTER the market reacted
    eps_df["earnings_day_close"] = before_closes  # baseline close BEFORE the reaction
    eps_df["day_pct_change"] = day_pct_changes  # % move: before -> after
    eps_df["report_timing"] = timings  # BMO / AMC / unknown

    print("Computing forecasted price, coefficient, EPS/Price YoY % change...")
    result = compute_forecast_and_coefficient(eps_df)

    result["day_pct_change_display"] = result["day_pct_change"].apply(format_pct)
    result["eps_change_pct_display"] = result["eps_change_pct"].apply(format_pct)
    result["price_change_pct_yoy_display"] = result["price_change_pct_yoy"].apply(
        format_pct
    )

    eps_vs_consensus_display = []
    eps_beat_pct = []
    for _, row in result.iterrows():
        text, pct = format_eps_vs_consensus(
            row["eps_actual"], row.get("eps_estimate_yahoo")
        )
        eps_vs_consensus_display.append(text)
        eps_beat_pct.append(pct)
    result["eps_vs_consensus_display"] = eps_vs_consensus_display
    result["eps_beat_pct"] = eps_beat_pct

    display_result = result[
        [
            "quarter_label",
            "eps_actual",
            "eps_vs_consensus_display",
            "eps_beat_pct",
            "eps_change_pct_display",
            "earnings_day_close",
            "real_price",
            "day_pct_change_display",
            "open_price_next_day",
            "price_change_pct_yoy_display",
            "forecasted_price",
            "coefficient",
        ]
    ]

    print("Fetching upcoming quarter's EPS consensus (for prediction)...")
    upcoming = get_upcoming_quarter_estimate(ticker)
    pred_df, pred_q_label = (None, None)
    if upcoming is None:
        print("  [prediction] No upcoming earnings date/EPS estimate found on "
              "Yahoo Finance -> skipping prediction section.")
    else:
        pred_df, pred_q_label = build_prediction_table(result, upcoming)

    return display_result, pred_df, pred_q_label


def get_current_price(ticker: str):
    """
    Returns (price, as_of_timestamp_str) for the stock's most recent
    traded price (as close to "right now" as Yahoo Finance provides).
    Falls back gracefully to the latest daily close if intraday data
    isn't available.
    """
    tk = yf.Ticker(ticker)

    try:
        fast = tk.fast_info
        price = fast.get("last_price") or fast.get("lastPrice")
        if price:
            return round(float(price), 2), dt.datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )
    except Exception:
        pass

    # Fallback: latest available daily close
    hist = tk.history(period="1d")
    if not hist.empty:
        price = round(float(hist.iloc[-1]["Close"]), 2)
        as_of = hist.index[-1].strftime("%Y-%m-%d")
        return price, as_of

    return None, None


def print_current_price(ticker: str, price, as_of: str):
    if price is None:
        print(f"\nCurrent price for {ticker}: N/A (could not fetch)")
    else:
        print(f"\nCurrent price for {ticker} (as of {as_of}): ${price}")


def format_eps_vs_consensus(actual, estimate):
    """
    Builds the "EPS vs Consensus" display text and returns the beat/miss %.

    e.g. actual=2.78, estimate=2.50 ->
         ("2.78/2.50 (beat by 11.2%)", 11.2)
    e.g. actual=2.30, estimate=2.50 ->
         ("2.30/2.50 (miss by 8.0%)", -8.0)

    Returns ("N/A", None) if no consensus estimate is available for that
    quarter (older quarters often lack this on Yahoo Finance).
    """
    if estimate is None or pd.isna(estimate) or estimate == 0 or actual is None:
        return "N/A", None

    pct = round((actual - estimate) / abs(estimate) * 100, 1)
    verb = "beat" if pct >= 0 else "miss"
    text = f"{actual:.2f}/{estimate:.2f} ({verb} by {abs(pct)}%)"
    return text, pct


# --------------------------------------------------------------------------
# 5. Pretty print + entry point
# --------------------------------------------------------------------------
def print_table(ticker: str, df: pd.DataFrame):
    display_df = df.drop(columns=["eps_beat_pct"]).rename(columns=COLUMN_RENAME_MAP)

    # Split into two narrower tables so nothing gets pushed off-screen in a
    # normal-width terminal (the combined table got too wide once
    # "EPS vs Consensus" was added).
    forecast_cols = ["Earning Quarter", "Forecasted Price", "Coefficient"]
    main_cols = [c for c in display_df.columns if c not in forecast_cols[1:]]

    print(f"\n--- {ticker} : Earnings Table ---")
    print(display_df[main_cols].to_string(index=False))

    print(f"\n--- {ticker} : Forecasted Price & Coefficient ---")
    print(display_df[forecast_cols].to_string(index=False))


def run_once():
    raw = input(
        "Which stock(s) would you like to analyze? "
        "(comma-separated tickers, e.g. AAPL, MSFT, SBAC): "
    ).strip()

    if not raw:
        print("No ticker entered.")
        return

    tickers = [t.strip() for t in raw.split(",") if t.strip()]

    all_results = {}
    all_predictions = {}
    for ticker in tickers:
        try:
            df, pred_df, pred_q_label = analyze_ticker(ticker)
            all_results[ticker] = df
            print_table(ticker, df)
            if pred_df is not None:
                print_prediction_table(ticker, pred_df, pred_q_label)
                all_predictions[ticker] = pred_df

            current_price, as_of = get_current_price(ticker.strip().upper())
            print_current_price(ticker.strip().upper(), current_price, as_of)
        except Exception as e:
            print(f"\n[ERROR] Failed to analyze {ticker}: {e}")

    if all_results:
        save = input("\nSave results to Excel file? (y/n): ").strip().lower()
        if save == "y":
            out_path = "stock_analysis_output.xlsx"
            with pd.ExcelWriter(out_path) as writer:
                for ticker, df in all_results.items():
                    excel_df = df.drop(columns=["eps_beat_pct"]).rename(
                        columns=COLUMN_RENAME_MAP
                    )
                    excel_df.to_excel(writer, sheet_name=ticker[:31], index=False)
                    if ticker in all_predictions:
                        pred_sheet_name = f"{ticker[:24]}_predict"  # stay under 31 chars
                        all_predictions[ticker].to_excel(
                            writer, sheet_name=pred_sheet_name, index=False
                        )
            print(f"Saved to {out_path}")


def main():
    while True:
        run_once()

        while True:
            answer = input("\nDo you want to exit? (y/n): ").strip().lower()
            if answer in ("y", "yes"):
                print("Goodbye!")
                sys.exit(0)
            elif answer in ("n", "no"):
                break  # go back to run_once() for another ticker
            else:
                print("Please answer 'y' or 'n'.")


if __name__ == "__main__":
    main()
