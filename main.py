import pandas as pd
from openpyxl.utils import get_column_letter

pd.set_option("display.max_columns", None)
pd.set_option("display.width", None)
pd.set_option("display.max_colwidth", None)

def load_data(path: str) -> pd.DataFrame:
    df = pd.read_csv(path, sep="\t")
    return df

def inspect_data(df: pd.DataFrame) -> None:
    print("=== SHAPE ===")
    print(df.shape)

    print("\n=== COLUMNS ===")
    print(df.columns.tolist())

    print("\n=== FIRST 5 ROWS ===")
    print(df.head())

    print("\n=== DATA TYPES ===")
    print(df.dtypes)

    print("\n=== MISSING VALUES ===")
    print(df.isnull().sum())

def convert_datetime(df: pd.DataFrame) -> pd.DataFrame:
    df["OpenTime"] = df["OpenTime"].str.replace(r":(\d{3})$", r".\1", regex=True)
    df["CloseTime"] = df["CloseTime"].str.replace(r":(\d{3})$", r".\1", regex=True)

    df["OpenTime"] = pd.to_datetime(
        df["OpenTime"],
        format="%d/%m/%Y %H:%M:%S.%f",
        errors="coerce"
    )

    df["CloseTime"] = pd.to_datetime(
        df["CloseTime"],
        format="%d/%m/%Y %H:%M:%S.%f",
        errors="coerce"
    )

    return df

def convert_numeric(df: pd.DataFrame) -> pd.DataFrame:
    numeric_columns = [
        "Profit%",
        "ProfitUSDT",
        "BuyPrice",
        "SellPrice",
        "BuySumUSDT",
        "TP",
        "SL",
        "dBTC1h",
        "dBTC5m",
        "dBTC1m",
        "dCoin24h",
        "dCoin3h",
        "dCoin1h",
        "dCoin15m",
        "dCoin5m",
        "dCoin1m"
    ]

    for col in numeric_columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    return df

def add_trade_duration(df: pd.DataFrame) -> pd.DataFrame:
    df["duration_sec"] = (df["CloseTime"] - df["OpenTime"]).dt.total_seconds()
    return df

def calculate_summary_metrics(df: pd.DataFrame) -> dict:
    total_trades = len(df)
    winning_trades = (df["ProfitUSDT"] > 0).sum()

    metrics = {
        "total_trades": total_trades,
        "winning_trades": winning_trades,
        "win_rate_percent": round(winning_trades / total_trades * 100, 2) if total_trades > 0 else 0,
        "total_profit_usdt": round(df["ProfitUSDT"].sum(), 2),
        "average_profit_usdt": round(df["ProfitUSDT"].mean(), 4),
        "median_profit_usdt": round(df["ProfitUSDT"].median(), 4),
        "average_profit_percent": round(df["Profit%"].mean(), 4),
        "median_profit_percent": round(df["Profit%"].median(), 4),
        "average_duration_sec": round(df["duration_sec"].mean(), 2),
        "median_duration_sec": round(df["duration_sec"].median(), 2),
    }

    return metrics

def print_summary_metrics(metrics: dict) -> None:
    print("\n=== SUMMARY METRICS ===")
    for key, value in metrics.items():
        print(f"{key}: {value}")

def analyze_exit_reasons(df: pd.DataFrame) -> pd.DataFrame:
    exit_summary = (
        df.groupby("ExitReason")
        .agg(
            trades=("TradeID", "count"),
            total_profit_usdt=("ProfitUSDT", "sum"),
            avg_profit_usdt=("ProfitUSDT", "mean"),
            avg_profit_percent=("Profit%", "mean"),
            avg_duration_sec=("duration_sec", "mean")
        )
        .reset_index()
    )

    exit_summary["share_percent"] = round(exit_summary["trades"] / len(df) * 100, 2)
    exit_summary = exit_summary.sort_values(by="trades", ascending=False)

    return exit_summary

def analyze_by_coin(df: pd.DataFrame) -> pd.DataFrame:
    coin_summary = (
        df.groupby("Coin")
        .agg(
            trades=("TradeID", "count"),
            total_profit_usdt=("ProfitUSDT", "sum"),
            avg_profit_usdt=("ProfitUSDT", "mean"),
            avg_profit_percent=("Profit%", "mean"),
            win_rate=("ProfitUSDT", lambda x: (x > 0).mean() * 100)
        )
        .reset_index()
    )

    coin_summary = coin_summary.sort_values(by="total_profit_usdt", ascending=False)

    return coin_summary

def auto_adjust_columns(worksheet) -> None:
    for column_cells in worksheet.columns:
        max_length = 0
        column_index = column_cells[0].column

        for cell in column_cells:
            try:
                if cell.value is not None:
                    cell_length = len(str(cell.value))
                    if cell_length > max_length:
                        max_length = cell_length
            except Exception:
                pass

        adjusted_width = max_length + 2
        column_letter = get_column_letter(column_index)
        worksheet.column_dimensions[column_letter].width = adjusted_width

def save_results_to_excel(
    df: pd.DataFrame,
    metrics: dict,
    exit_summary: pd.DataFrame,
    coin_summary: pd.DataFrame,
    output_file: str = "analysis_results.xlsx"
) -> None:
    metrics_df = pd.DataFrame(list(metrics.items()), columns=["metric", "value"])

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="cleaned_data", index=False)
        metrics_df.to_excel(writer, sheet_name="summary_metrics", index=False)
        exit_summary.to_excel(writer, sheet_name="exit_analysis", index=False)
        coin_summary.to_excel(writer, sheet_name="coin_analysis", index=False)

        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            auto_adjust_columns(worksheet)
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

    print(f"\nThe results have been saved to a file: {output_file}")

def main():
    file_path = "test86.csv"

    df = load_data(file_path)
    inspect_data(df)

    print("\n=== CLEANING DATA ===")

    df = convert_datetime(df)
    df = convert_numeric(df)
    df = add_trade_duration(df)

    print("\n=== AFTER CLEANING ===")
    print(df[["OpenTime", "CloseTime", "duration_sec", "Profit%", "ProfitUSDT"]].head())

    print("\n=== DATETIME NaT ===")
    print("OpenTime NaT:", df["OpenTime"].isnull().sum())
    print("CloseTime NaT:", df["CloseTime"].isnull().sum())

    print("\n=== NEGATIVE DURATION ===")
    print(df[df["duration_sec"] < 0])

    print("\n=== Profit% NaN count ===")
    print(df["Profit%"].isnull().sum())

    print("\n=== ProfitUSDT NaN count ===")
    print(df["ProfitUSDT"].isnull().sum())

    metrics = calculate_summary_metrics(df)
    print_summary_metrics(metrics)

    exit_summary = analyze_exit_reasons(df)

    print("\n=== EXIT REASON ANALYSIS ===")
    print(exit_summary)

    coin_summary = analyze_by_coin(df)

    print("\n=== TOP PROFITABLE COINS ===")
    print(coin_summary.head(10))

    worst_coins = coin_summary.sort_values(by="total_profit_usdt", ascending=True)

    print("\n=== WORST COINS ===")
    print(worst_coins.head(10))

    save_results_to_excel(
        df=df,
        metrics=metrics,
        exit_summary=exit_summary,
        coin_summary=coin_summary,
        output_file="test86_analysis.xlsx"
    )

if __name__ == "__main__":
    main()