# Trading Analytics Pipeline

This project is a prototype script designed for internal team use when working with trading data.

The main goal is to automate the processing of CSV trade logs, perform basic data cleaning, calculate key metrics, and generate a structured Excel report for further analysis.

## Functionality

The script performs the following steps:

- loading trading data from a CSV file (tab-separated)
- initial data inspection
- conversion of date and numeric fields
- calculation of trade duration
- computation of aggregated metrics
- analysis of trade exit reasons (ExitReason)
- performance analysis by coins
- export of results to a formatted Excel file

## Project Structure

```text
trading-analytics-pipeline/
├── main.py                # main analysis script
├── test86.csv             # sample input data
├── test86_analysis.xlsx   # sample output file
├── requirements.txt       # project dependencies
├── README.md              # project documentation
└── .gitignore             # Git exclusions
```

## Input Data

The CSV file is expected to contain trade logs with the following key fields:

- Coin
- TradeID
- OpenTime
- CloseTime
- Profit%
- ProfitUSDT
- BuyPrice
- SellPrice
- ExitReason

Delimiter: tab (`\t`)

## Output Data

After execution, the script generates an Excel file with multiple sheets:

- **cleaned_data** — cleaned and prepared dataset
- **summary_metrics** — aggregated performance metrics
- **exit_analysis** — analysis by exit reasons
- **coin_analysis** — performance by coins

The Excel file is automatically formatted:
- column width auto-adjustment
- header row freeze
- filters enabled

## Technologies Used

- Python
- pandas
- openpyxl

## Installation and Usage

1. Install dependencies:
```bash
  pip install -r requirements.txt
```

2. Make sure the input CSV file is placed in the project directory

3. If needed, update the file path in `main.py`:

```python
file_path = "test86.csv"
```
4. Run the script:
```bash
  python main.py
```
## Purpose

The script can be used as a baseline tool for:

- quick analysis of trading strategy performance
- identifying weak points (stop loss, timeout, trade duration)
- comparing performance across assets
- preparing data for further analysis

## Note

Files `test86.csv` and `test86_analysis.xlsx` are included as examples of input and output structure and can be replaced with actual working data.


