# Multi-Broker Investment Portfolio Analyzer

## Project Overview

A Python-based investment portfolio analysis tool designed
to consolidate and analyze historical financial data from
Freedom24 and Trading 212.

The project was developed to solve a real-world problem:
maintaining a consistent investment performance overview
across multiple brokers, even after transferring investments
between platforms.

The application processes transaction history, calculates
financial performance, analyzes investment costs, and
validates the accuracy of financial calculations.

The main objective is to transform fragmented broker data
into a structured, transparent, and understandable
financial report.

## Features

### Data Processing
- Import transaction data from Freedom24 and Trading 212.
- Process CSV and Excel files.
- Normalize and consolidate broker transaction history.
- Convert historical USD transactions to EUR using ECB exchange rates.
- Export consolidated transaction data to CSV.

### Portfolio Analysis
- Calculate weighted average acquisition costs.
- Track open and closed investment positions.
- Calculate realized and unrealized profit and loss.
- Calculate current market value and portfolio allocation.
- Compare calculated acquisition costs with broker-reported values.

### Financial Analysis
- Analyze dividends and dividend withholding taxes.
- Track trading commissions and other fees.
- Estimate currency conversion costs against ECB rates.
- Calculate cashback, interest, and currency holding results.
- Track deposits, withdrawals, and card transactions.
- Calculate individual broker and combined financial performance.

### Data Validation
- Detect missing financial values.
- Validate transaction cash flows.
- Reconcile realized profit and loss.
- Verify portfolio allocation and acquisition costs.
- Reconcile financial results using two calculation methods.

## Technologies

- **Python 3.14** - core application logic and financial calculations.
- **CSV** - transaction data processing and consolidated data export.
- **Excel (XLSX)** - Freedom24 financial data import.
- **ECB Exchange Rates** - historical currency conversion.
- **VS Code** - development and debugging environment.
- **Markdown** - project documentation.

## Data Pipeline

```mermaid
flowchart TD
    A[Freedom24 Excel Files] --> D[Data Import]
    B[Trading 212 CSV Files] --> D
    C[ECB Exchange Rates] --> E[Currency Conversion]
    D --> F[Data Normalization]
    F --> E
    E --> G[Consolidated Transactions]
    G --> H[Financial Calculations]
    G --> I[CSV Export]
    H --> J[Data Validation]
    J --> K[Final Financial Report]

    
```

## Financial Calculations

The application uses the weighted average cost method
to calculate investment acquisition costs.

### Realized Profit and Loss

Realized P/L = Sale proceeds - Acquisition cost - Selling commissions

### Unrealized Profit and Loss

Unrealized P/L = Current market value - Remaining acquisition cost

### Net Contributed Capital

Net capital = Deposits - Withdrawals - Card spending
- ATM withdrawals + Card refunds

### Total Asset Value

Total asset value = Investment market value + Available cash

### Total Capital Gain

Capital gain = Total asset value - Net contributed capital

### Capital Gain Percentage

Capital gain (%) = (Capital gain / Net contributed capital) * 100

This percentage represents a simple capital gain ratio.
It is not an annualized, time-weighted, or money-weighted
rate of return.

## Data Validation

The application includes multiple validation mechanisms
to verify data integrity and financial consistency.

| Validation Check | Purpose |
|---|---|
| Missing EUR values | Detect missing currency conversions |
| Missing commissions | Detect missing commission values |
| Cash flow validation | Verify transaction cash flow consistency |
| Realized P/L reconciliation | Compare realized profit calculations |
| Portfolio allocation | Verify that portfolio weights total 100% |
| Acquisition cost validation | Compare calculated and broker-reported costs |
| Capital reconciliation | Compare asset-based and transaction-based results |

### Validation Results

All standard data validation checks passed during testing
with historical broker data.

A minor capital reconciliation discrepancy of EUR 0.08
was detected. Its exact source has not yet been confirmed.

The application reports discrepancies instead of silently
adjusting financial results.

## Example Output

The following example demonstrates the financial report
structure using illustrative financial data.

```text
==================================================
CAPITAL MOVEMENT
==================================================
Freedom24 net capital:                -100.00 EUR
Trading 212 net capital:              5100.00 EUR
Total net contributed capital:        5000.00 EUR

==================================================
CURRENT ASSET VALUE
==================================================
Investment market value:              5490.00 EUR
Available cash:                         10.00 EUR
Total asset value:                    5500.00 EUR

==================================================
FINANCIAL PERFORMANCE
==================================================
Freedom24 financial result:            +100.00 EUR
Trading 212 financial result:          +400.00 EUR
Total capital gain:                    +500.00 EUR
Capital gain percentage:                +10.00 %

==================================================
CAPITAL VALIDATION
==================================================
Asset-based financial result:          +500.00 EUR
Transaction-based financial result:    +500.00 EUR
Reconciliation difference:                0.00 EUR
```

The application also provides detailed reports on:

- Open investment positions.
- Closed investment positions.
- Realized and unrealized profit and loss.
- Dividend income and withholding taxes.
- Trading commissions and currency conversion costs.
- Portfolio allocation and data validation.

All figures in this example are illustrative.
Report labels have been translated into English for documentation.

## Installation & Usage

### Requirements

- Python 3.14
- openpyxl

Install the required external library:

```bash
pip install openpyxl
```

### Required Input Files

| File | Description |
|---|---|
| f24_sandoriai.xlsx | Freedom24 transaction history |
| f24_operacijos.xlsx | Freedom24 account operations |
| t212_operacijos.csv | Trading 212 transaction and account history |
| t212_portfelis.csv | Trading 212 portfolio snapshot |
| ecb_kursai.csv | Historical ECB exchange rates |

### Running the Application

To test the application without personal financial data,
use the synthetic demonstration files in the `sample_data` directory.

1. Copy the CSV and XLSX files from `sample_data` into the project root.
2. Run the application:

```bash
python portfolio_analyzer.py
```

Alternatively, run the script directly through VS Code.

The expected demonstration results are:

- Net contributed capital: EUR 5,000
- Total asset value: EUR 5,500
- Capital gain: EUR 500 (10%)
- Capital reconciliation difference: EUR 0.00

All demonstration transactions, instruments and exchange
rates are synthetic.

To analyze personal investments, replace the input files
with your own broker exports and update the cash balances.

```

### Generated Output

The application generates a detailed financial report
in the terminal and exports consolidated transaction
data to CSV.

### Data Privacy

Personal broker statements and financial records are
not intended to be included in the public repository.

#

## Known Limitations

- Currently supports Freedom24 and Trading 212 export formats.
- Input files must be downloaded and updated manually.
- Broker cash balances require manual updates.
- Historical currency conversion currently supports EUR and USD.
- Market values depend on the latest imported portfolio snapshot.
- Acquisition costs are calculated using the weighted average
  cost method rather than FIFO.
- Capital gain percentage does not account for the timing
  of deposits and withdrawals.
- Currency holding calculations assume a zero final USD balance.
- A minor capital reconciliation discrepancy of EUR 0.08
  remains unresolved in the tested dataset.
- Changes to broker export formats may require code adjustments.

The application is intended for personal investment analysis
and is not designed for official tax reporting.

## Future Improvements

- Automated market price retrieval through financial APIs.
- Automated ECB exchange rate updates.
- Money-weighted return calculations using XIRR.
- Support for additional brokers and currencies.
- External configuration files for application settings.
- Improved error handling and automated unit testing.
- Database integration for historical financial data.
- Interactive financial dashboard.
- AI-powered portfolio reporting and analysis.
