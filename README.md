# Investment portfolio analyzer

I built this Python tool to track one portfolio across Freedom24 and Trading 212. The two brokers export different transaction formats. The script normalizes both histories, values USD transactions in EUR and checks whether the profit calculated from transactions agrees with the change in total assets.

## What the demo shows

| Synthetic portfolio | EUR |
|---|---:|
| Net contributions | 5,000.00 |
| Market value of positions | 5,490.00 |
| Available cash | 10.00 |
| Total assets | 5,500.00 |
| Gain from assets minus contributions | +500.00 |
| Gain from broker results (100 + 400) | +500.00 |
| Reconciliation difference | 0.00 |

The simple gain ratio is **10%**. It does not account for the timing of deposits and withdrawals. The [full terminal report](docs/demo-output.md) is in Lithuanian.

## Quick start

Tested with Python 3.12. Use Python 3.11 or newer in a virtual environment.

```bash
python -m pip install -r requirements.txt
python portfolio_analyzer.py
python -m unittest -v
```

The default demo copies [synthetic data](sample_data/) into a temporary directory, uses a fixed USD rate and removes the outputs on exit. It makes no network requests.

## Data flow

1. Read Freedom24 trades and account movements from XLSX and Trading 212 activity and holdings from CSV.
2. Convert USD amounts using the transaction date or the most recent available rate within the previous seven days.
3. Calculate weighted average cost, realized and unrealized gains, dividends, commissions and portfolio weights.
4. Reconstruct Freedom24 EUR and USD balances and display them separately from manually supplied cash. Compare asset-based gains with transaction-based results.

## Live exchange rates with local broker files

Run from a separate private working directory containing the four broker files below. The example uses illustrative cash balances. Supply both actual balances in EUR for the snapshot date. The script writes or replaces `bendri_sandoriai.csv`, `f24_keitimai.csv` and the ECB cache in the working directory.

```bash
python /path/to/portfolio_analyzer.py --live --f24-cash 0 --t212-cash 10
```

| File | Role |
|---|---|
| f24_sandoriai.xlsx | Freedom24 trades and currency exchanges |
| f24_operacijos.xlsx | Freedom24 account movements |
| t212_operacijos.csv | Trading 212 account activity |
| t212_portfelis.csv | Trading 212 position snapshot |

The ECB module requests daily USD per EUR rates from 2024-07-25 through today. It checks column names and requires positive finite rates before saving `ecb_kursai_cache.csv`. After three failed HTTP attempts it reads the local cache. A malformed successful response stops the run. The offline tests simulate API responses and network failures.

## Limitations

- Broker APIs are planned. Current imports depend on the supplied file layouts.
- For a verified commission-free USD trade, pass `--zero-fee-usd TRADE_ID` once per exception. Keep real identifiers, statements and generated reports private.
- A zero demo discrepancy applies to the example only. Check both validation sections and the reported currency balances on new inputs.
- The model assumes a zero closing USD balance and uses a simple gain ratio. It is intended for portfolio analysis.
