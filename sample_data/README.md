# Demonstration data

All records, instruments, transaction identifiers, prices, balances and exchange rates in this directory are synthetic. The fixed exchange rate of 1.20 USD per EUR is for testing only and is not an actual ECB historical rate.

Copy the five input files to the project root (next to portfolio_analyzer.py). Set the Freedom24 cash balance to 0.00 EUR and Trading 212 cash balance to 10.00 EUR, then run the analyzer from that directory.

Expected results:
- Freedom24 net contributed capital: -100 EUR; financial result: +100 EUR.
- Trading 212 net contributed capital: 5,100 EUR; financial result: +400 EUR.
- Combined net contributed capital: 5,000 EUR.
- Investment market value: 5,490 EUR; available cash: 10 EUR.
- Total asset value: 5,500 EUR.
- Capital gain: +500 EUR (+10% simple capital gain ratio).
- Capital reconciliation difference: 0.00 EUR.
