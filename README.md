# Excel VBA Trade Report (AI-assisted)

One-click Excel VBA macro that turns a Binance futures trade-history CSV into a monthly performance report with a chart.

![Report screenshot](report.png)

## What it does

Click **Run Report** → pick a CSV → the macro:

1. **Imports** the CSV into the `Data` sheet (`ImportCSV`).
2. **Cleans** the data (`CleanData`):
   - finds every column by its header name, so a change in column order does not break it
   - converts text fees such as `0.0163533USDT` to numbers and flags any fee not paid in USDT
   - labels each row LONG or SHORT (see *Definitions*)
   - adds the trade month
3. **Summarises** by month × side (`BuildSummary`): closing fills, wins, win rate, gross PnL, fees, net PnL.
4. **Charts** net PnL by month for long vs short (`BuildChart`).
5. **Matches round trips** per symbol (`BuildRoundTrips`) so opening and closing fees belong to the same trade, then summarises by **close month**.

Every summary step **reconciles its totals with the raw data** and reports `OK` or `MISMATCH`.

## Definitions

- **Long/short (one-way mode):** Realized Profit = 0 means an opening fill, and its side follows Side (BUY = long, SELL = short). Realized Profit ≠ 0 means a closing fill, and its side is the opposite of Side (SELL closes a long, BUY closes a short).
- **Round trip:** the per-symbol net quantity leaves 0 and returns to 0. An order that flips the position (e.g. long 1 → short 2) is split: realised PnL goes to the closing part, and the fee is shared in proportion to quantity.
- **Month:** row view uses the fill's month; round-trip view uses the **close** month.
- **Win:** row view counts a closing fill with gross PnL > 0; round-trip view counts a trip with net PnL (after fees) > 0.

## Limitations

- Assumes Binance **one-way mode**. Hedge mode would need the Position Side column.
- A closing fill with exactly 0 realised PnL would be read as an opening fill.
- Closes of positions opened before the file's first date cannot be matched. They are counted separately as "orphan rows" and included in the reconciliation.
- The sample file is synthetic. No real account data is included.

## How to run

1. Download `TradeReport.bas` and `sample_binance_trades.csv`.
2. In Excel, create a macro-enabled workbook (`.xlsm`) with two sheets: `Report` and `Data`.
3. Open the VBA editor (Alt+F11), go to **File → Import File** and choose `TradeReport.bas`.
4. Run `RunAll` (or attach it to a button) and pick the CSV.

## How it was built

I wrote the logic and requirements, and used AI (Claude) to draft the VBA. I read and tested every procedure on my own bot's trade history, then fixed the issues I found: Thai text not showing in the VBA editor, hard-coded column letters, and fees that needed matching across months.
