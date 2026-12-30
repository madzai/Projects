### 1
Export symbols from MT5 (csv file)

### 2
Keep only the Symbols column in the csv file (as in mt5_symbols.csv)
Remove .us from for each, e.g. AAPL for AAPL.US

### 3
Run list_mt5_tv & copy the results -> save into a text file
```
python list_mt5_tv.py
``` 

### 4
- Import this text file in TradingView
- Choose Import List in when selecting watchlist in TV
