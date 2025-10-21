# Equal Weighted S&P 500 Index

The Equal Weighted S&P 500 Index program is a Python-based tool that builds  
a simplified, equal-weight version of the S&P 500 index.  
Unlike the traditional market-cap weighted index, this model allocates  
the same dollar amount to every company, regardless of its size,  
creating a more balanced representation of the market.

The script reads a list of S&P 500 stock tickers from a CSV file and retrieves  
each stock’s live price and market capitalization using the Finnhub API.  
It then asks the user to input the total value of their investment portfolio,  
calculates how much capital to assign to each company,  
and determines the **number of shares to buy** per stock.  

Finally, the program exports the results into a clean, formatted Excel spreadsheet  
(`recommended trades.xlsx`) showing:

- Ticker symbol  
- Stock price  
- Market capitalization  
- Recommended number of shares to buy

This project is my practical introduction to financial data automation using Python —  
combining data collection, calculations, and report generation in one workflow.  
