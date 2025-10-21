import numpy
print(numpy.__version__)
import pandas as pd
import requests
import xlsxwriter
import math

import warnings
warnings.filterwarnings("ignore", category=FutureWarning)

stocks = pd.read_csv(r"C:\Users\vikra\OneDrive\Desktop\Python Trading Programs\S&P500_EqualWeighted_Index\sp_500_stocks.csv")
print(type(stocks))
print(stocks)

from my_secrets import API_KEY

symbol = "AAPL"
api_url = "https://finnhub.io/api/v1"


#getting live quote (price)
quote_url = f"{api_url}/quote"
quote_params = {"symbol": symbol, "token": API_KEY}
quote = requests.get(quote_url, params = quote_params).json()

#getting company profile (market capitalization and name)
metric_url = f"{api_url}/stock/metric"
metric_params = {"symbol": symbol, "token": API_KEY}
metric = requests.get(metric_url, params = metric_params).json()

market_cap = metric.get("metric", {}).get("marketCapitalization", "N/A")

# Display results
print(f"Symbol: {symbol}")
print(f"Current Price: ${quote['c']}")
print(f"Market Cap: ${market_cap/1000} Billion")


# Making a Pandas DataFrame -- ticker, price, market cap, number of shares to buy

my_columns = ["Ticker", "Stock Price", "Market Capitalization (Millions)", "Number of Shares to Buy"]
final_dataframe = pd.DataFrame(columns = my_columns)

new_row = pd.Series(
        [symbol, quote['c'], market_cap, "N/A" ], index = my_columns
    )

final_dataframe = pd.concat([final_dataframe, pd.DataFrame([new_row])], ignore_index = True)

#Looping through all the stocks, this uses individual API calls for each stock

final_dataframe = pd.DataFrame(columns = my_columns)

for stock in stocks["Ticker"]:
    symbol = stock 

    #getting live quote (price)
    quote_url = f"{api_url}/quote"
    quote_params = {"symbol": symbol, "token": API_KEY}
    quote = requests.get(quote_url, params = quote_params).json()

    #getting company profile (market capitalization and name)
    metric_url = f"{api_url}/stock/metric"
    metric_params = {"symbol": symbol, "token": API_KEY}
    metric = requests.get(metric_url, params = metric_params).json()

    market_cap = metric.get("metric", {}).get("marketCapitalization", "N/A")

    new_row = pd.Series(
            [symbol, quote['c'], market_cap, "N/A" ], index = my_columns
        )

    final_dataframe = pd.concat([final_dataframe, pd.DataFrame([new_row])], ignore_index = True)


print(final_dataframe)

# #Using batch API calls to get data

# def chunks(lst, n):
#     for i in range(0, len(lst), n):
#         yield lst[i:i + n]

# symbol_groups = list(chunks(stocks["Ticker"], 100))
# symbol_strings = []

# for i in range(0, len(symbol_groups)):
#     symbol_strings.append(",".join(symbol_groups[i]))
#     print(symbol_strings[i])

# final_dataframe = pd.DataFrame(columns = my_columns)

# for symbol_string in symbol_strings:
#     batch_api_call_url = f""


#Calculating the number of shares

portfolio_size = input("Enter the value of your portfolio: ")

try:
    val = float(portfolio_size) 
except ValueError:
    print("That's not a number! \n Please try again: ")
    portfolio_size = input("Enter the value of your portfolio: ")
    val = float(portfolio_size)

position_size = val/len(final_dataframe.index)

for i in range(0, len(final_dataframe.index)):
    
    price = final_dataframe.loc[i, "Stock Price"]

    if price == 0 or price == "N/A" or pd.isna(price):
        final_dataframe.loc[i, "Number of Shares to Buy"] = 0
    else:
        final_dataframe.loc[i, "Number of Shares to Buy"] = math.floor(position_size / price)

print(final_dataframe)

#Logic for getting number of shares
## number_of_apple_shares = position_size/500
## print(math.floor(number_of_apple_shares))

#Exporting to xlsx file 

writer =pd.ExcelWriter("recommended trades.xlsx", engine = "xlsxwriter")
final_dataframe.to_excel(writer, "Recommended Trades", index = False)  

background_color = "#000000"
font_color = "#ffffff"

string_format = writer.book.add_format(
    {
        "font_color" : font_color,
        "bg_color" : background_color,
        "border" : 1 
    }
)

dollar_format = writer.book.add_format(
    {
        "num_format" : "$0.00",
        "font_color" : font_color,
        "bg_color" : background_color,
        "border" : 1 
    }
)

integer_format = writer.book.add_format(
    {
        "num_format" : "0",
        "font_color" : font_color,
        "bg_color" : background_color,
        "border" : 1 
    }
)

# writer.sheets["Recommended Trades"].set_column("A:A", 18, string_format)
# writer.sheets["Recommended Trades"].set_column("B:B", 18, string_format)
# writer.sheets["Recommended Trades"].set_column("C:C", 18, string_format)
# writer.sheets["Recommended Trades"].set_column("D:D", 18, string_format)

# writer.sheets["Recommended Trades"].write("A1", "Ticker", string_format)
# writer.sheets["Recommended Trades"].write("B1", "Ticker", dollar_format)
# writer.sheets["Recommended Trades"].write("c1", "Ticker", dollar_format)
# writer.sheets["Recommended Trades"].write("D1", "Ticker", integer_format)

# writer.close()
column_formats = {
    "A" : ["Ticker", string_format], 
    "B" : ["Stock Price", dollar_format],
    "C" : ["Market Capitalization", dollar_format], 
    "D" : ["Number of Shares to Buy", integer_format]
}

for column in column_formats.keys():
    writer.sheets["Recommended Trades"].set_column(f"{column}:{column}", 18, column_formats[column][1])
    writer.sheets["Recommended Trades"].write(f"{column}1", column_formats[column][0], column_formats[column][1])

writer.close()