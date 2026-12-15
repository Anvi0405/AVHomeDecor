# Project report notes – AV Home Decor Smart Sales Assistant

## 1. Problem
A small shop owner records every sale by hand in Excel. This system lets the owner type an item code (or name / article number),
updates the stock and sales Excel file automatically, and uses machine learning on past sales to show hero products,
slow movers, next-month demand and reorder alerts.

## 2. Architecture (three layers)
    Browser  (templates/*.html + static/app.js + static/style.css)      <- what the owner sees
        |  HTTP requests (JSON)
    app.py   (Flask web server: login, pages, API)                      <- controller
        |-- store.py  (Excel reading / writing)                         <- data layer
        |-- ml.py     (analytics and machine learning)                  <- intelligence layer
        |
    data/inventory.xlsx  (master workbook: sheets Items, Sales)         <- database

Run order: python app.py  ->  imports store.py and ml.py  ->  store.load() reads Excel  ->  server starts  ->  browser opens.

## 3. Data
- item.xlsx  : 4 sheets (Handicraft, LR, Throw, Bedsheets). Columns: Description, Article No., Quantity, Rate. -> Items sheet, each product gets a code (HC-0001, BS-0054 ...). Article No. is kept exactly as written.
- Bills.xlsx : sales history, one sheet per month, several blocks per sheet. Columns: Description, Article No., Quantity, Rate. -> Sales sheet (Source = history). Dates are read from the sheet where present, otherwise the sheet's month is used.
- Products in the history that are not in the current stock list get codes H-0001... and are shown as "not in stock list".

## 3b. Write-back to the original Excel files
After every change (and once at start-up and once when the website stops) store.py also updates the original files:
- item.xlsx : the Quantity cells are changed in place (formulas and layout stay). Items added inside the app go to a sheet "App items".
- Bills.xlsx: sales recorded in the app are written to one sheet per month, "App sales Dec 26", in the same Description / Article No. / Quantity / Rate / Amount layout. Existing sheets are never edited.
- A backup of each file is saved in data/backup once per session (last 5 kept). Writing runs in a background thread and uses a temp file, so a
  file that is open in Excel only causes a warning and an automatic retry. The master file data/inventory.xlsx always stays the source of truth.

## 4. Main flows
Sale:  owner types code -> /api/sell -> store.sell() reduces stock, appends a Sales row, saves inventory.xlsx -> screen refreshes.
Excel edit by hand: store.refresh_if_changed() compares the file time on every request and reloads automatically.
Dashboard: /api/analytics -> ml.analyse(items, sales) -> JSON -> Chart.js and tables.

## 5. Machine-learning techniques (ml.py)
1. Hero score: percentile rank of units (45%), sales value (30%) and last-60-day units (25%), scaled 0-100.
2. K-Means clustering (k = 3, scikit-learn) on standardised log(units), log(sales), recent units and months since last sale
   -> Best Seller / Average / Slow Mover. Clusters are named by their average score.
3. Demand forecasting: weighted linear regression (LinearRegression with exponential sample weights) on the last 12 months of
   month-wise units per product; falls back to the monthly average for products with little history.
4. Item recognition: TF-IDF character n-grams (2-4) + cosine similarity over code, description, article number and category.
5. Reorder alerts: stock divided by forecast daily demand (cover days). < 7 days Critical, < 14 days Low, 0 stock Out of stock.
6. Chat assistant: keyword intent matching over the same analytics (works offline).

## 6. Technologies
Python 3, Flask, pandas, scikit-learn, openpyxl, HTML/CSS/JavaScript, Chart.js.

## 7. Limitations / future work
Profit is not available for the history (no cost price in Bills.xlsx). Forecasts improve as more sales are recorded.
Single owner login. Runs on one computer. Future: barcode scanner, multi-user, cloud database, GST bills.
