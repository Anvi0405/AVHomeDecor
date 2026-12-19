# AV Home Decor –AI-Driven Inventory & Sales Intelligence Platform

## How to run (every time)
1. Open the folder that contains `app.py` in VS Code (File -> Open Folder).
2. Terminal -> New Terminal, then:   python app.py
3. The browser opens by itself (or open the address printed in the terminal, usually http://127.0.0.1:5000).
4. Sign in: owner name  Anvi   password  anvi$0405

First time on a new laptop only:   python -m pip install -r requirements.txt

## Which file runs first?
ONLY app.py. It loads store.py and ml.py by itself. Never run store.py or ml.py directly.

## Files
app.py            web server, login, all page/API addresses
store.py          reads item.xlsx + Bills.xlsx, writes data/inventory.xlsx
ml.py             hero score, K-Means, forecast, alerts, item recognition, chat
templates/        login.html, app.html (dashboard), labels.html (barcode labels)
static/           style.css, app.js, living-room.jpg
data/             item.xlsx (stock), Bills.xlsx (sales history), inventory.xlsx (master, created on first run)

See PROJECT_REPORT_NOTES.md for the architecture and ML description.

## Excel files are updated automatically
data/inventory.xlsx (master), data/item.xlsx (stock quantities) and data/Bills.xlsx (new sales in sheets 'App sales <Mon yy>') are all updated
after every sale, and again each time the website starts or stops. Backups are kept in data/backup. Keep the Excel files CLOSED while the website runs.
If you edit item.xlsx by hand, bring the change in with Excel & data -> Import files (otherwise the website overwrites it).

## Importing files
Excel & data -> Import files: stock file (item.xlsx) in the FIRST box, Bills file (sheets named by month) in the SECOND box.
The app refuses a file in the wrong box and changes nothing. Every import saves a backup in data/backup first.
