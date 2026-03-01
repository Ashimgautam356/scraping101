import requests
import pandas as pd
from openpyxl import Workbook
import os

# i am using a static url right now for the small use case , it can be dynamic and we can scrape the whole site , 
# after that we have to clean the data.

BASE_URL = "https://www.daraz.com.np/mobile-surface-screen-protectors/"

params = {
    "ajax": "true",
    "isFirstRequest": "true",
    "page": 1,
    "q": "phone"
}

headers = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/json"
}

excel_file = "products.xlsx"
write_headers = not os.path.exists(excel_file)

# If file doesn't exist, create a new workbook
if write_headers:
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(["name", "price", "original_price", "discount"])  # header row
    wb.save(excel_file)

# Load workbook to append new rows
from openpyxl import load_workbook
wb = load_workbook(excel_file)
ws = wb.active

response = requests.get(BASE_URL, params=params, headers=headers)
data = response.json()
products = data["mods"]["listItems"]

for item in products:

    ws.append([
        item.get("name"),
        item.get("price"),
        item.get("originalPrice"),
        item.get("discount")
    ])

# Save the workbook after appending all items
wb.save(excel_file)