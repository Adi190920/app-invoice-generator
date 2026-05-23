#!/usr/bin/env python3
"""
Invoice CSV Generator

Generates invoices (CSV) from an items CSV and parameters.

Output columns:
Invoice Number,Date,State,Item Name,Unit,Qty,Rate,Amt,Tax Type,Tax Rate,IGST,CGST,SGST,Round-off

Usage example:
python3 invoice_generator.py \
  --items items.csv \
  --num 50 \
  --prefix INV \
  --state "Maharashtra" \
  --interstate false \
  --start 2025-10-01 \
  --end 2025-10-31 \
  --offdays 2025-10-02,2025-10-15 \
  --perday 5 \
  --output invoices.csv

Items CSV expected header (exact):
Item Name,Unit,Qty,Rate,Amount,GST Rate

If Amount is empty the script uses Qty * Rate.

Round-off calculation: rounded_total - actual_total (rounded to 2 decimals in file)
When sale is inter-state, tax goes to IGST; otherwise split equally between CGST and SGST.

"""
from __future__ import annotations
import csv
import argparse
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, getcontext
from typing import List, Dict
import pandas as pd
import sys
import os
from collections import Counter
import random
# set decimal precision high enough for intermediate calculations
getcontext().prec = 9

DATE_FMT = "%Y-%m-%d"

CSV_HEADER = [
    "Invoice Number",
    "Date",
    # "State",
    "Item Name",   
    "Qty" ,
    "Rate",
    "Amt",
    "Tax Type",
    "Tax Rate",
    "IGST",
    "CGST",
    "SGST",
]


def read_items_csv(path: str) -> List[Dict]:
    """Read items CSV. Expect headers: Item Name,Unit,Qty,Rate,Amount,GST Rate"""
    items = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        # Read Excel file into a DataFrame
        df = pd.read_excel(path)  # dtype=str to keep all as strings
        print(path)
        
        # Drop completely empty rows
        df.dropna(how='all', inplace=True)
        
        # Convert DataFrame to list of dictionaries
        data_list = df.to_dict(orient='records')

    return df

def ymd(d: datetime) -> str:
    return d.strftime(DATE_FMT)


def generate_invoice(items, target):
    result = {}

    def backtrack(remaining):
        if -5 < remaining < 5:
            return True

        shuffled_items = items[:]
        random.shuffle(shuffled_items)

        for item in shuffled_items:
            tax = (Decimal(item['Rate']) * (Decimal(item['GST Rate']) / Decimal('100'))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)            
            if Decimal(item['Rate'])+tax <= remaining:                
                max_qty = Decimal(remaining) // (Decimal(item['Rate'])+tax)
                if max_qty > item['Quantity']:
                    max_qty = item['Quantity']
                if max_qty > 0:
                    qty = random.randint(1, max_qty)
                else:
                    continue
                if item['Description of Goods'] in result:
                    result[item['Description of Goods']]['Quantity'] += qty
                else:
                    result[item['Description of Goods']] = {"Description of Goods": item['Description of Goods'], "Quantity": qty, "Rate": item['Rate'], "GST Rate": item['GST Rate']}
                # result.append({"Description of Goods": item['Description of Goods'], "Quantity": qty, "Rate": item['Rate'], "GST Rate": item['GST Rate']})
                item['Quantity'] -= qty
                if backtrack(Decimal(remaining) - qty * (Decimal(item['Rate'])+tax)):
                    return True

                result[item['Description of Goods']]["Quantity"] -= qty
                if result[item['Description of Goods']]['Quantity'] == 0:
                    del result[item['Description of Goods']]

        return False

    if backtrack(target):
        return result
    return {}


def generate_invoices(
    input_path: str,
    items: List[Dict],
    amountList: List,
    num_invoices: int,
    prefix: str,
    start_inv_num: int,
    end_inv_num: int,
) -> List[Dict]:
    """Generate invoice objects. Each invoice contains items (copy) and metadata."""
    invoices = []
    inv_no = start_inv_num
    invoices_today = 0
    print("Generating invoices")    
    zeroQuantities = set()
    # We'll iterate until we produce required number or run out of date range
    # quantities = read_excel_to_list_of_dicts(input_path, sum(amountList['Credit']), 0)
    for idx, amount in enumerate(amountList['Credit']):
        
        invoice = generate_invoice(items, amount) 
        invoices.append({
            'invoice_number': f"{prefix}-{str(inv_no).zfill(4)}",
            'date': amountList['Date'][idx],
            'items': invoice.values(),
            'total': amount,
        })
        inv_no = int(inv_no) + 1
    print("Invoices Generated")
    return invoices



def write_csv(invoices: List[Dict], out_path: str, tax_type: str):
    print("Writing Invoices")
    with open(out_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(CSV_HEADER)
        for inv in invoices:
            inv['is_interstate'] = False
            # # tax_type = 'IGST' if inv['is_interstate'] else 'CGST+SGST'
            date_str = ymd(inv['date'])
            for it in inv['items']:
                base = Decimal(it['Rate']) * it['Quantity']
                gst_rate = Decimal(it['GST Rate'])
                tax_amount = (base * (gst_rate / Decimal('100'))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
                if inv['is_interstate']:
                    igst = tax_amount
                    cgst = Decimal('0.00')
                    sgst = Decimal('0.00')
                else:
                    # split equally
                    half = (tax_amount / Decimal('2')).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
                    cgst = half
                    sgst = half
                    igst = Decimal('0.00')

                row = [
                    inv['invoice_number'],
                    date_str,
                    # inv['state'],
                    it['Description of Goods'],
                    it['Quantity'],
                    format_decimal(it['Rate']),
                    base,
                    tax_type,
                    format_decimal(gst_rate),
                    format_decimal(igst),
                    format_decimal(cgst),
                    format_decimal(sgst),
                ]
                writer.writerow(row)


def format_decimal(d: Decimal) -> str:
    # Ensure two decimal places for monetary fields; quantities can be integer or decimal
    if isinstance(d, Decimal):
        return f"{d.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):f}"
    else:
        return str(d)


def mainEcustomer(input_path: str, ecustomer_path: str, prefix: str, csv_file: str, taxtype: str, start_inv_num, end_inv_num, num):
    
    # args = p.parse_args()
    
    items = read_items_csv(input_path).to_dict(orient='records')
    amountList = read_items_csv(ecustomer_path).to_dict(orient='list')
    print("Read Input File") 
    
    invoices = generate_invoices(input_path, items, amountList, int(num), str(prefix), start_inv_num, end_inv_num)
    # print(invoices)
    write_csv(invoices, csv_file, taxtype)
    # print(f"Wrote {len(invoices)} invoices to {csv_file}")


if __name__ == '__main__':
    mainEcustomer("Input Data_29.12.2025.xlsx", "ecustomer.xlsx", "WH\/", "invoices.csv","Loc", 1, 140, 140)
