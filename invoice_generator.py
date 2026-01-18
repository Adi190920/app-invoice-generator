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
    "State",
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


def closest_less(nums, target, quantities):
    nums = [n for index, n in enumerate(nums) if n < target and quantities[index] > 0]  # keep only < target
    if not nums:
        return None  # no valid value found
    return max(nums)  # the largest among remaining will be closest but less

def find_combinations_multi(rates, target, quantities):
    results = []
    while sum(results) < target:
        closest = closest_less(rates, target - sum(results), quantities)
        if not closest or closest <= 0:
            break
        results.append(closest)
    return results
        
def generateSum(rates, quantities, target):
    total = 0

    while total < target:
        rateSum = sum(rates)
        minQuatity = min(q for q in quantities if q > 0)
        instantenousTotal = (minQuatity*rateSum)
        if total + instantenousTotal < target:
            total += instantenousTotal
            for index in range(len(quantities)):
                if quantities[index] == minQuatity:                
                    rates[index] = 0
            quantities = [i-minQuatity for i in quantities]
        elif total + rateSum < target:
            total += rateSum                        
            quantities = [i-1 for i in quantities]
        else:
            break
    ratesList = find_combinations_multi(rates, target-total, quantities)
    for rate in ratesList:
        quantities[rates.index(rate)] -= 1 
    for index in range(len(quantities)):
        if quantities[index] < 0:
            quantities[index] = 0
    # print(quantities)
    return quantities

    
def read_excel_to_list_of_dicts(file_path, total_sale, sheet_name=0):
    """
    Reads an Excel file and returns a list of dictionaries.
    Each dictionary represents a row with column headers as keys.
    
    :param file_path: Path to the Excel file (.xls or .xlsx)
    :param sheet_name: Sheet name or index (default: first sheet)
    :return: List of dictionaries
    """
    # try:
        # Validate file existence
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")
        
        # Read Excel file into a DataFrame
    df = pd.read_excel(file_path, sheet_name=sheet_name)  # dtype=str to keep all as strings
        
        # Drop completely empty rows
    df.dropna(how='all', inplace=True)
        
        # Convert DataFrame to list of dictionaries
    # data_list = df.to_dict(orient='records')
    df["gst_rate_times_rate"] = ((1+df["GST Rate"]/100)*df["Rate"]).round(2)
    finalRate = df["gst_rate_times_rate"].tolist()
    quantityList = df["Quantity"].tolist()
    print("Read QuantityList")
    print("Generating Sum")
        # print(df.dtypes)
    quantities = generateSum(finalRate, quantityList, total_sale)
    print("Sum Generated")
    for index in range(len(quantities)):
        quantities[index] = quantityList[index] - quantities[index]
    return quantities



def parse_offdays(s: str) -> set:
    if not s:
        return set()
    parts = [p.strip() for p in s.split(",") if p.strip()]
    return set(parts)


def read_items_csv(path: str) -> List[Dict]:
    """Read items CSV. Expect headers: Item Name,Unit,Qty,Rate,Amount,GST Rate"""
    items = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        
        # Read Excel file into a DataFrame
        df = pd.read_excel(path, sheet_name=0)  # dtype=str to keep all as strings
        
        # Drop completely empty rows
        df.dropna(how='all', inplace=True)
        
        # Convert DataFrame to list of dictionaries
        data_list = df.to_dict(orient='records')

    return data_list

def ymd(d: datetime) -> str:
    return d.strftime(DATE_FMT)


def daterange(start: datetime, end: datetime):
    cur = start
    while cur <= end:
        yield cur
        cur += timedelta(days=1)
        
def randomItemSelection(quantities: List[int], excluded, zeroQuantities):
    valid_numbers_set = set(range(0, len(quantities))) - excluded
    itemCount = -1
    index = -1
    while True:
        valid_numbers = list(valid_numbers_set - zeroQuantities)
        if len(valid_numbers) == 0:
            break
        index = random.choice(valid_numbers)
        if(quantities[index] > 0):
            itemCount = 1
            break
        else:
            zeroQuantities.add(index)    
    return index, itemCount

def generate_invoices(
    items: List[Dict],
    num_invoices: int,
    prefix: str,
    state: str,
    is_interstate: bool,
    start_date: datetime,
    end_date: datetime,
    offdays: set,
    per_day: int,
    per_day_amount: int,
    total_sale: int,
    quantities: List[int]
) -> List[Dict]:
    """Generate invoice objects. Each invoice contains items (copy) and metadata."""
    invoices = []
    inv_no = 1
    date_ptr = start_date
    invoices_today = 0
    print("Generating invoices")    
    zeroQuantities = set()
    # We'll iterate until we produce required number or run out of date range
    while inv_no <= num_invoices and date_ptr <= end_date:
        date_str = ymd(date_ptr)
        # print(date_str)
        if date_str in offdays:
            # skip off-day
            date_ptr += timedelta(days=1)
            invoices_today = 0
            continue
        if invoices_today >= per_day:
            date_ptr += timedelta(days=1)
            invoices_today = 0
            continue

        inv_items = {} # shallow copy each
        # compute total (base + tax) for invoice
        total = 0
        # total_base = Decimal('0')
        # create invoice
        # print(inv_no)
        excluded = set()
        
        while total <= per_day_amount:
            # print(total)
            # print(quantities)
                index, itemCount = randomItemSelection(quantities, excluded, zeroQuantities)
                if itemCount == -1:
                    break
            # for index, it in enumerate(items):
                # if int(quantities[index]) > 0:
                it = items[index]
                end = int(float(per_day_amount - total) // (float(it['Rate'])*2) ) + 1
                if end > quantities[index]:
                    itemCount = random.randint(1, quantities[index])
                else:
                    itemCount = random.randint(1, end)
                base = Decimal(it['Rate']) * itemCount
                tax = (base * (Decimal(it['GST Rate']) / Decimal('100'))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)            
                # total_base += base*itemCount
                total += base + tax            
                if total < per_day_amount:
                    excluded.add(index)                                            
                    if it['Description of Goods'] not in inv_items.keys():   
                        new_dict = dict(it)
                        new_dict['Quantity'] = itemCount
                        new_dict['Amount'] = base
                        inv_items[it['Description of Goods']] = new_dict
                    else:                            
                        inv_items[it['Description of Goods']]['Quantity'] += itemCount
                        inv_items[it['Description of Goods']]['Amount'] += base
                    quantities[index] = int(quantities[index]) - itemCount
                else:
                    # print(inv_no, total_base)
                    break       
                                
        # rounded total and round-off
        # rounded_total = total.quantize(Decimal('1'), rounding=ROUND_HALF_UP)
        # rounded_total = total.quantize(Decimal('1'), rounding=ROUND_HALF_UP)

        # rounded_total = total.quantize(Decimal('1'), rounding=ROUND_HALF_UP)        

        invoices.append({
            'invoice_number': f"{prefix}-{str(inv_no).zfill(4)}",
            'date': date_ptr,
            'state': state,
            'is_interstate': is_interstate,
            'items': inv_items,
            'total': total,
        })

        inv_no += 1
        invoices_today += 1
        # advance date if today's quota filled
        if invoices_today >= per_day:
            date_ptr += timedelta(days=1)
            invoices_today = 0
    # print(quantities)
    for index, quantity in enumerate(quantities):        
        i = 0
        while quantity > i:
            for invoice in invoices:  
                inv_items = invoice['items']
                if items[index]['Description of Goods'] not in inv_items.keys():
                    new_dict = dict(items[index])
                    new_dict['Quantity'] = 1  
                    new_dict['Amount'] = items[index]['Rate']
                    inv_items[items[index]['Description of Goods']] = new_dict 
                else:
                    inv_items[items[index]['Description of Goods']]['Quantity'] += 1
                    inv_items[items[index]['Description of Goods']]['Amount'] = (Decimal(inv_items[items[index]['Description of Goods']]['Quantity'])*Decimal(items[index]['Rate'])).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
                i += 1
                base = Decimal(items[index]['Rate'])
                tax = (base * (Decimal(items[index]['GST Rate']) * Decimal(inv_items[items[index]['Description of Goods']]['Quantity'])/ Decimal('100'))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)            
                invoice['total'] += base + tax
                if quantity < i:
                    break
    # print(invoices)
    # print(quantities)
    for invoice in invoices:
        invoice['items'] = invoice['items'].values()
    if len(invoices) < num_invoices:
        print(f"Warning: Could only schedule {len(invoices)} invoices between {ymd(start_date)} and {ymd(end_date)} respecting off-days and per-day limit.")
    print("Invoices Generated")
    return invoices



def write_csv(invoices: List[Dict], out_path: str, tax_type: str):
    print("Writing Invoices")
    with open(out_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(CSV_HEADER)
        for inv in invoices:
            # tax_type = 'IGST' if inv['is_interstate'] else 'CGST+SGST'
            date_str = ymd(inv['date'])
            for it in inv['items']:
                base = Decimal(it['Amount'])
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
                    inv['state'],
                    it['Description of Goods'],
                    it['Quantity'],
                    format_decimal(it['Rate']),
                    format_decimal(base),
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


def main(input_path: str, num: int, prefix: str, state: str, interstate: str, start, end, offdays, perday: int, per_day_amount: int, total_sale: int, csv_file: str, taxtype: str):
    # p = argparse.ArgumentParser(description="Invoice CSV generator")
    # p.add_argument('--items', required=True, help='Path to items CSV')
    # p.add_argument('--num', type=int, required=True, help='Number of invoices to generate')
    # p.add_argument('--prefix', default='INV', help='Invoice prefix')
    # p.add_argument('--state', default='Unknown', help='State of invoice')
    # p.add_argument('--interstate', type=str, default='false', help='true/false if sale is inter-state')
    # p.add_argument('--start', required=True, help='Start date (YYYY-MM-DD)')
    # p.add_argument('--end', required=True, help='End date (YYYY-MM-DD)')
    # p.add_argument('--offdays', default='', help='Comma separated off days YYYY-MM-DD,YYYY-MM-DD')
    # p.add_argument('--perday', type=int, default=5, help='Invoices per day')
    # p.add_argument('--perdayamount', type=int, default=5, help='Amount per invoice')
    # p.add_argument('--totalsale', type=int, default=5, help='Total Sale')
    # p.add_argument('--output', default='invoices.csv', help='Output CSV path')
    # p.add_argument('--taxtype', default='Loc', help='Tax type')
    
    # args = p.parse_args()
    
    items = read_items_csv(input_path)
    print("Read Input File")
    is_interstate = interstate.strip().lower() in ('1', 'true', 'yes', 'y')
    try:
        start_date = datetime.strptime(start, DATE_FMT)
        end_date = datetime.strptime(end, DATE_FMT)
    except ValueError:
        raise SystemExit('Start and End dates must be in YYYY-MM-DD format')
    off_days = parse_offdays(offdays)
    per_day = max(1, int(perday))
    
    # input validation
    # Total Days
    days = (end_date - start_date).day - len(off_days)
    if days * per_day < num:
        raise SystemExit('Average invoice per day * total days is less than total number of invoices')
    
    if days * per_day_amount < total_sale:
        raise SystemExit('Average invoice amount per day * total days is less than total sale')
    
    data = read_excel_to_list_of_dicts(input_path, int(total_sale), 0)
    
    invoices = generate_invoices(items, int(num), prefix, state, is_interstate, start_date, end_date, off_days, int(per_day), int(per_day_amount), int(total_sale), data)
    write_csv(invoices, csv_file, taxtype)
    print(f"Wrote {len(invoices)} invoices to {csv_file}")


if __name__ == '__main__':
    main("Input Data_29.12.2025.xlsx", 231, "WH\/", "Gujarat", "False", '2025-11-01', '2025-11-30','2025-11-08,2025-11-15',10,5200,1192371,"invoices.csv","Loc")
