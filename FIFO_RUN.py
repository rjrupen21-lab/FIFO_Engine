#!/usr/bin/env python
# coding: utf-8

# In[28]:


# 1. ====== MAKE NEW FOLDER & FILES ======

import os

# Get desktop path (can change later easily)
main_path = os.path.join(os.path.expanduser("~"), "Desktop")
# main_path = r"D:\Projects"  # FOR CUSTOM LOCATION

# FIFO folder
fifo_path = os.path.join(main_path, "FIFO")

# Subfolders
input_path = os.path.join(fifo_path, "Input")
output_path = os.path.join(fifo_path, "Output")
xls_path = os.path.join(fifo_path, "Xls File")

# Create folders
os.makedirs(input_path, exist_ok=True)
os.makedirs(output_path, exist_ok=True)
os.makedirs(xls_path, exist_ok=True) 

# Print confirmation
print("✅ Folder structure created successfully!")
print(f"📁 Base Path: {main_path}")
print(f"📂 FIFO Path: {fifo_path}")
print("📁 Input:", input_path)
print("📁 Output:", output_path)
print("📁 Archive:", xls_path)


# In[29]:


# 2. ====== Convert All .xls → .xlsx (Input Folder)

import pandas as pd
import os
import shutil

files = [f for f in os.listdir(input_path) if f.endswith(".xls")]

if not files:
    print("⚠️ No .xls files found")
else:
    print(f"📂 Found {len(files)} file(s)\n")

for file in files:
        xls_file = os.path.join(input_path, file)
        xlsx_file = os.path.join(input_path, file.replace(".xls", ".xlsx"))

        try:
            # Read HTML table
            try:
                # Try reading as HTML (fake xls)
                df = pd.read_html(xls_file)[0]
            except:
                # If failed → read as real Excel
                df = pd.read_excel(xls_file, engine="xlrd")

            # flatten columns
            df.columns = [" ".join(map(str, col)).strip() for col in df.columns.values]

            # Reset index cleanly
            df.reset_index(drop=True, inplace=True)

            # Save as proper Excel
            df.to_excel(xlsx_file, index=False, engine="openpyxl")

            print(f"✅ Converted: {file}")

            # move file to archive
            shutil.move(xls_file, os.path.join(xls_path, file))
            print(f"📦 Moved to Archive: {file}\n")

        except Exception as e:
            print(f"❌ Error: {file} → {e}\n")

print("\n📊 Processing Completed")


# In[30]:


# 3. ====== MAKE OUTPUT_LAYER

import os
import pandas as pd
import numpy as np


output_file = os.path.join(output_path, "output_layer.xlsx")

# Headers
columns = [
    "Trade Date",
    "Contract",
    "Opening Position",
    "Opening FIFO Rate",
    "Opening Amount",
    "Actual Opening Amount", # NEW
    "Buy QTY",
    "Buy Rate",
    "Buy Amount",
    "Sell QTY",
    "Sell Rate",
    "Sell Amount",
    "Closing Position",
    "Closing FIFO Rate",
    "Closing Amount",
    "Actual Closing Amount", # NEW
    "Net Gain"
]

# Create empty DataFrame
df_output = pd.DataFrame(columns=columns)

# 🔥 Optional rounding
df_output = df_output.round(2)

# Save to Excel
df_output.to_excel(output_file, index=False, engine="openpyxl")

print("✅ output_layer.xlsx created successfully!")
print(f"📁 Location: {output_file}")


# In[ ]:


# 4. ====== LAYOUT

from datetime import datetime, timedelta
import re

SYMBOLS = [
    "BANKNIFTY", "NIFTY", "FINNIFTY", "MIDCPNIFTY", "SENSEX", "BENKEX",
    "CRUDEOIL", "NATURALGAS", "GOLD", "SILVER", "COPPER",  "GOLDM", "SILVERM", 
]

MCX_SYMBOLS = {"CRUDEOIL", "NATURALGAS", "GOLD", "SILVER", "COPPER",  "GOLDM", "SILVERM"}


def format_contract(scrip):
    try:
        s = str(scrip).upper().strip().replace(",", "")

        # 🔹 Normalize option types
        s = s.replace("IOCE", "IO CE").replace("IOPE", "IO PE")
        s = s.replace("CFCE", "CF CE").replace("CFPE", "CF PE")

        # 🔹 Normalize date format (keep MONTH uppercase)
        s = re.sub(
            r"(\d{1,2})([A-Z]{3})(\d{2,4})",
            lambda m: f"{int(m.group(1)):02d}{m.group(2)}{m.group(3)}",
            s
        )

        # 🔹 Extract expiry
        date_match = re.search(r"(\d{2})([A-Z]{3})(\d{2,4})", s)
        expiry = (
            f"{date_match.group(1)}{date_match.group(2)}{date_match.group(3)[-2:]}"
            if date_match else "UNKNOWN"
        )

        # 🔹 Extract strike (robust: handles decimals)
        strike_match = re.search(r"\b(\d+(?:\.\d+)?)\b", s)
        strike = str(int(float(strike_match.group(1)))) if strike_match else ""

        # 🔹 Detect symbol
        symbol = next((sym for sym in SYMBOLS if sym in s), "UNKNOWN")

        # 🔹 Type detection (FIXED)
        if s.startswith("IF"):
            result = f"IF {symbol} {expiry}"

        elif "IO CE" in s:
            result = f"IO CE {symbol} {expiry} {strike}"

        elif "IO PE" in s:
            result = f"IO PE {symbol} {expiry} {strike}"

        elif "CF CE" in s:
            result = f"CF CE {symbol} {expiry} {strike}"

        elif "CF PE" in s:
            result = f"CF PE {symbol} {expiry} {strike}"

        else:
            return "FORMAT_ERROR"

        # 🔹 MCX suffix (FIXED)
        if symbol in MCX_SYMBOLS:
            result += f" -{symbol}"

        return result

    except Exception as e:
        return f"FORMAT_ERROR: {str(e)}"


#############################################################################################################

def get_trade_date_from_contract(contract):
    try:
        match = re.search(r"(\d{2})([A-Z]{3})(\d{2})", contract)
        if not match:
            return ""

        day, month_str, year = match.groups()

        month_map = {
            "JAN":1,"FEB":2,"MAR":3,"APR":4,"MAY":5,"JUN":6,
            "JUL":7,"AUG":8,"SEP":9,"OCT":10,"NOV":11,"DEC":12
        }

        month = month_map.get(month_str)
        if not month:
            return ""

        year = int("20" + year)

        expiry_date = datetime(year, month, int(day))

        # 🔹 Trade date = previous working day
        trade_date = expiry_date - timedelta(days=1)

        # 🔹 Skip weekends
        while trade_date.weekday() >= 5:
            trade_date -= timedelta(days=1)

        return trade_date.strftime("%d/%m/%Y")

    except Exception:
        return ""

#########################################################################################################

def get_trade_date_from_header(header_text):
    try:
        text = str(header_text)

        # 🔹 Extract "To Date:dd/mm/yyyy"
        match = re.search(r"TO DATE\s*:\s*(\d{2}/\d{2}/\d{4})", text, re.IGNORECASE)

        if match:
            return match.group(1)

        return ""

    except Exception as e:
        return ""


# In[32]:


# 5. ====== Calling 44 File Data in Output_Layer (FIXED FINAL)

import os
import pandas as pd
import numpy as np

# 🔍 Step 1: Get all 44 files
files44 = [f for f in os.listdir(input_path) if f.startswith("44") and f.endswith(".xlsx")]

if not files44:
    print("❌ No 44 file found")

else:
    files44 = sorted(files44, key=lambda x: os.path.getmtime(os.path.join(input_path, x)))
    print(f"📂 Found {len(files44)} file(s)\n")

    # 🔥 Step 2: Collect all processed data
    all_data = []

    for file in files44:
        file_path = os.path.join(input_path, file)
        print(f"📄 Processing: {file}")

        df = pd.read_excel(file_path, header=1)

        # Net Qty
        col_12 = next((c for c in df.columns if "net qty" in c.lower()), None)
        if col_12 is None:
            raise ValueError(f"❌ Net Qty column not found in {file}")

        df_filtered = df[df[col_12] != 0].reset_index(drop=True)

        # Scrip
        scrip_col = next((col for col in df.columns if "scrip" in col.lower()), None)
        if scrip_col is None:
            raise ValueError(f"❌ Scrip column not found in {file}")

        # FIFO Rate
        fifo_col = next((c for c in df.columns if "fifo" in c.lower() and "rate" in c.lower()), None)
        if fifo_col is None:
            raise ValueError(f"❌ FIFO Rate column not found in {file}")

        print(f"   📌 Net Qty → {col_12}")
        print(f"   📌 Scrip → {scrip_col}")
        print(f"   📌 FIFO → {fifo_col}")

        # Temp DF
        temp = pd.DataFrame()

        temp["Contract"] = df_filtered[scrip_col].apply(format_contract)
        temp["Opening Position"] = df_filtered[col_12].values
        temp["Opening FIFO Rate"] = df_filtered[fifo_col].values

        # Opening Amount
        temp["Opening Amount"] = temp["Opening Position"] * temp["Opening FIFO Rate"]

        # Trade Date
        df_header = pd.read_excel(file_path, header=None, nrows=1)
        header_text = str(df_header.iloc[0, 0])

        trade_date = get_trade_date_from_header(header_text)

        # ✅ Use this
        temp["Trade Date"] = trade_date

        # Collect
        all_data.append(temp)

        print(f"   ✅ Processed rows: {len(temp)}\n")

    # 🔥 Combine all
    df_final = pd.concat(all_data, ignore_index=True)

    print(f"📊 Total combined rows: {len(df_final)}")

    # 🔥 Load template
    output_file = os.path.join(output_path, "output_layer.xlsx")
    df_template = pd.read_excel(output_file)

    df_output = df_template.iloc[:0]
    df_output = df_output.reindex(range(len(df_final)))

    # Map
    for col in df_final.columns:
        if col in df_output.columns:
            df_output[col] = df_final[col]

    # Numeric safety
    num_cols = [
        "Opening Position", "Opening FIFO Rate", "Opening Amount",
        "Buy QTY", "Buy Rate", "Buy Amount",
        "Sell QTY", "Sell Rate", "Sell Amount"
    ]

    for col in num_cols:
        if col in df_output.columns:
            df_output[col] = pd.to_numeric(df_output[col], errors="coerce").fillna(0)

    # Save
    df_output.to_excel(output_file, index=False)

    print("\n✅ Output Layer Updated Successfully (All 44 files merged)")


# In[33]:


# 6. ====== Calling 227 File Data in Output_Layer (FIXED FINAL)

import os
import pandas as pd
import numpy as np

# HELPER FUNCTIONS

def clean_numeric(series):
    return pd.to_numeric(
        series.astype(str)
              .str.replace(",", "", regex=False)
              .str.strip(),
        errors="coerce"
    ).fillna(0)

# STEP 1: FIND ALL 227 FILES

files227 = [f for f in os.listdir(input_path) if f.startswith("227") and f.endswith(".xlsx")]

if not files227:
    raise ValueError("❌ No 227 files found")

# 👉 OPTIONAL: sort files (IMPORTANT for FIFO later)
files227.sort()

all_data = []  # 🔥 store all dataframes

# STEP 2: LOOP THROUGH FILES

for file in files227:
    file_path = os.path.join(input_path, file)

    print(f"📄 Reading file: {file}")

    df_227 = pd.read_excel(file_path, skiprows=2)

    df_new = pd.DataFrame()

    df_new["Trade Date"] = df_227.iloc[:, 9]
    df_new["Contract"]   = df_227.iloc[:, 10].apply(format_contract)

    df_new["Buy QTY"]    = clean_numeric(df_227.iloc[:, 12])
    df_new["Buy Amount"] = clean_numeric(df_227.iloc[:, 15])
    df_new["Sell QTY"]   = clean_numeric(df_227.iloc[:, 16])
    df_new["Sell Amount"]= clean_numeric(df_227.iloc[:, 19])

    # Opening fields
    df_new["Opening Position"] = 0
    df_new["Opening FIFO Rate"] = 0
    df_new["Opening Amount"] = 0

    # Rates
    df_new["Buy Rate"] = np.where(
        df_new["Buy QTY"] != 0,
        df_new["Buy Amount"] / df_new["Buy QTY"],
        0
    )

    df_new["Sell Rate"] = np.where(
        df_new["Sell QTY"] != 0,
        df_new["Sell Amount"] / df_new["Sell QTY"],
        0
    )

    all_data.append(df_new)  # 🔥 collect data

# STEP 3: MERGE ALL FILES

df_new_all = pd.concat(all_data, ignore_index=True)

# STEP 4: APPEND TO OUTPUT

output_file = os.path.join(output_path, "output_layer.xlsx")

if os.path.exists(output_file):
    df_output = pd.read_excel(output_file)
    df_output = pd.concat([df_output, df_new_all], ignore_index=True)
else:
    df_output = df_new_all

# STEP 5: NUMERIC SAFETY

cols = [
    "Opening Position", "Opening Amount",
    "Buy QTY", "Buy Amount",
    "Sell QTY", "Sell Amount"
]

for col in cols:
    df_output[col] = pd.to_numeric(df_output[col], errors="coerce").fillna(0)

# STEP 6: SAVE

df_output.to_excel(output_file, index=False)

print("✅ All 227 files processed successfully")


# In[34]:


import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ==============================
# STEP 1 : LOAD FILE
# ==============================
df = pd.read_excel(output_file)
df.columns = df.columns.str.strip()

df["Trade Date"] = pd.to_datetime(df["Trade Date"], errors="coerce", dayfirst=True)
df = df.sort_values(by=["Contract", "Trade Date"]).reset_index(drop=True)

# ==============================
# STEP 2 : CLEAN DATA
# ==============================
numeric_cols = [
    "Buy QTY", "Buy Rate", "Buy Amount",
    "Sell QTY", "Sell Rate", "Sell Amount",
]

for col in numeric_cols:
    if col not in df.columns:
        print(f"❌ Missing column: {col}")
        df[col] = 0.0

    df[col] = (
        df[col].astype(str)
        .str.replace(",", "")
        .str.replace("₹", "")
        .str.strip()
    )

    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

# ==============================
# STEP 3 : INIT
# ==============================
df["Opening Position"] = 0.0
df["Opening FIFO Rate"] = 0.0
df["Opening Amount"] = 0.0

df["Closing Position"] = 0.0
df["Closing FIFO Rate"] = 0.0
df["Closing Amount"] = 0.0

df["FIFO Rate"] = 0.0
df["Net Qty"] = 0.0
df["Net Amount"] = 0.0
df["Net Gain"] = 0.0

# ==============================
# STEP 4 : FIFO ENGINE
# ==============================
for contract, group in df.groupby("Contract"):

    long_queue = []
    short_queue = []

    prev_qty = 0
    prev_rate = 0
    prev_amount = 0

    for idx in group.index:

        # OPENING
        df.loc[idx, "Opening Position"] = prev_qty
        df.loc[idx, "Opening FIFO Rate"] = prev_rate
        df.loc[idx, "Opening Amount"] = prev_amount

        buy_qty = df.loc[idx, "Buy QTY"]
        buy_rate = df.loc[idx, "Buy Rate"]
        sell_qty = df.loc[idx, "Sell QTY"]
        sell_rate = df.loc[idx, "Sell Rate"]

        # BUY
        remaining_buy = buy_qty
        while remaining_buy > 0 and short_queue:
            sqty, srate = short_queue[0]
            match = min(remaining_buy, sqty)

            remaining_buy -= match
            sqty -= match

            if sqty == 0:
                short_queue.pop(0)
            else:
                short_queue[0] = (sqty, srate)

        if remaining_buy > 0:
            long_queue.append((remaining_buy, buy_rate))

        # SELL
        remaining_sell = sell_qty
        long_qty = sum(q for q, _ in long_queue)

        while remaining_sell > 0 and long_queue:
            lqty, lrate = long_queue[0]
            match = min(remaining_sell, lqty)

            remaining_sell -= match
            lqty -= match

            if lqty == 0:
                long_queue.pop(0)
            else:
                long_queue[0] = (lqty, lrate)

        if remaining_sell > 0:
            if long_qty > 0:
                short_queue.append((remaining_sell, sell_rate))
            else:
                effective_rate = abs(prev_amount / prev_qty) if prev_qty != 0 else sell_rate
                blended_rate = ((remaining_sell * sell_rate) + (abs(prev_qty) * effective_rate)) / (remaining_sell + abs(prev_qty))
                short_queue = [(remaining_sell, blended_rate)]

        # FIFO STATE
        long_qty = sum(q for q, _ in long_queue)
        short_qty = sum(q for q, _ in short_queue)

        if long_qty > 0:
            total_amt = sum(q * r for q, r in long_queue)
            net_qty = long_qty
            net_amount = -total_amt

        elif short_qty > 0:
            total_amt = sum(q * r for q, r in short_queue)
            net_qty = -short_qty
            net_amount = total_amt

        else:
            net_qty = 0
            net_amount = 0

        fifo_rate = abs(net_amount / net_qty) if net_qty != 0 else 0

        # SAVE
        df.loc[idx, "FIFO Rate"] = round(fifo_rate, 2)
        df.loc[idx, "Net Qty"] = net_qty
        df.loc[idx, "Net Amount"] = round(net_amount, 2)

        df.loc[idx, "Closing Position"] = net_qty
        df.loc[idx, "Closing FIFO Rate"] = round(fifo_rate, 2)
        df.loc[idx, "Closing Amount"] = round(net_amount, 2)

        # MTM
        actual_opening = -df.loc[idx, "Opening Amount"]
        actual_closing = -df.loc[idx, "Closing Amount"]

        df.loc[idx, "Actual Opening Amount"] = round(actual_opening, 2)
        df.loc[idx, "Actual Closing Amount"] = round(actual_closing, 2)

        df.loc[idx, "Net Gain"] = (
            (df.loc[idx, "Sell Amount"] + actual_closing)
            - (df.loc[idx, "Buy Amount"] + actual_opening)
        )

        prev_qty = net_qty
        prev_rate = fifo_rate
        prev_amount = net_amount

# ==============================
# STEP 5 : KEEP REQUIRED COLUMNS
# ==============================
final_columns = [
    "Trade Date","Contract",
    "Opening Position","Opening FIFO Rate","Opening Amount","Actual Opening Amount",
    "Buy QTY","Buy Rate","Buy Amount",
    "Sell QTY","Sell Rate","Sell Amount",
    "Closing Position","Closing FIFO Rate","Closing Amount","Actual Closing Amount",
    "Net Gain"
]

df = df[final_columns]

# ==============================
# STEP 6 : SAVE FILE
# ==============================
fifo_output_file = output_file.replace(".xlsx", "_FIFO.xlsx")
df.to_excel(fifo_output_file, index=False)

print(f"💾 Saved: {fifo_output_file}")

# ==============================
# STEP 7 : FORMAT EXCEL
# ==============================
wb = load_workbook(fifo_output_file)
ws = wb.active

# Date format
for row in range(2, ws.max_row + 1):
    ws[f"A{row}"].number_format = "DD/MM/YYYY"

# Column width
for col in ws.columns:
    max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = max_len + 2

wb.save(fifo_output_file)

print("🚀 FINAL FIFO")


# In[35]:


# 9. ====== CALCULATING CHARGES ======

import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ==============================
# 📂 LOAD FILE
# ==============================
df = pd.read_excel(fifo_output_file)

# ==============================
# 🧼 CLEAN NUMERIC DATA
# ==============================
numeric_cols = ["Buy Amount", "Sell Amount"]

for col in numeric_cols:
    if col not in df.columns:
        df[col] = 0.0
    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

# ==============================
# CONFIG
# ==============================
configs = {
    "NSE_FUT": {"to":0.00173/100,"gst_to":0.0003114/100,"sd":0.002/100,"stt":0.02/100,"sebi":0.00015/100,"gst_sebi":0.000027/100,"cl":0.00015/100,"gst_cl":0.000027/100},
    "NSE_OPT": {"to":0.03503/100,"gst_to":0.0063054/100,"sd":0.003/100,"stt":0.1/100,"sebi":0.00015/100,"gst_sebi":0.000027/100,"cl":0.01/100,"gst_cl":0.0018/100},
    "BSE_FUT": {"to":0.0,"gst_to":0.0,"sd":0.002/100,"stt":0.02/100,"sebi":0.00015/100,"gst_sebi":0.000027/100,"cl":0.00015/100,"gst_cl":0.000027/100},
    "BSE_OPT": {"to":0.005/100,"gst_to":0.0009/100,"sd":0.003/100,"stt":0.1/100,"sebi":0.00015/100,"gst_sebi":0.000027/100,"cl":0.01/100,"gst_cl":0.0018/100},
    "MCX_FUT": {"to":0.0021/100,"gst_to":0.000378/100,"sd":0.002/100,"stt":0.01/100,"sebi":0.00015/100,"gst_sebi":0.000027/100,"cl":0.00015/100,"gst_cl":0.000027/100},
    "MCX_OPT": {"to":0.0418/100,"gst_to":0.007524/100,"sd":0.003/100,"stt":0.05/100,"sebi":0.00015/100,"gst_sebi":0.000027/100,"cl":0.005/100,"gst_cl":0.0009/100}
}

# ==============================
# EXCHANGE + PRODUCT
# ==============================
def get_exchange(contract):
    c = str(contract).upper()
    if "NIFTY" in c or "BANKNIFTY" in c: return "NSE"
    elif "SENSEX" in c: return "BSE"
    elif any(x in c for x in ["CRUDEOIL","NATURALGAS","GOLD","SILVER"]): return "MCX"
    else: return "UNKNOWN"

def get_product(contract):
    c = str(contract).upper()
    return "OPT" if ("CE" in c or "PE" in c) else "FUT"

df["Exchange"] = df["Contract"].apply(get_exchange)
df["Product"] = df["Contract"].apply(get_product)

# ==============================
# 💰 CALCULATE CHARGES
# ==============================
results = []

for _, row in df.iterrows():

    key = f"{row['Exchange']}_{row['Product']}"

    if key not in configs:
        results.append([0]*16)
        continue

    config = configs[key]

    buy_amt = abs(row["Buy Amount"])
    sell_amt = abs(row["Sell Amount"])

    buy = [
        buy_amt*config["to"],
        buy_amt*config["gst_to"],
        buy_amt*config["sd"],
        0,
        buy_amt*config["sebi"],
        buy_amt*config["gst_sebi"],
        buy_amt*config["cl"],
        buy_amt*config["gst_cl"]
    ]

    sell = [
        sell_amt*config["to"],
        sell_amt*config["gst_to"],
        0,
        sell_amt*config["stt"],
        sell_amt*config["sebi"],
        sell_amt*config["gst_sebi"],
        sell_amt*config["cl"],
        sell_amt*config["gst_cl"]
    ]

    results.append(buy + sell)

charges_df = pd.DataFrame(results, columns=[
    "Buy TO","Buy GST","Buy SD","Buy STT","Buy SEBI","Buy GST_SEBI","Buy CL","Buy GST_CL",
    "Sell TO","Sell GST","Sell SD","Sell STT","Sell SEBI","Sell GST_SEBI","Sell CL","Sell GST_CL"
])

df = pd.concat([df, charges_df], axis=1)

# ==============================
# 📊 TOTALS
# ==============================
df["Total Buy Charges"] = df[[c for c in charges_df.columns if c.startswith("Buy")]].sum(axis=1)
df["Total Sell Charges"] = df[[c for c in charges_df.columns if c.startswith("Sell")]].sum(axis=1)
df["Total Charges"] = df["Total Buy Charges"] + df["Total Sell Charges"]

# FINAL CAPITAL GAIN
df["Capital Gain"] = (
    df["Net Gain"]
    - df["Total Charges"]
    + (df["Buy STT"] + df["Sell STT"])
)

# ==============================
# 💾 SAVE FILE
# ==============================
df.to_excel(fifo_output_file, index=False)
print(f"💾 Saved: {fifo_output_file}")

# ==============================
# 🎨 FORMAT EXCEL
# ==============================
wb = load_workbook(fifo_output_file)
ws = wb.active

# Date format
for row in range(2, ws.max_row + 1):
    ws[f"A{row}"].number_format = "DD/MM/YYYY"

# Auto width
for col in ws.columns:
    max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = max_len + 2

# Number format
for col_idx in range(2, ws.max_column + 1):
    col_letter = get_column_letter(col_idx)
    for row in range(2, ws.max_row + 1):
        cell = ws[f"{col_letter}{row}"]
        if isinstance(cell.value, (int, float)):
            cell.number_format = '#,##0.00;[Red]-#,##0.00'

ws.freeze_panes = "A2"
wb.save(fifo_output_file)

print("🚀 FINAL FILE WITH CHARGES READY")

