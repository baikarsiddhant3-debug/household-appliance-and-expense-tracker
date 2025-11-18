import pandas as pd
from openpyxl import Workbook, load_workbook
from datetime import datetime

MONTHS = [datetime(2000, m, 1).strftime('%b') for m in range(1, 13)]

def create_new_excel(username):
    file_name = f"{username}_home_management.xlsx"
    wb = Workbook()
    year = str(datetime.now().year)
    ws = wb.active
    ws.title = year

    headers = ['Item', 'Expiry Date', 'Warranty End Date'] + MONTHS + ['Total']
    ws.append(headers)

    wb.create_sheet(title="Summary")
    summary_ws = wb["Summary"]
    summary_ws.append(['Item', 'Expiry Date', 'Warranty End Date', 'Total Spent', 'Expired?', 'Warranty Active?'])

    wb.save(file_name)
    return file_name

def add_item_to_excel(file, item_row):
    df = pd.read_excel(file, sheet_name=None)
    year = str(datetime.now().year)
    if year not in df:
        df[year] = pd.DataFrame(columns=['Item', 'Expiry Date', 'Warranty End Date'] + MONTHS + ['Total'])

    sheet_df = df[year]
    row = item_row.copy()
    row['Total'] = sum(row.get(m, 0) for m in MONTHS)
    updated_df = pd.concat([sheet_df, pd.DataFrame([row])], ignore_index=True)

    with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        updated_df.to_excel(writer, sheet_name=year, index=False)

def update_summary(file):
    xl = pd.read_excel(file, sheet_name=None)
    now = datetime.now()
    summary = []

    for sheet, df in xl.items():
        if sheet == "Summary": continue
        df['Total'] = df[MONTHS].sum(axis=1)
        for _, row in df.iterrows():
            expiry = pd.to_datetime(row['Expiry Date'], errors='coerce')
            warranty = pd.to_datetime(row['Warranty End Date'], errors='coerce')
            summary.append({
                'Item': row['Item'],
                'Expiry Date': expiry.date() if pd.notna(expiry) else '',
                'Warranty End Date': warranty.date() if pd.notna(warranty) else '',
                'Total Spent': row['Total'],
                'Expired?': '✅' if pd.notna(expiry) and expiry < now else '❌',
                'Warranty Active?': '✅' if pd.notna(warranty) and warranty >= now else '❌'
            })

    summary_df = pd.DataFrame(summary)
    with pd.ExcelWriter(file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        summary_df.to_excel(writer, sheet_name='Summary', index=False)

    return summary_df
