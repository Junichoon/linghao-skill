#!/usr/bin/env python3
import json
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from datetime import datetime

# Read database
with open('/home/node/.openclaw/workspace/skills/linghao/database.json', 'r') as f:
    data = json.load(f)

# Create workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "領號清單"

# Headers
headers = ['流水號', '領號編碼', '貨櫃號', '採購單號', '領號時間']
for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = Font(bold=True)
    cell.fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    cell.font = Font(bold=True, color='FFFFFF')
    cell.alignment = Alignment(horizontal='center')

# Data
for row, record in enumerate(data['records'], 2):
    ws.cell(row=row, column=1, value=record['id'])
    ws.cell(row=row, column=2, value=record['code'])
    ws.cell(row=row, column=3, value=', '.join(record['container']))
    ws.cell(row=row, column=4, value=record['purchaseNo'])
    ws.cell(row=row, column=5, value=record['createdAt'][:16].replace('T', ' '))

# Adjust column widths
ws.column_dimensions['A'].width = 10
ws.column_dimensions['B'].width = 18
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 18
ws.column_dimensions['E'].width = 18

# Save
output_file = f"/home/node/.openclaw/workspace/skills/linghao/領號清單_{data['yearMonth']}.xlsx"
wb.save(output_file)
print(f"已匯出：{output_file}")
