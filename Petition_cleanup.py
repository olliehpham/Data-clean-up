import pandas as pd
import shutil
from openpyxl import load_workbook

src = 'CAC_Data_Coordinator_Assessment.xlsx'
dst = 'CAC_Data_Coordinator_Assessment_cleaned.xlsx'
shutil.copy(src, dst)

xl = pd.read_excel(src, sheet_name=None)
sigs = xl['Petition Signatures'].copy()
sigs['Timestamp'] = pd.to_datetime(sigs['Timestamp'])
nov_sigs = sigs[sigs['Timestamp'].dt.month == 11].reset_index(drop=True)
new_counts = nov_sigs['Partner'].value_counts()

wb = load_workbook(dst)

ws = wb['Petition Signatures']
ws.delete_rows(2, ws.max_row)

for _, row in nov_sigs.iterrows():
    ts_str = row['Timestamp'].strftime('%Y-%m-%d %H:%M:%S')
    ws.append([ts_str, row['Partner']])

ws_sum = wb['Summary']
partner_row = {'Partner A': 2, 'Partner B': 3, 'Partner C': 4}
for partner, row_idx in partner_row.items():
    ws_sum.cell(row=row_idx, column=2).value = new_counts.get(partner, 0)

ws_sum['B6'] = '=SUM(B2:B4)'
for row_idx in [2, 3, 4]:
    ws_sum.cell(row=row_idx, column=4).value = f'=B{row_idx}/C{row_idx}'
ws_sum['D6'] = '=B6/C6'

wb.save(dst)
