"""Export latest Excel rankings as JSON for the static website."""
import json
from pathlib import Path
from openpyxl import load_workbook
root=Path(__file__).resolve().parent
wb=load_workbook(root/'Streaming_Top_10_Tracker.xlsx',read_only=True,data_only=True)
ws=wb['Latest Rankings']
records=[]
for row in ws.iter_rows(min_row=2,values_only=True):
    if not row[0] or not row[4]:continue
    r=list(row)+[None]*max(0,11-len(row))
    records.append(dict(chart_date=str(r[0]),service=str(r[1]),type=str(r[2]),rank=int(r[3]),title=str(r[4]),year=str(r[5] or ''),url=str(r[8] or ''),poster=str(r[10] or '')))
if not records:raise SystemExit('No rows in Latest Rankings; refusing empty website')
(root/'data.json').write_text(json.dumps(records,ensure_ascii=False,indent=2),encoding='utf-8')
print(f'Exported {len(records)} titles to data.json')
