#!/usr/bin/env python3
"""Daily StreamRank charts to Excel. Requires STREAMRANK_API_KEY secret for all providers."""
import os, json, urllib.request, datetime, time
from pathlib import Path
from openpyxl import load_workbook
ROOT=Path(__file__).resolve().parent
FILE=ROOT/'Streaming_Top_10_Tracker.xlsx'
PROVIDERS={'Netflix':'netflix','Prime Video':'prime','Disney+':'disney','HBO Max':'max','Hulu':'hulu','Apple TV':'apple','Paramount+':'paramount','Peacock':'peacock','Starz':'starz'}
KEY=os.getenv('STREAMRANK_API_KEY','').strip()
if not KEY: raise SystemExit('STREAMRANK_API_KEY missing; no workbook changes made.')
wb=load_workbook(FILE); latest=wb['Latest Rankings']; history=wb['History']
now=datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds')
records=[]; errors=[]
for label,provider in PROVIDERS.items():
 for kind in ('movie','tv'):
  url=f'https://streamrank.io/v1/charts?provider={provider}&country=US&type={kind}'
  try:
   req=urllib.request.Request(url,headers={'Authorization':f'Bearer {KEY}','Accept':'application/json','User-Agent':'PersonalStreamingTracker/1.0'})
   with urllib.request.urlopen(req,timeout=25) as r: payload=json.load(r)
   data=payload.get('data',payload)
   items=data.get('items') or data.get('chart') or data.get('rankings') or []
   if isinstance(items,dict):items=items.get('items',[])
   if not isinstance(items,list) or not items:raise ValueError('No chart items in API response; verify schema and subscription')
   chart_date=str(data.get('date') or datetime.date.today().isoformat())
   for idx,item in enumerate(items[:10],1):
    title=item.get('title',{})
    if isinstance(title,str): title={'name':title}
    if not isinstance(title,dict):title={}
    name=title.get('name') or item.get('name')
    if not name:raise ValueError('Chart item has no title')
    rank=item.get('rank',item.get('position',idx))
    records.append([chart_date,label,'Movie' if kind=='movie' else 'TV Show',rank,name,title.get('year'),item.get('rank_change',item.get('change')),item.get('days_on_chart'),url,now])
  except Exception as e: errors.append(f'{label} {kind}: {e}')
  time.sleep(.2)
if errors: raise SystemExit('No changes saved because some charts failed:\n'+'\n'.join(errors))
if len(records)<100:raise SystemExit(f'Only {len(records)} entries returned; refusing incomplete refresh')
existing={(str(r[0]),r[1],r[2],str(r[3])) for r in history.iter_rows(min_row=2,values_only=True) if r[0] is not None}
for row in records:
 key=(str(row[0]),row[1],row[2],str(row[3]))
 if key not in existing:history.append(row);existing.add(key)
if latest.max_row>1:latest.delete_rows(2,latest.max_row-1)
for row in records:latest.append(row)
for sheet in (latest,history):sheet.auto_filter.ref=f'A1:J{sheet.max_row}'
wb.save(FILE)
print(f'Saved {len(records)} latest rows; history total {history.max_row-1}')
