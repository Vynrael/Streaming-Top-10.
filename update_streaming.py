#!/usr/bin/env python3
"""Free TMDB popularity tracker by US streaming availability (not viewing counts)."""
import datetime as dt
import json
import os
from pathlib import Path
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from openpyxl import load_workbook

BASE = 'https://api.themoviedb.org/3'
TOKEN = os.environ.get('TMDB_READ_ACCESS_TOKEN', '').strip()
FILE = Path(__file__).with_name('Streaming_Top_10_Tracker.xlsx')
if not TOKEN:
    raise SystemExit('Missing GitHub secret TMDB_READ_ACCESS_TOKEN')

# TMDB provider IDs. Verify these against TMDB's US watch-provider catalog if availability changes.
PROVIDERS = {
    'Netflix': 8,
    'Prime Video': 9,
    'Disney+': 337,
    'Hulu': 15,
    'HBO Max': 1899,
    'Apple TV+': 350,
    'Paramount+': 531,
    'Peacock': 386,
    'Starz': 43,
}

def get(path, **params):
    url = BASE + path + '?' + urlencode(params)
    req = Request(url, headers={
        'Authorization': 'Bearer ' + TOKEN,
        'Accept': 'application/json',
        'User-Agent': 'StreamingTop10PersonalTracker/1.0',
    })
    with urlopen(req, timeout=40) as response:
        return json.load(response)

# Check provider IDs against the live US provider catalog before collecting data.
for media in ('movie', 'tv'):
    catalog = get('/watch/providers/' + media, watch_region='US').get('results', [])
    known = {int(p['provider_id']) for p in catalog}
    missing = [name for name, pid in PROVIDERS.items() if pid not in known]
    if missing:
        raise SystemExit('Provider IDs not found in TMDB ' + media + ' catalog: ' + ', '.join(missing))

now = dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds')
today = dt.date.today().isoformat()
rows = []
for service, pid in PROVIDERS.items():
    for kind, label in [('movie', 'Movie'), ('tv', 'TV Show')]:
        data = get('/discover/' + kind,
                   watch_region='US', with_watch_providers=pid,
                   with_watch_monetization_types='flatrate',
                   sort_by='popularity.desc', page=1,
                   include_adult='false')
        items = data.get('results', [])[:10]
        if len(items) != 10:
            raise SystemExit(f'{service} {label}: expected 10 results, got {len(items)}; no workbook saved')
        for rank, item in enumerate(items, 1):
            name = item.get('title') or item.get('name')
            if not name:
                raise SystemExit('TMDB returned a title without a name; no workbook saved')
            date = item.get('release_date') or item.get('first_air_date') or ''
            year = date[:4] if date else ''
            tmdb_url = f'https://www.themoviedb.org/{kind}/{item["id"]}'
            poster = ('https://image.tmdb.org/t/p/w500' + item['poster_path']) if item.get('poster_path') else ''
            rows.append([today, service, label, rank, name, year, '', '', tmdb_url, now, poster])

wb = load_workbook(FILE)
latest, history = wb['Latest Rankings'], wb['History']
for sheet in (latest, history):
    sheet.cell(1, 11, 'Poster URL')
    sheet.column_dimensions['K'].width = 66

# Replace snapshots for the same date to avoid stale data when manually rerun.
old = [list(r) for r in history.iter_rows(min_row=2, max_col=11, values_only=True) if r[0] and str(r[0]) != today]
if history.max_row > 1:
    history.delete_rows(2, history.max_row - 1)
for row in old + rows:
    history.append(row)
if latest.max_row > 1:
    latest.delete_rows(2, latest.max_row - 1)
for row in rows:
    latest.append(row)
for sheet in (latest, history):
    sheet.auto_filter.ref = f'A1:K{sheet.max_row}'
wb.save(FILE)
print(f'Saved {len(rows)} TMDB popularity entries for {today}; poster URLs included.')
