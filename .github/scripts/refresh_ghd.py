"""
Auto-refresh GDH SharePoint Excel data into the GA dashboard HTML.
Runs as a GitHub Action — reads latest GDH Weekly Tracker, patches index.html.
"""
import os, json, re, io, requests, openpyxl
from msal import ConfidentialClientApplication

# ── Auth ──────────────────────────────────────────────────────────────
CLIENT_ID     = os.environ['AZURE_CLIENT_ID']
CLIENT_SECRET = os.environ['AZURE_CLIENT_SECRET']
TENANT_ID     = os.environ['AZURE_TENANT_ID']

app = ConfidentialClientApplication(
    CLIENT_ID, authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    client_credential=CLIENT_SECRET
)
result = app.acquire_token_silent(["https://graph.microsoft.com/.default"], account=None)
if not result:
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
if "access_token" not in result:
    raise RuntimeError(f"Auth failed: {result}")
token = result["access_token"]
headers = {"Authorization": f"Bearer {token}"}

# ── Download GDH Excel from SharePoint ───────────────────────────────
DRIVE_ID = "b!CxbRn9Q_i0Wn6x006ZbriqcVgKzt2olHpVC1BeK99wpZO5-JMFsMSJV3CJu7AAsw"
ITEM_ID  = "01PIYN7NF3A7RRDVJLK5F3JXNVDCKR2DSU"
url = f"https://graph.microsoft.com/v1.0/drives/{DRIVE_ID}/items/{ITEM_ID}/content"

resp = requests.get(url, headers=headers, allow_redirects=True)
if resp.status_code != 200:
    raise RuntimeError(f"Download failed: {resp.status_code} {resp.text[:200]}")
print(f"Downloaded GDH Excel: {len(resp.content):,} bytes")

# ── Parse Excel (sheets CW47–CW50, columns A + V–AY) ─────────────────
wb = openpyxl.load_workbook(io.BytesIO(resp.content), data_only=True)
COL_MAP = {
    22:'gdhAccountSpoc', 23:'gdhTechSpoc', 24:'assistantsInScope',
    25:'domain',         26:'assistantsStatus',
    27:'assistantsProvStart', 28:'assistantsProvEnd',
    30:'gdhDomainSpoc',
    31:'jouleWorkSt',   35:'jouleStudioSt',
    39:'jouleDesktopSt', 43:'jouleMobileSt',
    47:'jouleReadinessSt', 50:'jouleReadinessDelivered',
    51:'trackerComment'
}
NA_VALS = {'#N/A','N/A','#VALUE!','#REF!','None','0.0',''}

tracker = {}  # crmId → {field: value}
for sheet_name in ['CW47','CW48','CW49','CW50']:
    if sheet_name not in wb.sheetnames:
        continue
    ws = wb[sheet_name]
    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_id = row[0]
        if raw_id is None:
            continue
        cid = str(raw_id).strip().zfill(10) if str(raw_id).strip().isdigit() else str(raw_id).strip()
        if not cid or cid == '0000000000':
            continue
        entry = {}
        for col_idx, field in COL_MAP.items():
            if col_idx - 1 < len(row):
                v = str(row[col_idx - 1] or '').strip()
                if v not in NA_VALS:
                    entry[field] = v
        if entry:
            if cid not in tracker:
                tracker[cid] = {}
            tracker[cid].update(entry)

print(f"Tracker entries: {len(tracker)}")

# ── Load current dashboard HTML ───────────────────────────────────────
with open('index.html', 'r', encoding='utf-8') as f:
    html = f.read()

# Extract embedded ALL_DATA
m = re.search(r'/\*GA_DATA_START\*/([\s\S]*?)/\*GA_DATA_END\*/', html)
if not m:
    raise RuntimeError("GA_DATA_START marker not found in index.html")
rows = json.loads(m.group(1))
print(f"Existing accounts: {len(rows)}")

# ── Merge tracker data ────────────────────────────────────────────────
GDH_FIELDS = list(COL_MAP.values())
updated = 0
for r in rows:
    cid = r.get('crmId','')
    if cid in tracker:
        d = tracker[cid]
        for f in GDH_FIELDS:
            r[f] = d.get(f, '')
        updated += 1
    else:
        for f in GDH_FIELDS:
            r.setdefault(f, '')
print(f"Accounts enriched with GDH data: {updated}")

# ── Patch HTML ────────────────────────────────────────────────────────
new_data_json = json.dumps(rows)
html_new = re.sub(
    r'/\*GA_DATA_START\*\/[\s\S]*?/\*GA_DATA_END\*/',
    lambda _: f'/*GA_DATA_START*/{new_data_json}/*GA_DATA_END*/',
    html, count=1
)

# Stamp publish time in title
from datetime import datetime, timezone
ts = datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')
html_new = re.sub(r'<title>[^<]*</title>',
    f'<title>APAC GA Movement Tracker — {ts}</title>', html_new, count=1)

with open('index.html', 'w', encoding='utf-8') as f:
    f.write(html_new)
print(f"index.html updated at {ts}")
