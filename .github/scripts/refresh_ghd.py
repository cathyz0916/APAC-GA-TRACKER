"""
Auto-refresh GDH SharePoint Excel data into the GA dashboard HTML.
Runs as a GitHub Action — reads latest GDH Weekly Tracker, patches index.html.
Requires AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID in GitHub Secrets.
If credentials are not configured yet, the script exits cleanly with no changes.
"""
import os, json, re, io, sys, requests, openpyxl

# ── Check credentials ─────────────────────────────────────────────────
CLIENT_ID     = os.environ.get('AZURE_CLIENT_ID','').strip()
CLIENT_SECRET = os.environ.get('AZURE_CLIENT_SECRET','').strip()
TENANT_ID     = os.environ.get('AZURE_TENANT_ID','').strip()

if not CLIENT_ID or not CLIENT_SECRET or not TENANT_ID:
    print("⚠️  Azure credentials not configured yet.")
    print("   Add AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID to GitHub Secrets.")
    print("   See setup instructions — workflow will auto-activate once secrets are added.")
    print("   Exiting cleanly — no changes made.")
    sys.exit(0)   # exit 0 = success, workflow shows green ✅

from msal import ConfidentialClientApplication

# ── Auth ──────────────────────────────────────────────────────────────
try:
    app = ConfidentialClientApplication(
        CLIENT_ID, authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_silent(["https://graph.microsoft.com/.default"], account=None)
    if not result:
        result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        print(f"⚠️  Auth failed: {result.get('error_description','unknown error')}")
        print("   Check that your Azure App Registration has Sites.Read.All permission granted.")
        sys.exit(0)
    token = result["access_token"]
    print("✓ Authenticated with Microsoft Graph")
except Exception as e:
    print(f"⚠️  Auth error: {e}")
    sys.exit(0)

headers = {"Authorization": f"Bearer {token}"}

# ── Download GDH Excel from SharePoint ───────────────────────────────
DRIVE_ID = "b!CxbRn9Q_i0Wn6x006ZbriqcVgKzt2olHpVC1BeK99wpZO5-JMFsMSJV3CJu7AAsw"
ITEM_ID  = "01PIYN7NF3A7RRDVJLK5F3JXNVDCKR2DSU"
url = f"https://graph.microsoft.com/v1.0/drives/{DRIVE_ID}/items/{ITEM_ID}/content"

resp = requests.get(url, headers=headers, allow_redirects=True)
if resp.status_code != 200:
    print(f"⚠️  Download failed: {resp.status_code} {resp.text[:200]}")
    sys.exit(0)
print(f"✓ Downloaded GDH Excel: {len(resp.content):,} bytes")

# ── Parse Excel (sheets CW47–CW51, columns A + V–AY) ─────────────────
wb = openpyxl.load_workbook(io.BytesIO(resp.content), data_only=True)
print(f"✓ Sheets found: {wb.sheetnames}")

# CORRECTED column mapping (matches actual GDH tracker headers)
COL_MAP = {
    22:'gdhAccountSpoc', 23:'gdhTechSpoc',       24:'assistantsInScope',
    25:'domain',         26:'gdhFunctionalSme',   27:'assistantsStatus',
    28:'assistantsProvPlanStart', 29:'assistantsProvStart', 30:'assistantsProvEnd',
    31:'jouleWorkSt',   35:'jouleStudioSt',  39:'jouleDesktopSt',
    43:'jouleMobileSt', 47:'jouleReadinessSt', 50:'jouleReadinessDelivered',
    51:'trackerComment'
}
NA_VALS = {'#N/A','N/A','#VALUE!','#REF!','None','0.0',''}

DOMAIN_MAP = {
    'HCM':'Autonomous HCM','Finance':'Autonomous Finance','Spend':'Autonomous Spend',
    'SCM':'Autonomous SCM','CX':'Autonomous CX','Supply Chain':'Autonomous Supply Chain',
    'Autonomous HCM':'Autonomous HCM','Autonomous Finance':'Autonomous Finance',
    'Autonomous Spend':'Autonomous Spend','Autonomous SCM':'Autonomous SCM',
    'Autonomous CX':'Autonomous CX',
}

tracker_by_domain = {}   # crmId → {byDomain: {domain: [assistants]}}
tracker_last      = {}   # crmId → latest other fields

available_sheets = [s for s in ['CW47','CW48','CW49','CW50','CW51'] if s in wb.sheetnames]
print(f"✓ Processing sheets: {available_sheets}")

for sheet_name in available_sheets:
    ws = wb[sheet_name]
    count = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_id = row[0]
        if raw_id is None: continue
        cid = str(raw_id).strip().zfill(10) if str(raw_id).strip().isdigit() else str(raw_id).strip()
        if not cid or cid == '0000000000': continue

        # Domain (col Y=25) and Assistants (col X=24)
        domain = str(row[24] if 24 < len(row) else '').strip()
        assistants_raw = str(row[23] if 23 < len(row) else '').strip()

        if domain and domain not in NA_VALS:
            mapped_domain = DOMAIN_MAP.get(domain, domain)
            if cid not in tracker_by_domain:
                tracker_by_domain[cid] = {'byDomain': {}}
            if mapped_domain not in tracker_by_domain[cid]['byDomain']:
                tracker_by_domain[cid]['byDomain'][mapped_domain] = []
            if assistants_raw and assistants_raw not in NA_VALS:
                parts = [a.strip() for a in assistants_raw.replace('\n',',').split(',') if a.strip()]
                for a in parts:
                    a_norm = a.replace('&','and').strip()
                    if a_norm and a_norm not in tracker_by_domain[cid]['byDomain'][mapped_domain]:
                        tracker_by_domain[cid]['byDomain'][mapped_domain].append(a_norm)
            count += 1

        # Other fields
        other = {}
        for col_idx, field in COL_MAP.items():
            if col_idx - 1 < len(row):
                v = str(row[col_idx - 1] or '').strip()
                if v and v not in NA_VALS: other[field] = v
        if other:
            if cid not in tracker_last: tracker_last[cid] = {}
            tracker_last[cid].update(other)

    print(f"  {sheet_name}: {count} rows with domain data")

# ── Build final nominations JSON ──────────────────────────────────────
final_nom = {}
for cid, data in tracker_by_domain.items():
    final_nom[cid] = {'byDomain': data['byDomain'], 'source': 'ghd_tracker'}
    if cid in tracker_last: final_nom[cid].update(tracker_last[cid])

print(f"✓ Built nominations for {len(final_nom)} accounts")

# ── Load current dashboard HTML ───────────────────────────────────────
with open('index.html', 'r', encoding='utf-8') as f:
    html = f.read()

# ── Patch NOMINATIONS_DATA section ───────────────────────────────────
nom_json = json.dumps(final_nom)
html_new = re.sub(
    r'/\*NOMINATIONS_START\*/[\s\S]*?/\*NOMINATIONS_END\*/',
    lambda _: f'/*NOMINATIONS_START*/{nom_json}/*NOMINATIONS_END*/',
    html, count=1
)

# ── Stamp publish time in title ───────────────────────────────────────
from datetime import datetime, timezone
ts = datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')
html_new = re.sub(r'<title>[^<]*</title>',
    f'<title>APAC GA Movement Tracker — {ts}</title>', html_new, count=1)

# ── Strip open modals ─────────────────────────────────────────────────
html_new = html_new.replace('class="gh-overlay open"', 'class="gh-overlay"')
html_new = html_new.replace('class="dd-panel open"',   'class="dd-panel"')

if html_new == html:
    print("✓ No changes detected — skipping commit")
else:
    with open('index.html', 'w', encoding='utf-8') as f:
        f.write(html_new)
    print(f"✓ index.html updated at {ts}")
    print(f"  Nominations: {len(final_nom)} accounts")
