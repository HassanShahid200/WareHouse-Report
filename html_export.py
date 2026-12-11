"""Create a standalone viewer from the server-computed Streamlit facts."""
import hashlib
import json
from datetime import datetime, timezone, timedelta
from io import BytesIO
from pathlib import Path
import pandas as pd

REPORT_METRICS = ['D Pallets', 'D Top Frame', 'D Layer Pads',
                  'R Pallet', 'R Top Frame', 'R Layer_Pad',
                  'Rejected Pallet', 'Rejected Top Frames', 'Rejected Layerpads']
DEFAULT_TABS = ['summary', 'detail', 'monthly', 'audit']

def records(df):
    return json.loads(df.to_json(orient='records', date_format='iso', double_precision=15))

def build_html(fact, groups, d, r, w, workbook_bytes, source, include_audit, view, tabs=None):
    selected_tabs = [t for t in (tabs or DEFAULT_TABS) if t in DEFAULT_TABS] or DEFAULT_TABS
    include_audit = bool(include_audit and 'audit' in selected_tabs)
    f = fact.copy()
    f['m'] = f.Date.dt.strftime('%Y-%m')
    keys = ['Group', 'm', 'Account', 'Account Type', 'Customer Name']
    f['seen'] = f[REPORT_METRICS[:6]].ne(0).any(axis=1)
    agg = f.groupby(keys, dropna=False, sort=False).agg(
        {**{k: 'sum' for k in REPORT_METRICS}, 'seen': 'any'}).reset_index()
    rows = [
        {'g': row['Group'], 'm': row['m'], 'c': row['Account'],
         't': row['Account Type'], 'n': row['Customer Name'],
         'a': [row[k] for k in REPORT_METRICS], 'seen': row['seen']}
        for row in records(agg)
    ]
    audit = None
    if include_audit:
        dispatch = d.copy()
        dispatch['Pallet / Top Frame divisor'] = dispatch['Catgeory'].map(
            {'17 Layers': 9775, '18 Layers': 10350, '20 Layers': 11500})
        dispatch['Layer Pad divisor'] = dispatch['Catgeory'].map(
            {'17 Layers': 543, '18 Layers': 544.5, '20 Layers': 547.61})
        dispatch['Layer Pad rule'] = dispatch['Group'].map(
            lambda g: 'Mehran exclusion (zero)' if g == 'Mehran Bottlers (Pvt) Ltd.' else 'Net Dispatch Qty / divisor')
        dispatch['Delivery reference rule'] = dispatch['CardCode'].map(
            lambda c: 'Delivery No matched' if c in {'C-000070','C-000159','C-000186','C-000003'} else 'Not required')
        receiving = w.assign(**{'Cutoff rule': 'Starting date not applied'})
        with pd.ExcelFile(BytesIO(workbook_bytes)) as book:
            def read(name):
                sheet = next(s for s in book.sheet_names if s.strip().lower() == name.lower())
                df = book.parse(sheet)
                df.columns = df.columns.astype(str).str.strip()
                return df.dropna(how='all')
            helper = read('Helper Table')
            helper = helper[[k for k in ['Customer Code','Vendor Code','Group','Starting Date','Customer Name'] if k in helper]]
            dn = pd.concat([read(s)[['SAP DEL.','Disp. Date']].assign(**{'Source sheet': s}) for s in ['Coke DN','MBL DN']], ignore_index=True)
        combined = fact.rename(columns={'R Pallet':'R Pallets','R Layer_Pad':'R Layer Pads','Rejected Top Frames':'Rejected Top Frame'})
        audit = {'Dispatch': records(dispatch), 'Received': records(r),
                 'Warehouse receiving': records(receiving), 'Helper Table': records(helper),
                 'Coke / MBL delivery reference': records(dn), 'Combined fact table': records(combined)}
    checksum = hashlib.sha256(workbook_bytes).hexdigest()
    now = datetime.now(timezone(timedelta(hours=5)))
    payload = {'groups': [[str(g), dt.strftime('%Y-%m-%d')] for g,dt in groups.items()],
               'rows': rows, 'counts': {'Dispatch':len(d),'Received':len(r),'Warehouse receiving':len(w)},
               'audit': audit, 'view': view, 'tabs': selected_tabs,
               'meta': {'id': 'PABC-'+now.strftime('%Y%m%d-%H%M%S')+'-'+checksum[:8],
                        'generated': now.strftime('%d-%b-%Y %I:%M:%S %p PKT'), 'source': source,
                        'sha256': checksum, 'audit_included': bool(include_audit)}}
    encoded = json.dumps(payload, ensure_ascii=True, allow_nan=False, separators=(',',':')).replace('<','\\u003c')
    template = Path(__file__).with_name('report_template.html').read_text(encoding='utf-8')
    marker = '<script id="embedded" type="application/json">null</script>'
    if template.count(marker) != 1:
        raise ValueError('Missing report data placeholder')
    return template.replace(marker, '<script id="embedded" type="application/json">'+encoded+'</script>').encode('utf-8')
