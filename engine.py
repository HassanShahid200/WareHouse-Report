import calendar
import pandas as pd
import numpy as np
from io import BytesIO

METRICS=['D Pallets','D Top Frame','D Layer Pads','R Top Frame','R Pallet','R Layer_Pad','Rejected Pallet','Rejected Top Frames','Rejected Layerpads']

def _to_list(val):
    if val is None or val == 'All':
        return []
    if isinstance(val, (list, tuple, set)):
        return [v for v in val if v is not None and v != 'All']
    return [val]

def filter_fact(fact, years=None, months=None, groups=None, customers=None):
    f = fact
    ys = [int(y) for y in _to_list(years)]
    ms = [int(m) for m in _to_list(months)]
    gs = [str(g) for g in _to_list(groups)]
    cs = [str(c) for c in _to_list(customers)]
    if ys:
        f = f[f.Date.dt.year.isin(ys)]
    if ms:
        f = f[f.Date.dt.month.isin(ms)]
    if gs:
        f = f[f['Group'].isin(gs)]
    if cs:
        f = f[f['Customer Name'].isin(cs)]
    return f

def prepare(file):
    try: x=pd.ExcelFile(file,engine='calamine')
    except (ImportError, ValueError): x=pd.ExcelFile(file,engine='openpyxl')
    def read(name,cols,optional=()):
        s=next((s for s in x.sheet_names if s.strip().lower()==name.lower()),None)
        if s is None: raise ValueError(f'Missing worksheet: {name}')
        d=x.parse(s); d.columns=d.columns.astype(str).str.strip()
        missing=set(cols)-set(d.columns)
        if missing: raise ValueError(f'{name}: missing columns {sorted(missing)}')
        return d[cols + [col for col in optional if col in d]].dropna(how='all').copy()
    def code(s): return s.astype('string').str.strip().str.upper().replace('',pd.NA)
    def date(s): return pd.to_datetime(s,errors='coerce').dt.normalize()
    def num(s): return pd.to_numeric(s,errors='coerce').fillna(0)
    h=read('Helper Table',['Customer Code','Vendor Code','Group','Starting Date'], optional=['Customer Name'])
    h['Starting Date']=date(h['Starting Date']); h['Group']=h['Group'].astype('string').str.strip()
    for c in ['Customer Code','Vendor Code']: h[c]=code(h[c])
    h=h.dropna(subset=['Group','Starting Date'])
    def lookup(key):
        l=h[[key,'Group','Starting Date']].dropna(subset=[key]).drop_duplicates()
        if l[key].duplicated().any(): raise ValueError(f'Conflicting group or starting date for {key}: {l.loc[l[key].duplicated(),key].tolist()}')
        return l
    def merge(d,col,key,dt,cutoff=True):
        d[col]=code(d[col]); d[dt]=date(d[dt]); d=d.merge(lookup(key),left_on=col,right_on=key,how='inner',validate='many_to_one')
        return d.loc[d[dt].notna() & ((d[dt]>=d['Starting Date']) if cutoff else True)].copy()
    d=read('Dispatch',['Dispatch Date','Delivery No','CardCode','CardName','Item Group','ItemCode','Item Description','Net Dispatch Qty'])
    d['Dispatch Date']=date(d['Dispatch Date']); d=d[(d['Dispatch Date']>pd.Timestamp('2023-12-31')) & d['Item Group'].isin(['Can 250ml','Can 250ml DTRE','Can 300ml DTRE'])]
    d=merge(d,'CardCode','Customer Code','Dispatch Date')
    dn=pd.concat([read(s,['SAP DEL.','Disp. Date']) for s in ['Coke DN','MBL DN']],ignore_index=True)
    ids=pd.to_numeric(dn['SAP DEL.'],errors='coerce').dropna().unique()
    d=d.loc[~d['CardCode'].isin(['C-000070','C-000159','C-000186','C-000003']) | pd.to_numeric(d['Delivery No'],errors='coerce').isin(ids)].copy()
    desc=d['Item Description'].fillna('').str.lower(); d['Item Description']=desc
    d['Catgeory']=np.select([desc.str.contains('17 lay'),desc.str.contains('18 lay'),desc.str.contains('20 lay')],['17 Layers','18 Layers','20 Layers'],default='17 Layers')
    q=num(d['Net Dispatch Qty']); d['D Pallets']=q/d['Catgeory'].map({'17 Layers':9775,'18 Layers':10350,'20 Layers':11500}); d['D Top Frame']=d['D Pallets']
    # Confirmed DAX: Mehran is excluded only from layer pad dispatch.
    d['D Layer Pads']=q/d['Catgeory'].map({'17 Layers':543,'18 Layers':544.5,'20 Layers':547.61}).fillna(1)
    d.loc[d['Group'].eq('Mehran Bottlers (Pvt) Ltd.'),'D Layer Pads']=0
    d['Date']=d['Dispatch Date']
    r=read('Recieved',['GRPO#','Posting Date','Vendor Code','Vendor Name','Item Code','Item Description','GRPO Qty','GRQty'])
    r=merge(r,'Vendor Code','Vendor Code','Posting Date'); r['Net Quantity']=num(r['GRPO Qty'])-num(r['GRQty']); r['Item Description']=r['Item Description'].fillna('').str.title()
    r=r.loc[~r['Item Description'].isin(['Ends Wooden Pallets','Ends Wooden Pallets Reuseable','Ends Wooden/Plastic Pallets Reuseable'])].copy()
    desc=r['Item Description']; r['Categ']=np.select([desc.str.contains('Pallet'),desc.str.contains('Top Frame')],['Pallets','Top Frame'],default='Layer Pads')
    for c,k in [('R Pallet','Pallets'),('R Top Frame','Top Frame'),('R Layer_Pad','Layer Pads')]: r[c]=r['Net Quantity'].where(r['Categ'].eq(k),0)
    r['Date']=r['Posting Date']
    w=read('Recieving Data',['Customer SAP ID','Customer','Reecieving Date','Rejected Pallets','Rejected Top Frame','RejectedLayerpads'])
    w=merge(w,'Customer SAP ID','Customer Code','Reecieving Date',False)
    for c,k in [('Rejected Pallet','Rejected Pallets'),('Rejected Top Frames','Rejected Top Frame'),('Rejected Layerpads','RejectedLayerpads')]: w[c]=num(w[k])
    w['Date']=w['Reecieving Date']
    vendor_customers = h.groupby('Vendor Code')['Customer Code']
    unique_vendors = vendor_customers.nunique().eq(1)
    customer_by_vendor = vendor_customers.first().loc[unique_vendors]
    if 'Customer Name' in h:
        master_names = h.set_index('Customer Code')['Customer Name']
    else:
        master_names = pd.Series(dtype='string')
    names = pd.concat([
        master_names,
        d.set_index('Customer Code')['CardName'],
        w.set_index('Customer Code')['Customer'],
    ]).astype('string').str.strip().replace('', pd.NA).dropna()
    names = names[~names.index.duplicated(keep='first')]

    dispatch = d.assign(**{'Account': d['Customer Code'], 'Account Type': 'Customer'})
    warehouse = w.assign(**{'Account': w['Customer Code'], 'Account Type': 'Customer'})
    receipt_customer = r['Vendor Code'].map(customer_by_vendor).astype('string')
    received = r.assign(**{
        'Account': receipt_customer.fillna(r['Vendor Code']),
        'Account Type': np.where(receipt_customer.notna(), 'Customer', 'Group-level receipts'),
    })
    columns = ['Group', 'Date', 'Account', 'Account Type'] + METRICS
    fact = pd.concat(
        [rows.reindex(columns=columns) for rows in (dispatch, received, warehouse)],
        ignore_index=True,
    )
    fact['Customer Name'] = fact['Account'].map(names).fillna(fact['Account'])
    shared = fact['Account Type'].eq('Group-level receipts')
    fact.loc[shared, 'Customer Name'] = 'Group-level receipts'
    fact[METRICS] = fact[METRICS].fillna(0)
    groups=h.groupby('Group')['Starting Date'].min().sort_index()
    return fact,groups,d,r,w

def summary(fact,groups,start=None,end=None):
    f=fact
    if start is not None: f=f[f.Date>=pd.Timestamp(start)]
    if end is not None: f=f[f.Date<=pd.Timestamp(end)]
    idx = groups.index if hasattr(groups, 'index') else pd.Index(groups)
    return f.groupby('Group')[METRICS].sum().reindex(idx,fill_value=0)

def customer_summary(fact, group):
    columns = ['Customer Name', 'Account Type', 'Account']
    metrics = METRICS[:6]
    rows = fact.loc[fact['Group'].eq(group), columns + metrics]
    rows = rows.loc[rows[metrics].ne(0).any(axis=1)]
    breakdown = rows.groupby(columns, as_index=False)[metrics].sum()
    return breakdown.drop(columns='Account Type').rename(columns={'Account': 'SAP Code'})

def month_wise_summary(fact, years=None, groups=None, customers=None):
    f = filter_fact(fact, years=years, groups=groups, customers=customers)
    cols = [
        'D Pallets', 'D Layer Pads', 'D Top Frame',
        'R Pallet', 'R Layer_Pad', 'R Top Frame',
        'Rejected Pallet', 'Rejected Layerpads', 'Rejected Top Frames',
    ]
    grouped = f.groupby(f.Date.dt.month)[cols].sum().reindex(range(1, 13), fill_value=0)
    grouped.index = [calendar.month_name[m] for m in range(1, 13)]
    totals = grouped.sum().to_frame().T.rename(index={0: 'Totals'})
    return pd.concat([grouped, totals])

def detail(row):
    a=pd.DataFrame([row[['D Pallets','D Top Frame','D Layer Pads']].to_numpy(),row[['R Pallet','R Top Frame','R Layer_Pad']].to_numpy(),row[['Rejected Pallet','Rejected Top Frames','Rejected Layerpads']].to_numpy()],index=['Dispatch','Received','Rejected'],columns=['Pallets','Top Frame','Layerpads'])
    a.loc['Diff']=a.loc['Dispatch']-a.loc['Received']; a.loc['Total%']=a.loc['Diff']/a.loc['Dispatch'].replace(0,np.nan); a.loc['Rejected %']=a.loc['Rejected']/a.loc['Received'].replace(0,np.nan)
    return a.loc[['Dispatch','Received','Diff','Total%','Rejected','Rejected %']]
