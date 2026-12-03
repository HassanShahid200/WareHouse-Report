"""Static, script-free HTML and multipage PDF exports."""
from html import escape
from io import BytesIO
from pathlib import Path
import json
import re
import pandas as pd
from PIL import Image, ImageDraw, ImageFont

NAVY='#17365D'
GREEN='#00B050'
RED='#C00000'

def fmt(v, label=''):
    if v is None or pd.isna(v):
        return '—'
    if isinstance(v, (float, int)) and not isinstance(v, bool):
        if label == 'Total%':
            return f'{v:.0%}'
        if label == 'Rejected %':
            return f'{v:.2%}'
        return f'{v:,.0f}'
    return str(v)

def static_table(df, index_label, detail=False):
    headers = [index_label, *df.columns]
    out = ['<table><thead><tr>']
    for i,h in enumerate(headers):
        color = GREEN if str(h).startswith('D ') else NAVY
        if str(h)=='Starting Date': color='#843B3B'
        out.append(f'<th style="background:{color}">{escape(str(h))}</th>')
    out.append('</tr></thead><tbody>')
    for name,row in df.iterrows():
        cls='total' if name=='Grand Total' else ('rejected' if detail and str(name).startswith('Rejected') else '')
        out.append(f'<tr class="{cls}"><th scope="row">{escape(str(name))}</th>')
        for val in row:
            out.append('<td>'+escape(fmt(val,str(name) if detail else ''))+'</td>')
        out.append('</tr>')
    return '<div class="wrap">'+''.join(out)+'</tbody></table></div>'

def build_static_html(summary_df, period_label, details, period, interactive_html, include_audit):
    # The existing server export already contains exactly the audit selected by the user.
    match = re.search(rb'<script id="embedded" type="application/json">(.*?)</script>', interactive_html, re.S)
    if not match: raise ValueError('Missing report information')
    payload=json.loads(match.group(1))
    meta=payload['meta']
    sections=['<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Warehouse Real Time</title><style>body{font:14px Arial,sans-serif;color:#101827;background:#fff;margin:0;padding:12px}main{max-width:1300px;margin:auto}h1{font-size:25px}h2{background:#17365D;color:white;padding:10px;border-radius:5px}h3{color:#17365D}.wrap{overflow-x:auto;max-width:100%;margin-bottom:16px}table{border-collapse:collapse;min-width:100%;font-size:13px}td,th{border:1px solid #dce4ee;padding:7px;text-align:right;white-space:nowrap}th:first-child{text-align:left;white-space:normal;min-width:110px}thead th{color:white;background:#17365D}tbody th,tbody td{background:#F8FAFC}.total th,.total td{background:#16365C;color:white;font-weight:bold}.rejected{color:#C00000}.pair{display:grid;grid-template-columns:1fr 1fr;gap:12px}.pair table{width:100%;table-layout:fixed}.pair td{white-space:normal;overflow-wrap:anywhere}.pair th:first-child{min-width:0;width:32%}.pair th{white-space:normal}.party{margin-bottom:22px;border:1px solid #dce4ee;padding:10px;border-radius:8px}.panel{min-width:0}.muted{color:#526074;font-size:12px}nav a{display:inline-block;padding:8px;color:#17365D}a{color:#17365D}@media(max-width:760px){.pair{grid-template-columns:1fr}body{padding:7px}td,th{padding:5px}h1{font-size:21px}}@media print{.wrap{overflow:visible}.party{break-inside:avoid}}</style></head><body><main>',
              '<h1>Warehouse Real Time</h1><p class="muted">Offline static report — no scripts required</p>',
              '<p class="muted">Report ID: '+escape(meta['id'])+' | Generated: '+escape(meta['generated'])+' | Source: '+escape(meta['source'])+'</p>',
              '<nav><a href="#summary">Summary</a><a href="#detail">Summary 2</a><a href="#audit">Data Audit</a></nav>',
              '<h2 id="summary">Summary — Group-wise</h2><p>'+escape(period_label)+'</p>',
              static_table(summary_df,'Group'),
              '<h2 id="detail">Summary 2 — '+escape(period.strftime('%B %Y'))+'</h2>']
    for group,overall,monthly in details:
        sections.extend(['<section class="party"><h3>'+escape(str(group))+'</h3><div class="pair">',
                         '<div class="panel"><h3>Overall status</h3>'+static_table(overall,'Description',True)+'</div>',
                         '<div class="panel"><h3 style="color:#008040">Month-wise status</h3>'+static_table(monthly,'Description',True)+'</div></div></section>'])
    sections.append('<h2 id="audit">Data Audit</h2><p>Included rows: '+escape(' | '.join(f'{k}: {v:,}' for k,v in payload['counts'].items()))+'</p>')
    sections.append('<p class="muted" style="overflow-wrap:anywhere">Source SHA-256: '+escape(meta['sha256'])+'</p>')
    if include_audit and payload.get('audit'):
        sections.append('<p>Dispatch divisors: 17 layers 9,775 / 543; 18 layers 10,350 / 544.5; 20 layers 11,500 / 547.61 (pallet or top frame / layer pads). Mehran layer pads excluded. Received quantity = GRPO Qty minus GRQty. Rejected quantities from matched warehouse receiving rows.</p>')
        for name,rows in payload['audit'].items():
            sections.append('<h3>'+escape(name)+f' ({len(rows):,} rows)</h3>')
            cols=list(dict.fromkeys(k for row in rows for k in row))
            if not cols: sections.append('<p>No rows.</p>'); continue
            sections.append('<div class="wrap"><table><thead><tr>'+''.join('<th>'+escape(k)+'</th>' for k in cols)+'</tr></thead><tbody>')
            for row in rows:
                sections.append('<tr>'+''.join('<td>'+escape('' if row.get(k) is None else str(row[k]))+'</td>' for k in cols)+'</tr>')
            sections.append('</tbody></table></div>')
    else:
        sections.append('<p>Detailed transaction audit not included.</p>')
    sections.append('</main></body></html>')
    return ''.join(sections).encode('utf-8')

def build_pdf(summary_df, period_label, detail_images, period, counts):
    # Landscape PDF pages with the same existing Summary 2 image design.
    pages=[]
    W,H=1754,1240
    def font(size,bold=False):
        try: return ImageFont.truetype('DejaVuSans-Bold.ttf' if bold else 'DejaVuSans.ttf',size)
        except OSError: return ImageFont.load_default(size=size)
    def page(title, subtitle):
        im=Image.new('RGB',(W,H),'white'); dr=ImageDraw.Draw(im)
        dr.rectangle((40,40,W-40,120),fill=NAVY)
        dr.text((60,58),title,font=font(35,True),fill='white')
        dr.text((50,140),subtitle,font=font(22),fill='#344256')
        dr.text((50,H-50),'Warehouse Real Time | Quantities in units',font=font(18),fill='#344256')
        return im,dr
    def fit(dr,x,y,text,maxw,sz=22,bold=False,color='#101827'):
        text=str(text)
        while sz>13 and dr.textlength(text,font=font(sz,bold))>maxw: sz-=1
        while len(text)>2 and dr.textlength(text,font=font(sz,bold))>maxw: text=text[:-2]+'…'
        dr.text((x,y),text,font=font(sz,bold),fill=color,anchor='lm')
    cols=['Group',*summary_df.columns]; widths=[440,180, *([174]*6)]
    if len(cols)!=8: widths=[420]+[(W-100-420)//max(1,len(cols)-1)]*(len(cols)-1)
    for start in range(0,len(summary_df),24):
        im,dr=page('Summary — Group-wise',period_label)
        y=205;x=50
        for c,width in zip(cols,widths):
            dr.rectangle((x,y,x+width,y+54),fill=GREEN if str(c).startswith('D ') else NAVY)
            fit(dr,x+8,y+27,c,width-16,20,True,'white');x+=width
        y+=54
        for name,row in summary_df.iloc[start:start+24].iterrows():
            x=50; total=name=='Grand Total'
            for val,width in zip([name,*row],widths):
                dr.rectangle((x,y,x+width,y+36),fill=NAVY if total else '#F8FAFC',outline='#DCE4EE')
                fit(dr,x+8,y+18,fmt(val),width-16,21,total,'white' if total else '#101827');x+=width
            y+=36
        pages.append(im)
    for group,png in detail_images:
        im,dr=page('Summary 2 — Packaging Material Status',period.strftime('%B %Y'))
        pic=Image.open(BytesIO(png)).convert('RGB')
        pic.thumbnail((W-100,H-280))
        im.paste(pic,((W-pic.width)//2,(H-pic.height)//2))
        pages.append(im)
    im,dr=page('Data audit — overview','Detailed transaction-level audit is available in the audit-enabled HTML report.')
    for i,(k,v) in enumerate(counts.items()):
        dr.text((55,220+i*60),f'{k}: {v:,} included rows',font=font(28),fill=NAVY)
    pages.append(im)
    out=BytesIO()
    pages[0].save(out,format='PDF',save_all=True,append_images=pages[1:],resolution=150)
    return out.getvalue()
