import calendar
import re
from functools import lru_cache
from html import escape
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont

from engine import METRICS, customer_summary, detail, prepare, summary

st.set_page_config(page_title='Warehouse Real Time',page_icon='📦',layout='wide')
st.markdown("""<style>
.block-container {padding-top: 2.8rem; padding-bottom: 1rem;}
[data-testid="stVerticalBlock"] {gap: .55rem;}
</style>""", unsafe_allow_html=True)
st.markdown('### Warehouse Real Time')
upload=st.sidebar.file_uploader('Raw Data workbook',type=['xlsx'])
st.sidebar.caption('Upload the six-sheet raw workbook. No Power Query refresh required.')
@st.cache_data(show_spinner=False, ttl=3600)
def load_customer_workbook(data):
    # Use a new cache key because earlier loaders cached the group-only schema.
    result = prepare(BytesIO(data))
    customer_columns = {'Customer Name', 'Account Type', 'Account'}
    if not customer_columns.issubset(result[0].columns):
        raise ValueError('The workbook loader is missing customer fields. Deploy the matching app.py and engine.py together.')
    return result
if upload is None:
    st.info('Upload an Excel workbook to generate Summary and Summary 2.')
    st.stop()
try:
    with st.spinner('Processing warehouse data…'):
        fact,groups,d,r,w=load_customer_workbook(upload.getvalue())
except Exception as exc:
    st.error(f'Unable to process workbook: {exc}')
    st.stop()
if fact.empty:
    st.warning('No matching transactions found. Check codes, dates and delivery numbers.'); st.stop()
years=sorted(fact.Date.dropna().dt.year.unique().tolist(),reverse=True)
all_rows=summary(fact,groups)
def with_total(df):
    return pd.concat([df,df.sum(numeric_only=True).to_frame().T.rename(index={0:'Grand Total'})])
NAVY = '#163456'
GREEN = '#00B050'
DATE_RED = '#843B3B'
INK = '#101827'
RED = '#C00000'
SUMMARY_METRICS = [*METRICS[:3], 'R Pallet', 'R Top Frame', 'R Layer_Pad']
RECEIVED_LABELS = {'R Pallet': 'R Pallets', 'R Layer_Pad': 'R Layer Pads'}

def summary_header_color(column):
    if column == 'Starting Date':
        return DATE_RED
    if column.startswith('D '):
        return GREEN
    return NAVY

def show_group_summary(df):
    columns = ['Group', *df.columns]
    header = ''.join(
        f'<th style="background:{summary_header_color(col)};color:white;padding:4px;text-align:left">{escape(col)}</th>'
        for col in columns
    )
    body = []
    for group, row in df.iterrows():
        total = group == 'Grand Total'
        bg, fg = (NAVY, 'white') if total else ('#F7F9FB', INK)
        weight = 'bold' if total else 'normal'
        cells = [escape(str(group)), escape(str(row['Starting Date']))]
        cells.extend(f'{value:,.0f}' if pd.notna(value) else '—' for value in row.iloc[1:])
        body.append('<tr>' + ''.join(
            f'<td style="background:{bg};color:{fg};font-weight:{weight};padding:3px 4px;'
            f'text-align:{"right" if index >= 2 else "left"}">{value}</td>'
            for index, value in enumerate(cells)
        ) + '</tr>')
    st.markdown(
        '<div style="overflow-x:auto"><table style="width:100%;border-collapse:collapse;'
        'white-space:nowrap"><thead><tr>' + header + '</tr></thead><tbody>'
        + ''.join(body) + '</tbody></table></div>', unsafe_allow_html=True,
    )

def display_customers(df, height):
    def row_style(row):
        if row['Customer Name'] == 'Grand Total':
            return ['background-color:#593684;color:white;font-weight:bold'] * len(row)
        return [
            'background-color:#fff1d6;color:#78350f' if col.startswith('D ')
            else 'background-color:#f2e8ff;color:#581c87' if col.startswith('R ')
            else 'background-color:#faf7ff;color:#3b245c'
            for col in row.index
        ]

    numeric = df.columns[df.columns.str.startswith(('D ', 'R '))]
    styled = df.style.apply(row_style, axis=1).format('{:,.0f}', subset=numeric, na_rep='—')
    st.dataframe(styled, use_container_width=True, height=height, hide_index=True)

def detail_colors(label):
    bg = '#EDF0F5' if label == 'Total%' else '#FFFFFF'
    fg = {'Dispatch': '#07532F', 'Received': NAVY, 'Diff': '#8C2020',
          'Rejected': RED, 'Rejected %': RED}.get(label, INK)
    return bg, fg

def detail_label(label):
    return 'Rejected Qty' if label == 'Rejected' else label


def report_image(group, period, overall, monthly):
    scale = 2
    image = Image.new('RGB', (1000 * scale, 352 * scale), '#251E19')
    draw = ImageDraw.Draw(image)

    @lru_cache(maxsize=None)
    def font(size):
        try:
            return ImageFont.truetype('DejaVuSans-Bold.ttf', size * scale)
        except OSError:
            return ImageFont.load_default(size=size * scale)

    def rect(x, y, width, height, fill, outline=None):
        draw.rectangle((x * scale, y * scale, (x + width) * scale, (y + height) * scale),
                       fill=fill, outline=outline)

    def text(x, y, value, size=17, color=INK, anchor='lm'):
        draw.text((x * scale, y * scale), str(value), font=font(size), fill=color, anchor=anchor)

    rect(12, 12, 976, 315, '#FFFFFF')
    rect(13, 13, 974, 44, NAVY)
    size = 28
    while draw.textlength(str(group), font=font(size)) > 950 * scale and size > 12:
        size -= 1
    text(500, 35, group, size, '#FFFFFF', 'mm')

    panels = [
        (13, 503, overall, 'Overall status | All available dates', NAVY),
        (533, 455, monthly, 'Month-wise status | ' + period.strftime('%B %Y'), GREEN),
    ]
    for x, width, df, heading, accent in panels:
        rect(x, 73, width, 42, accent)
        text(x + width / 2, 94, heading, 18, '#FFFFFF', 'mm')
        edges = [x, x + 136, x + 210, x + 312, x + width]
        for left, right, label in zip(edges, edges[1:], ['Description', *df.columns]):
            rect(left, 115, right - left, 30, '#DFE6EF', '#CED4DC')
            text((left + right) / 2, 130, label, 16, anchor='mm')
        for i, (label, row) in enumerate(df.iterrows()):
            y = 145 + i * 30
            bg, fg = detail_colors(label)
            rect(edges[0], y, edges[1] - edges[0], 30, bg, '#D6D9DE')
            text(x + 5, y + 15, detail_label(label), color=fg)
            for left, right, value in zip(edges[1:], edges[2:], row):
                rect(left, y, right - left, 30, bg, '#D6D9DE')
                number_format = '.2%' if label == 'Rejected %' else '.0%' if label == 'Total%' else ',.0f'
                formatted = '—' if pd.isna(value) else format(value, number_format)
                color = RED if label.startswith('Rejected') or (label == 'Diff' and value < 0) else INK
                text(right - 5, y + 15, formatted, color=color, anchor='rm')
    out = BytesIO()
    image.save(out, format='PNG')
    return out.getvalue()

def report_filename(group,period):
    return re.sub(r'[^\w.-]+','_',str(group)).strip('_')+'_'+period.strftime('%Y-%m')+'.png'

def all_party_excel(groups, period, overall, monthly):
    # One workbook, one printable worksheet per party, with both reports.
    out = BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter', engine_kwargs={'options': {'strings_to_formulas': False, 'strings_to_urls': False}}) as writer:
        book = writer.book
        title = book.add_format({'bold':True,'font_size':16,'bg_color':NAVY,'font_color':'#FFFFFF','align':'center','valign':'vcenter'})
        sub = book.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':NAVY,'align':'center','valign':'vcenter'})
        month_sub = book.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':GREEN,'align':'center','valign':'vcenter'})
        head = book.add_format({'bold':True,'font_color':'#101827','bg_color':'#E2E8F0','align':'center','border':1,'border_color':'#CBD5E1'})
        formats = {}
        for label in ('Dispatch', 'Received', 'Diff', 'Total%', 'Rejected', 'Rejected %'):
            bg, fg = detail_colors(label)
            base = {'bg_color': bg, 'bold': True, 'font_color': fg, 'border': 1,
                    'border_color': '#D6D9DE', 'valign': 'vcenter'}
            formats[label, 0] = book.add_format(base)
            formats[label, 1] = book.add_format({
                **base, 'font_color': RED if label.startswith('Rejected') else INK,
                'align': 'right',
                'num_format': ('0.00%' if label == 'Rejected %' else '0%' if label == 'Total%'
                               else '#,##0;[Red]-#,##0;0' if label == 'Diff' else '#,##0'),
            })
        used=set()
        for group in groups.index:
            name=re.sub(r"[\[\]:*?/\\]",' ',str(group)).strip(" '")[:31] or 'Party'
            candidate=name; i=2
            while candidate.lower() in used:
                suffix=f' ({i})'; candidate=name[:31-len(suffix)]+suffix; i+=1
            used.add(candidate.lower())
            ws=book.add_worksheet(candidate); writer.sheets[candidate]=ws
            ws.hide_gridlines(2); ws.set_zoom(90)
            ws.set_column('A:A',19); ws.set_column('B:D',14); ws.set_column('E:E',3); ws.set_column('F:F',19); ws.set_column('G:I',14)
            ws.merge_range('A1:I1',str(group),title); ws.set_row(0,32)
            ws.merge_range('A3:D3','Overall status | All available dates',sub)
            ws.merge_range('F3:I3','Month-wise status | '+period.strftime('%B %Y'),month_sub); ws.set_row(2,24)
            for offset,df in [(0,detail(overall.loc[group])),(5,detail(monthly.loc[group]))]:
                for j,col in enumerate(['Description']+list(df.columns)): ws.write(3,offset+j,col,head)
                for k,(label,row) in enumerate(df.iterrows(),4):
                    ws.set_row(k,23); ws.write(k,offset,detail_label(label),formats[label,0])
                    for j,v in enumerate(row,1):
                        if pd.notna(v): ws.write_number(k,offset+j,float(v),formats[label,1])
                        else: ws.write_blank(k,offset+j,None,formats[label,1])
            ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1,1); ws.print_area('A1:I10'); ws.center_horizontally(); ws.set_margins(.25,.25,.4,.4)
    return out.getvalue()

def filters(prefix,group=False):
    cols=st.columns(3 if group else 2)
    if group:
        selected=cols[0].selectbox('Group',groups.index.tolist(),key=prefix+'_group')
    year=cols[-2].selectbox('Year',years,key=prefix+'_year')
    available=fact.loc[fact.Date.dt.year.eq(year),'Date'].dt.month
    default=int(available.max()) if not available.empty else 1
    month=cols[-1].selectbox('Month',list(range(1,13)),index=default-1,format_func=lambda m:calendar.month_name[m],key=prefix+'_month_'+str(year))
    period=pd.Period(year=int(year),month=month,freq='M')
    return period, selected if group else None
t1,t2,t3=st.tabs(['Summary','Summary 2','Data audit'])
with t1:
    c1,c2=st.columns(2)
    year1=c1.selectbox('Year',['All']+years,key='summary_year')
    month1=c2.selectbox('Month',['All']+list(range(1,13)),format_func=lambda m: 'All' if m=='All' else calendar.month_name[m],key='summary_month')
    filtered=fact
    if year1!='All': filtered=filtered[filtered.Date.dt.year.eq(year1)]
    if month1!='All': filtered=filtered[filtered.Date.dt.month.eq(month1)]
    period_label=('All months' if month1=='All' else calendar.month_name[month1])+' · '+('All years' if year1=='All' else str(year1))
    monthly1=summary(filtered,groups)
    summary1=with_total(monthly1[SUMMARY_METRICS]).rename(columns=RECEIVED_LABELS)
    summary1.insert(0,'Starting Date',groups.dt.strftime('%d-%b-%Y').reindex(summary1.index).fillna(''))
    table_height = min(600, 38 * (len(summary1) + 1) + 8)
    selected_group = st.session_state.get('summary_drilldown_group')
    title, action = st.columns([5, 1], vertical_alignment='center')
    if selected_group in monthly1.index:
        title.subheader(f'Customer breakdown · {selected_group}')
        if action.button('← Back to groups', key='summary_back'):
            del st.session_state['summary_drilldown_group']
            st.rerun()
        st.caption(period_label)
        st.markdown('🟨 Dispatch &nbsp;&nbsp; 🟪 Received', unsafe_allow_html=True)
        customers = customer_summary(filtered, selected_group)[['Customer Name', 'SAP Code', *SUMMARY_METRICS]]
        customers = customers.rename(columns=RECEIVED_LABELS)
        if customers.empty:
            st.caption('No dispatch or receiving quantities for the selected period.')
            customer_table = customers
        else:
            hint = 'Scroll the table to see more customers.'
            if customers['Customer Name'].eq('Group-level receipts').any():
                hint += ' Group-level receipts use a shared vendor code.'
            st.caption(hint)
            customer_table = with_total(customers.set_index('Customer Name'))
            customer_table = customer_table.rename_axis('Customer Name').reset_index()
        display_customers(customer_table.fillna({'SAP Code': ''}), table_height)
    else:
        title.subheader('Group-wise summary')
        st.caption(period_label)
        show_group_summary(summary1)
        if len(monthly1):
            picker, action = st.columns([3, 1], vertical_alignment='bottom')
            group = picker.selectbox('Group for customer breakdown', monthly1.index.tolist(),
                                     key='summary_group_picker')
            if action.button('View customers', key='summary_open'):
                st.session_state['summary_drilldown_group'] = group
                st.rerun()
    total=detail(monthly1.sum()); recovery=total.loc['Received']/total.loc['Dispatch'].replace(0,float('nan'))
    st.write('Overall Percentage (Received / Dispatch)')
    cols=st.columns(3)
    for col,(label,value) in zip(cols,recovery.items()):
        col.metric(label,'—' if pd.isna(value) else f'{value:.2%}')
with t2:
    month,selected=filters('detail',True)
    monthly=summary(fact,groups,month.start_time,month.end_time)
    full_detail=detail(all_rows.loc[selected]); month_detail=detail(monthly.loc[selected])
    report=report_image(selected,month,full_detail,month_detail)
    # Match the full width of the Group, Year and Month filter row.
    st.image(report,use_container_width=True)
    a,b,c=st.columns(3)
    a.download_button('Download party image (PNG)',report,report_filename(selected,month),'image/png',key='party_png',use_container_width=True)
    archive=BytesIO()
    with ZipFile(archive,'w',ZIP_DEFLATED) as z:
        for group in groups.index:
            z.writestr(report_filename(group,month),report_image(group,month,detail(all_rows.loc[group]),detail(monthly.loc[group])))
    b.download_button('Download all party images (ZIP)',archive.getvalue(),f'Party_Reports_{month.strftime("%Y-%m")}.zip','application/zip',key='all_png',use_container_width=True)
    c.download_button('Download all parties (Excel)',all_party_excel(groups,month,all_rows,monthly),f'All_Parties_Summary_2_{month.strftime("%Y-%m")}.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='all_excel',use_container_width=True)
with t3:
    st.write(f'Included rows: Dispatch {len(d):,} | Received {len(r):,} | Warehouse receiving {len(w):,}')
    for label,df in [('Dispatch',d),('Received',r),('Warehouse receiving',w)]:
        with st.expander(label): st.dataframe(df,use_container_width=True)
output=BytesIO()
with pd.ExcelWriter(output,engine='xlsxwriter') as writer:
    sheets={'Summary':summary1,'Summary 2':full_detail,'Month wise':month_detail}
    for name,df in sheets.items():
        df.to_excel(writer,sheet_name=name)
        ws=writer.sheets[name]; book=writer.book
        ws.freeze_panes(1,1); ws.set_column(0,0,38); ws.set_column(1,len(df.columns),19,book.add_format({'num_format':'#,##0.00'}))
        if name in ['Summary 2','Month wise']:
            heading=selected if name=='Summary 2' else f'{selected} | Month Wise — {month.strftime("%b-%y")}'
            accent = NAVY if name == 'Summary 2' else GREEN
            ws.merge_range(0, 0, 0, 3, heading, book.add_format({
                'bold': True, 'align': 'center', 'bg_color': accent, 'font_color': '#FFFFFF',
            }))
            ws.freeze_panes(2, 1)
            head = book.add_format({'bold': True, 'border': 1, 'bg_color': '#DFE6EF'})
            for j, column in enumerate(['Description', *df.columns]):
                ws.write(1, j, column, head)
            for i, (label, row) in enumerate(df.iterrows(), 2):
                bg, fg = detail_colors(label)
                base = {'bg_color': bg, 'bold': True, 'border': 1, 'border_color': '#D6D9DE'}
                ws.write(i, 0, detail_label(label), book.add_format({**base, 'font_color': fg}))
                cell_format = book.add_format({
                    **base, 'font_color': RED if label.startswith('Rejected') else INK,
                    'num_format': ('0.00%' if label == 'Rejected %' else '0%' if label == 'Total%'
                                   else '#,##0;[Red]-#,##0;0' if label == 'Diff' else '#,##0'),
                })
                for j, value in enumerate(row, 1):
                    if pd.notna(value):
                        ws.write_number(i, j, float(value), cell_format)
                    else:
                        ws.write_blank(i, j, None, cell_format)
        else:
            for j,c in enumerate(['Group']+list(df.columns)):
                ws.write(0,j,c,book.add_format({'bold':True,'bg_color':summary_header_color(c),'font_color':'#FFFFFF','text_wrap':True}))
            for i,(label,row) in enumerate(df.iterrows(),1):
                for j,v in enumerate([label]+list(row),0):
                    bg=NAVY if label=='Grand Total' else '#F7F9FB'
                    fmt=book.add_format({'bg_color':bg,'font_color':'#FFFFFF' if label=='Grand Total' else '#172B4D','bold':label=='Grand Total','num_format':'#,##0'})
                    ws.write(i,j,v,fmt)
            ws.set_row(0,30)
st.download_button('Download Excel report',output.getvalue(),'Warehouse_Report.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
