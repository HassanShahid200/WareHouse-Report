import streamlit as st
import pandas as pd
from io import BytesIO
from engine import prepare, summary, customer_summary, detail, METRICS

NAVY = '#17365D'
GREEN = '#00B050'
DATE_RED = '#843B3B'
SUMMARY_METRICS = [*METRICS[:3], 'R Pallet', 'R Top Frame', 'R Layer_Pad']
RECEIVED_LABELS = {'R Pallet': 'R Pallets', 'R Layer_Pad': 'R Layer Pads'}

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
def display(df, height, customer_view=False, **options):
    numeric = df.select_dtypes('number').columns
    if customer_view:
        dispatch = 'background-color:#fff1d6;color:#78350f'
        received = 'background-color:#f2e8ff;color:#581c87'
        neutral = 'background-color:#faf7ff;color:#3b245c'
        total = 'background-color:#593684;color:white;font-weight:bold'
    else:
        dispatch = 'background-color:#e8f7ef;color:#14532d'
        received = 'background-color:#eaf2ff;color:#1e40af'
        neutral = 'background-color:#f8fafc;color:#334155'
        total = 'background-color:#16365c;color:white;font-weight:bold'

    def row_style(row):
        if row.name == df.index[-1]:
            return [total] * len(row)
        return [
            dispatch if col.startswith('D ') else received if col.startswith('R ') else neutral
            for col in row.index
        ]

    styled = df.style.apply(row_style, axis=1).format('{:,.0f}', subset=numeric, na_rep='—')
    return st.dataframe(styled, use_container_width=True, height=height, **options)

from PIL import Image, ImageDraw, ImageFont
import re
from zipfile import ZipFile, ZIP_DEFLATED

def report_image(group, period, overall, monthly):
    # Render at twice display resolution for crisp email attachments.
    scale=2
    im=Image.new('RGB',(1000*scale,385*scale),'#f3f6fa')
    draw=ImageDraw.Draw(im)
    def font(size,bold=False):
        try:
            return ImageFont.truetype('DejaVuSans-Bold.ttf' if bold else 'DejaVuSans.ttf',size*scale)
        except OSError:
            return ImageFont.load_default(size=size*scale)
    def rect(x,y,w,h,fill,r=0,outline=None):
        draw.rounded_rectangle((x*scale,y*scale,(x+w)*scale,(y+h)*scale),radius=r*scale,fill=fill,outline=outline,width=scale)
    def text(x,y,value,size=13,bold=False,color='#101827',anchor='lm'):
        draw.text((x*scale,y*scale),str(value),font=font(size,bold),fill=color,anchor=anchor)
    rect(12,12,976,65,NAVY,12)
    size=24
    while draw.textlength(str(group),font=font(size,True))>930*scale and size>10: size-=1
    text(500,34,group,size,True,'white','mm')
    text(500,59,'PACKAGING MATERIAL STATUS  |  '+period.strftime('%B %Y').upper(),11,False,'#ffffff','mm')
    styles={'Dispatch':('#e5f5eb','#07532f'),'Received':('#e9f0fd','#123b77'),'Diff':('#fcebea','#8c2020'),'Total%':('#eef2f7','#263244'),'Rejected':('#fff2df','#743807'),'Rejected %':('#fff2df','#743807')}
    for x,df,heading,sub,accent in [(12,overall,'Overall status','All available dates',NAVY),(506,monthly,'Month-wise status',period.strftime('%B %Y'),GREEN)]:
        rect(x,88,482,265,'white',12,'#dce4ee')
        rect(x+10,94,462,26,accent,5)
        text(x+14,107,heading,16,True,'white')
        text(x+468,107,sub,11,False,'white','rm')
        rect(x+10,125,462,28,accent,5)
        ends=[x+250,x+355,x+464]
        text(x+18,139,'Description',12,True,'white')
        for end,label in zip(ends,df.columns): text(end,139,label,12,True,'white','rm')
        for i,(label,row) in enumerate(df.iterrows()):
            y=158+i*30
            bg,fg=styles[label]
            rect(x+10,y,462,27,bg,5)
            text(x+18,y+13.5,label,13,True,fg)
            for end,v in zip(ends,row):
                value='-' if pd.isna(v) else (f'{v:.2%}' if label=='Rejected %' else f'{v:.0%}' if label=='Total%' else f'{v:,.0f}')
                text(end,y+13.5,value,13,True,'#101827','rm')
    text(500,369,'Warehouse Real Time  |  Quantities in units',11,False,'#344256','mm')
    out=BytesIO(); im.save(out,format='PNG'); return out.getvalue()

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
        palette = {'Dispatch':('#E5F5EB','#07532F'),'Received':('#E9F0FD','#123B77'),'Diff':('#FCEBEA','#8C2020'),'Total%':('#EEF2F7','#263244'),'Rejected':('#FFF2DF','#743807'),'Rejected %':('#FFF2DF','#743807')}
        formats = {}
        for label,(bg,fg) in palette.items():
            base={'bg_color':bg,'bold':True,'font_color':fg,'border':1,'border_color':'#D5DEE8','valign':'vcenter'}
            formats[label,0]=book.add_format(base)
            formats[label,1]=book.add_format({**base,'font_color':'#101827','align':'right','num_format':'0.00%' if label=='Rejected %' else '0%' if label=='Total%' else '#,##0;[Red]-#,##0;0'})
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
                    ws.set_row(k,23); ws.write(k,offset,label,formats[label,0])
                    for j,v in enumerate(row,1):
                        if pd.notna(v): ws.write_number(k,offset+j,float(v),formats[label,1])
                        else: ws.write_blank(k,offset+j,None,formats[label,1])
            ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1,1); ws.print_area('A1:I10'); ws.center_horizontally(); ws.set_margins(.25,.25,.4,.4)
    return out.getvalue()

import calendar
from html import escape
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
        customers = customer_summary(filtered, selected_group)
        customers = customers[['Customer Name', 'SAP Code', *SUMMARY_METRICS]].rename(columns=RECEIVED_LABELS)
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
        display(customer_table.fillna({'SAP Code': ''}), table_height, customer_view=True, hide_index=True)
    else:
        title.markdown(
            f'<h3 style="background-color:{NAVY};color:white">Group-wise summary</h3>',
            unsafe_allow_html=True,
        )
        st.caption(period_label)
        st.markdown('🟩 Dispatch &nbsp;&nbsp; 🟦 Received', unsafe_allow_html=True)
        st.caption('Select a group using the checkbox beside its name to see its customers.')

        def open_customer_breakdown():
            rows = st.session_state['summary_group_table'].selection.rows
            if rows and rows[0] < len(monthly1):
                st.session_state['summary_drilldown_group'] = monthly1.index[rows[0]]

        display(
            summary1.rename_axis('Group'),
            table_height,
            key='summary_group_table',
            on_select=open_customer_breakdown,
            selection_mode='single-row',
        )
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
            ws.merge_range(0,0,0,3,heading,book.add_format({'bold':True,'align':'center','bg_color':NAVY if name=='Summary 2' else GREEN,'font_color':'#FFFFFF'}))
            ws.freeze_panes(2,1)
            for j,c in enumerate(['Description']+list(df.columns)):
                ws.write(1,j,c,book.add_format({'bold':True,'border':1}))
            for i,(label,row) in enumerate(df.iterrows(),2):
                if label.startswith('Rejected'): i+=1
                bg={'Dispatch':'#00B050','Received':'#08265C','Diff':'#FF0000'}.get(label)
                fmt=book.add_format({'font_color':'#FFFFFF','bg_color':bg,'border':1} if bg else {'font_color':'#D00000' if label.startswith('Rejected') else '#111111'})
                ws.write(i,0,label,fmt)
                for j,v in enumerate(row,1):
                    cellfmt=book.add_format({'num_format':'0.00%' if label=='Rejected %' else '0%' if label=='Total%' else '#,##0','border':1 if bg else 0})
                    if pd.notna(v): ws.write_number(i,j,float(v),cellfmt)
                    else: ws.write_blank(i,j,None,cellfmt)
            # Remove stale cells from the initial dataframe write in the spacer row.
            for j in range(4): ws.write_blank(6,j,None,book.add_format())
        else:
            for j,c in enumerate(['Group']+list(df.columns)):
                ws.write(0,j,c,book.add_format({'bold':True,'bg_color':GREEN if c.startswith('D ') else DATE_RED if c == 'Starting Date' else NAVY,'font_color':'#FFFFFF','text_wrap':True}))
            for i,(label,row) in enumerate(df.iterrows(),1):
                for j,v in enumerate([label]+list(row),0):
                    c=(["Group"]+list(df.columns))[j]
                    bg='#16365C' if label=='Grand Total' else '#E8F7EF' if c.startswith('D ') else '#EAF2FF' if c.startswith('R ') else '#F8FAFC'
                    fmt=book.add_format({'bg_color':bg,'font_color':'#FFFFFF' if label=='Grand Total' else '#172B4D','bold':label=='Grand Total','num_format':'#,##0'})
                    ws.write(i,j,v,fmt)
            ws.set_row(0,30)
st.download_button('Download Excel report',output.getvalue(),'Warehouse_Report.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
