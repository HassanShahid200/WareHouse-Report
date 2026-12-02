import streamlit as st
import pandas as pd
from io import BytesIO
from engine import prepare, summary, detail, METRICS

st.set_page_config(page_title='Warehouse Real Time',page_icon='📦',layout='wide')
st.title('Warehouse Real Time | Packaging reconciliation')
st.caption('Upload the six-sheet raw workbook. No SAP connection or Power Query refresh required.')
upload=st.file_uploader('Raw Data workbook',type=['xlsx'])
@st.cache_data(show_spinner=False,ttl=3600)
def load(data):
    return prepare(BytesIO(data))
if upload is None:
    st.info('Upload an Excel workbook to generate Summary and Summary 2.')
    st.stop()
try:
    with st.spinner('Processing warehouse data…'):
        fact,groups,d,r,w=load(upload.getvalue())
except Exception as exc:
    st.error(f'Unable to process workbook: {exc}')
    st.stop()
if fact.empty:
    st.warning('No matching transactions found. Check codes, dates and delivery numbers.'); st.stop()
years=sorted(fact.Date.dropna().dt.year.unique().tolist(),reverse=True)
all_rows=summary(fact,groups)
def with_total(df):
    return pd.concat([df,df.sum(numeric_only=True).to_frame().T.rename(index={0:'Grand Total'})])
def display(df):
    st.dataframe(df.style.format(precision=2,thousands=',',na_rep='—',subset=df.select_dtypes('number').columns),use_container_width=True)
def display_detail(df):
    from html import escape
    colors={'Dispatch':'#00b050','Received':'#08265c','Diff':'#ff0000'}
    html='<table style="border-collapse:collapse;width:100%;max-width:760px;font-size:15px;color:#111;background:white"><thead><tr>'
    for label in ['Description']+list(df.columns):
        html+=f'<th style="border:1px solid #333;padding:5px;text-align:left">{escape(label)}</th>'
    html+='</tr></thead><tbody>'
    for label,row in df.iterrows():
        if label=='Rejected':
            html+='<tr><td colspan="4" style="height:16px"></td></tr>'
        bg=colors.get(label,'white')
        fg='white' if label in colors else ('#d00000' if label.startswith('Rejected') else '#111')
        border='1px solid #333' if label in colors else 'none'
        html+=f'<tr><td style="background:{bg};color:{fg};padding:5px;border:{border}">{escape(label)}</td>'
        for v in row:
            value='—' if pd.isna(v) else (f'{v:.2%}' if label=='Rejected %' else f'{v:.0%}' if label=='Total%' else f'{v:,.0f}')
            html+=f'<td style="text-align:right;padding:5px;border:{border}">{value}</td>'
        html+='</tr>'
    st.markdown(html+'</tbody></table>',unsafe_allow_html=True)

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
    month1,_=filters('summary')
    monthly1=summary(fact,groups,month1.start_time,month1.end_time)
    summary1=with_total(monthly1[METRICS[:6]])
    summary1.insert(0,'Starting Date',groups.dt.strftime('%d-%b-%Y').reindex(summary1.index).fillna(''))
    st.subheader(f'Group-wise summary — {month1.strftime("%B %Y")}'); display(summary1)
    total=detail(monthly1.sum()); recovery=total.loc['Received']/total.loc['Dispatch'].replace(0,float('nan'))
    st.write('Overall Percentage (Received / Dispatch)'); st.dataframe(recovery.to_frame().T.rename(index={0:'Overall Percentage'}).style.format('{:.2%}',na_rep='—'))
with t2:
    month,selected=filters('detail',True)
    monthly=summary(fact,groups,month.start_time,month.end_time)
    full_detail=detail(all_rows.loc[selected]); month_detail=detail(monthly.loc[selected])
    st.markdown(f'<div style="max-width:760px;background:#08265c;color:white;text-align:center;font-weight:bold;padding:8px;border-radius:3px">{escape(str(selected))}</div>',unsafe_allow_html=True)
    st.caption('Overall status — all available dates')
    display_detail(full_detail)
    st.write('')
    st.markdown(f'<div style="max-width:760px;background:#daf0d0;color:#111;padding:8px;display:flex;justify-content:space-between;border:1px solid #333"><span>Month Wise</span><strong>{month.strftime("%b-%y")}</strong></div>',unsafe_allow_html=True)
    display_detail(month_detail)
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
            ws.merge_range(0,0,0,3,heading,book.add_format({'bold':True,'align':'center','bg_color':'#08265c' if name=='Summary 2' else '#DAF0D0','font_color':'#FFFFFF' if name=='Summary 2' else '#111111'}))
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
                ws.write(0,j,c,book.add_format({'bold':True,'bg_color':'#173B50','font_color':'#FFFFFF','text_wrap':True}))
st.download_button('Download Excel report',output.getvalue(),'Warehouse_Report.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
