import streamlit as st
import pandas as pd
from io import BytesIO
from engine import prepare, summary, detail, METRICS

st.set_page_config(page_title='Warehouse Real Time',page_icon='📦',layout='wide')
st.title('Warehouse Real Time')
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
    numeric=df.select_dtypes('number').columns
    def row_style(row):
        if row.name=='Grand Total': return ['background-color:#16365c;color:white;font-weight:bold']*len(row)
        return ['background-color:#e8f7ef;color:#14532d' if c.startswith('D ') else 'background-color:#eaf2ff;color:#1e40af' if c.startswith('R ') else 'background-color:#f8fafc;color:#334155' for c in row.index]
    styled=df.style.apply(row_style,axis=1).format('{:,.0f}',subset=numeric,na_rep='—')
    st.dataframe(styled,use_container_width=True,height=min(600,38*(len(df)+1)+8))

def display_detail(df,heading,subtitle,monthly=False):
    from html import escape
    accent='#087f83' if monthly else '#17365d'
    colors={'Dispatch':('#e7f8ee','#147443'),'Received':('#eaf1ff','#234d9b'),'Diff':('#fff0ed','#b63b37'),'Total%':('#f1f5f9','#475569'),'Rejected':('#fff4e5','#9a5413'),'Rejected %':('#fff4e5','#9a5413')}
    html=f'<div style="max-width:720px;margin:12px auto 22px;border:1px solid #dce4ee;border-radius:15px;overflow:hidden;background:white;box-shadow:0 3px 12px #172b4d12;color:#172b4d"><div style="background:{accent};padding:13px 18px;color:white"><div style="font-size:12px;opacity:.85">{escape(subtitle)}</div><div style="font-size:18px;font-weight:700">{escape(heading)}</div></div><div style="padding:10px 14px 14px;overflow-x:auto"><table style="border-collapse:separate;border-spacing:0 4px;width:100%;font-size:13px;font-variant-numeric:tabular-nums"><thead><tr>'
    for i,label in enumerate(['Description']+list(df.columns)):
        html+=f'<th style="padding:6px 8px;color:#64748b;text-align:{"left" if i==0 else "right"};font-size:12px">{escape(label)}</th>'
    html+='</tr></thead><tbody>'
    for label,row in df.iterrows():
        bg,fg=colors[label]
        html+=f'<tr><td style="background:{bg};color:{fg};padding:8px;border-radius:7px 0 0 7px;font-weight:600">{escape(label)}</td>'
        for i,v in enumerate(row):
            value='—' if pd.isna(v) else (f'{v:.2%}' if label=='Rejected %' else f'{v:.0%}' if label=='Total%' else f'{v:,.0f}')
            html+=f'<td style="background:{bg};color:#172b4d;text-align:right;padding:8px;font-weight:500;white-space:nowrap;{ "border-radius:0 7px 7px 0" if i==len(row)-1 else ""}">{value}</td>'
        html+='</tr>'
    st.markdown(html+'</tbody></table></div></div>',unsafe_allow_html=True)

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
    summary1=with_total(monthly1[METRICS[:6]])
    summary1.insert(0,'Starting Date',groups.dt.strftime('%d-%b-%Y').reindex(summary1.index).fillna(''))
    st.subheader('Group-wise summary'); st.caption(period_label)
    st.markdown('🟩 Dispatch &nbsp;&nbsp; 🟦 Received',unsafe_allow_html=True)
    display(summary1)
    total=detail(monthly1.sum()); recovery=total.loc['Received']/total.loc['Dispatch'].replace(0,float('nan'))
    st.write('Overall Percentage (Received / Dispatch)')
    cols=st.columns(3)
    for col,(label,value) in zip(cols,recovery.items()):
        col.metric(label,'—' if pd.isna(value) else f'{value:.2%}')
with t2:
    month,selected=filters('detail',True)
    monthly=summary(fact,groups,month.start_time,month.end_time)
    full_detail=detail(all_rows.loc[selected]); month_detail=detail(monthly.loc[selected])
    st.subheader(str(selected))
    display_detail(full_detail,str(selected),'Overall status · All available dates')
    display_detail(month_detail,month.strftime('%B %Y'),'Month-wise status',True)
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
                ws.write(0,j,c,book.add_format({'bold':True,'bg_color':'#147443' if c.startswith('D ') else '#234D9B' if c.startswith('R ') else '#173B50','font_color':'#FFFFFF','text_wrap':True}))
            for i,(label,row) in enumerate(df.iterrows(),1):
                for j,v in enumerate([label]+list(row),0):
                    c=(["Group"]+list(df.columns))[j]
                    bg='#16365C' if label=='Grand Total' else '#E8F7EF' if c.startswith('D ') else '#EAF2FF' if c.startswith('R ') else '#F8FAFC'
                    fmt=book.add_format({'bg_color':bg,'font_color':'#FFFFFF' if label=='Grand Total' else '#172B4D','bold':label=='Grand Total','num_format':'#,##0'})
                    ws.write(i,j,v,fmt)
            ws.set_row(0,30)
st.download_button('Download Excel report',output.getvalue(),'Warehouse_Report.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
