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
months=sorted(fact.Date.dropna().dt.to_period('M').unique(),reverse=True)
month=st.sidebar.selectbox('Reporting month',months,format_func=lambda p:p.strftime('%B %Y'))
selected=st.sidebar.selectbox('Customer group',groups.index)
all_rows=summary(fact,groups)
monthly=summary(fact,groups,month.start_time,month.end_time)
def with_total(df):
    return pd.concat([df,df.sum(numeric_only=True).to_frame().T.rename(index={0:'Grand Total'})])
def display(df):
    st.dataframe(df.style.format(precision=2,thousands=',',na_rep='—',subset=df.select_dtypes('number').columns),use_container_width=True)
def display_detail(df):
    st.dataframe(df.style.format('{:,.2f}',na_rep='—').format('{:.2%}',subset=pd.IndexSlice[['Total%','Rejected %'],:]),use_container_width=True)
summary1=with_total(monthly[METRICS[:6]])
summary1.insert(0,'Starting Date',groups.dt.strftime('%d-%b-%Y').reindex(summary1.index).fillna(''))
full_detail=detail(all_rows.loc[selected]); month_detail=detail(monthly.loc[selected])
cols=st.columns(3)
for col,label,k in zip(cols,['Pallet recovery','Top frame recovery','Layer pad recovery'],['Pallets','Top Frame','Layerpads']):
    a=month_detail.loc['Dispatch',k]; b=month_detail.loc['Received',k]; col.metric(label,f'{b/a:.1%}' if a else '—')
t1,t2,t3=st.tabs(['Summary','Summary 2','Data audit'])
with t1:
    st.subheader(f'Group-wise summary — {month.strftime("%B %Y")}'); display(summary1)
    total=detail(monthly.sum()); recovery=total.loc['Received']/total.loc['Dispatch'].replace(0,float('nan'))
    st.write('Overall Percentage (Received / Dispatch)'); st.dataframe(recovery.to_frame().T.rename(index={0:'Overall Percentage'}).style.format('{:.2%}',na_rep='—'))
with t2:
    st.subheader('All groups — full status'); display(with_total(all_rows))
    st.subheader(selected)
    left,right=st.columns(2)
    with left:
        st.markdown('**Full status**'); display_detail(full_detail)
    with right:
        st.markdown(f'**Month wise — {month.strftime("%B %Y")}**'); display_detail(month_detail)
    st.subheader('All groups — selected month'); display(with_total(monthly))
with t3:
    st.write(f'Included rows: Dispatch {len(d):,} | Received {len(r):,} | Warehouse receiving {len(w):,}')
    for label,df in [('Dispatch',d),('Received',r),('Warehouse receiving',w)]:
        with st.expander(label): st.dataframe(df,use_container_width=True)
st.sidebar.warning('Verify the layer-pad rule: the 20-layer divisor and Mehran exclusion were inferred, not fully visible in the supplied DAX screenshot.')
output=BytesIO()
with pd.ExcelWriter(output,engine='xlsxwriter') as writer:
    sheets={'Summary':summary1,'Summary 2':with_total(all_rows),'Monthly groups':with_total(monthly),'Full status':full_detail,'Month wise':month_detail}
    for name,df in sheets.items():
        df.to_excel(writer,sheet_name=name)
        ws=writer.sheets[name]; book=writer.book
        ws.freeze_panes(1,1); ws.set_column(0,0,38); ws.set_column(1,len(df.columns),19,book.add_format({'num_format':'#,##0.00'}))
        for j,c in enumerate(['Group' if name not in ['Full status','Month wise'] else 'Description']+list(df.columns)):
            ws.write(0,j,c,book.add_format({'bold':True,'bg_color':'#173B50','font_color':'#FFFFFF','text_wrap':True}))
        if name in ['Full status','Month wise']:
            for label in ['Total%','Rejected %']:
                pos=df.index.get_loc(label)+1
                for j,v in enumerate(df.loc[label],1):
                    if pd.notna(v): ws.write_number(pos,j,float(v),book.add_format({'num_format':'0.00%'}))
st.download_button('Download Excel report',output.getvalue(),'Warehouse_Report.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
