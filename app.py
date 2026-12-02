    month1=c2.selectbox('Month',['All']+list(range(1,13)),format_func=lambda m: 'All' if m=='All' else calendar.month_name[m],key='summary_month')
    filtered=fact
    if year1!='All': filtered=filtered[filtered.Date.dt.year.eq(year1)]
    if month1!='All': filtered=filtered[filtered.Date.dt.month.eq(month1)]
    period_label=('All months' if month1=='All' else calendar.month_name[month1])+' · '+('All years' if year1=='All' else str(year1))
    monthly1=summary(filtered,groups)
    summary1=with_total(monthly1[METRICS[:6]])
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
        title.subheader('Group-wise summary')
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
