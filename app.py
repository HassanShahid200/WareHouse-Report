from functools import lru_cache
from pathlib import Path
from tempfile import TemporaryDirectory

import calendar
from html import escape
import re
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import streamlit as st
import streamlit.components.v1 as components

from engine import prepare, summary, customer_summary, month_wise_summary, filter_fact, detail, METRICS

NAVY = '#17365D'
GREEN = '#00B050'
DATE_RED = '#843B3B'
GROUP_HEADER = '#173B50'
SUMMARY_TOTAL = '#16365C'
SUMMARY_BODY = '#F8FAFC'
INK = '#101827'
RED = '#C00000'
COLUMN_HEADER = '#DFE6EF'
DETAIL_LABEL_COLORS = {
    'Dispatch': '#07532F', 'Received': NAVY, 'Diff': '#8C2020',
    'Total%': '#263244', 'Rejected': RED, 'Rejected %': RED,
}
SUMMARY_METRICS = [*METRICS[:3], 'R Pallet', 'R Top Frame', 'R Layer_Pad']
RECEIVED_LABELS = {'R Pallet': 'R Pallets', 'R Layer_Pad': 'R Layer Pads'}
TAB_OPTIONS = {
    'Summary': 'summary',
    'Summary 2': 'detail',
    'Month wise report': 'monthly',
    'Data audit': 'audit',
}

st.set_page_config(page_title='Warehouse Real Time', page_icon='📦', layout='wide')
st.markdown("""<style>
.block-container {padding-top: 2.8rem; padding-bottom: 1rem;}
[data-testid="stVerticalBlock"] {gap: .55rem;}
[data-testid="stToolbar"], [data-testid="stToolbarActions"], [data-testid="stMainMenu"], #MainMenu {display:none !important;}
.mw-wrap {overflow-x: auto; border: 1px solid #d9e1ea; border-radius: 6px; margin-top: .4rem;}
.mw-table {width: 100%; border-collapse: collapse; font: 14px system-ui, sans-serif; color: #101827; white-space: nowrap;}
.mw-table th, .mw-table td {padding: 7px 12px; border: 1px solid #e2e8f0; text-align: center;}
.mw-table th:first-child, .mw-table td:first-child {text-align: left; background: #ffffff; min-width: 130px;}
.mw-table .mw-disp {background: #E2EFDA;}
.mw-table .mw-ret {background: #EDEDED;}
.mw-table .mw-rej {background: #FFF2CC;}
.mw-table .mw-pal {background: #92D050; font-weight: 700;}
.mw-table .mw-lp {background: #D9D9D9; font-weight: 700;}
.mw-table .mw-top-disp {background: #E2EFDA; font-weight: 700;}
.mw-table .mw-top-ret {background: #EDEDED; font-weight: 700;}
.mw-table .mw-top-rej {background: #FFF2CC; font-weight: 700;}
.mw-table thead th {font-weight: 700;}
.mw-table tfoot td {font-weight: 700; border-top: 2px solid #cbd5e1;}
</style>""", unsafe_allow_html=True)
st.markdown('### Warehouse Real Time')
upload = st.sidebar.file_uploader('Raw Data workbook', type=['xlsx'])
st.sidebar.caption('Upload the six-sheet raw workbook. No Power Query refresh required.')

@st.cache_data(show_spinner=False, ttl=3600)
def load_customer_workbook(data):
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
        fact, groups, d, r, w = load_customer_workbook(upload.getvalue())
except Exception as exc:
    st.error(f'Unable to process workbook: {exc}')
    st.stop()
if fact.empty:
    st.warning('No matching transactions found. Check codes, dates and delivery numbers.')
    st.stop()

years = sorted(fact.Date.dropna().dt.year.unique().tolist(), reverse=True)
all_rows = summary(fact, groups)

def with_total(df):
    return pd.concat([df, df.sum(numeric_only=True).to_frame().T.rename(index={0: 'Grand Total'})])

def summary_header_color(column):
    if column == 'Group':
        return GROUP_HEADER
    if column == 'Starting Date':
        return DATE_RED
    return GREEN if column.startswith('D ') else NAVY

def format_selection(items, all_label, fmt_fn=str, max_show=3):
    if not items:
        return all_label
    labels = [fmt_fn(x) for x in items]
    if len(labels) <= max_show:
        return ', '.join(labels)
    return f'{", ".join(labels[:max_show])} +{len(labels) - max_show} more'

def period_info(sel_years, sel_months):
    y_sorted = sorted(sel_years)
    m_sorted = sorted(sel_months)
    if not y_sorted and not m_sorted:
        return 'All Years & Months', 'All', 'All periods status'
    if y_sorted and not m_sorted:
        y_txt = ', '.join(str(y) for y in y_sorted)
        y_key = '-'.join(str(y) for y in y_sorted)
        return f'All Months · {y_txt}', f'{y_key}_All', 'Year-wise status'
    if not y_sorted and m_sorted:
        m_txt = format_selection(m_sorted, 'All months', lambda m: calendar.month_name[m] if len(m_sorted) == 1 else calendar.month_abbr[m], max_show=4)
        m_key = '-'.join(f'{m:02d}' for m in m_sorted)
        return f'{m_txt} · All Years', f'All_{m_key}', 'Month-wise status'
    if len(y_sorted) == 1 and len(m_sorted) == 1:
        return f'{calendar.month_name[m_sorted[0]]} {y_sorted[0]}', f'{y_sorted[0]}-{m_sorted[0]:02d}', 'Month-wise status'
    y_txt = ', '.join(str(y) for y in y_sorted)
    m_txt = format_selection(m_sorted, 'All months', lambda m: calendar.month_abbr[m], max_show=4)
    y_key = '-'.join(str(y) for y in y_sorted)
    m_key = '-'.join(f'{m:02d}' for m in m_sorted)
    return f'{m_txt} · {y_txt}', f'{y_key}_{m_key}', 'Selected period status'

def render_month_wise_html(df):
    rows_html = []
    for name, row in df.iloc[:-1].iterrows():
        vals = [f'{v:,.0f}' for v in row]
        rows_html.append(
            f'<tr><td>{escape(str(name))}</td>'
            f'<td class="mw-disp">{vals[0]}</td><td class="mw-disp">{vals[1]}</td><td class="mw-disp">{vals[2]}</td>'
            f'<td class="mw-ret">{vals[3]}</td><td class="mw-ret">{vals[4]}</td><td class="mw-ret">{vals[5]}</td>'
            f'<td class="mw-rej">{vals[6]}</td><td class="mw-rej">{vals[7]}</td><td class="mw-rej">{vals[8]}</td></tr>'
        )
    tot = [f'{v:,.0f}' for v in df.iloc[-1]]
    return (
        '<div class="mw-wrap"><table class="mw-table">'
        '<thead>'
        '<tr><th></th><th colspan="3" class="mw-disp">Dispatches</th>'
        '<th colspan="3" class="mw-ret">Returned</th>'
        '<th colspan="3" class="mw-rej">Rejections</th></tr>'
        '<tr><th>Months</th>'
        '<th class="mw-pal">Pallets</th><th class="mw-lp">Layer pads</th><th class="mw-top-disp">Top Frames</th>'
        '<th class="mw-pal">Pallets</th><th class="mw-lp">Layer pads</th><th class="mw-top-ret">Top Frames</th>'
        '<th class="mw-pal">Pallets</th><th class="mw-lp">Layer pads</th><th class="mw-top-rej">Top Frames</th></tr>'
        '</thead>'
        f'<tbody>{"".join(rows_html)}</tbody>'
        '<tfoot><tr><td>Totals</td>'
        f'<td class="mw-pal">{tot[0]}</td><td class="mw-lp">{tot[1]}</td><td class="mw-top-disp">{tot[2]}</td>'
        f'<td class="mw-pal">{tot[3]}</td><td class="mw-lp">{tot[4]}</td><td class="mw-top-ret">{tot[5]}</td>'
        f'<td class="mw-pal">{tot[6]}</td><td class="mw-lp">{tot[7]}</td><td class="mw-top-rej">{tot[8]}</td>'
        '</tr></tfoot></table></div>'
    )

@lru_cache(maxsize=1)
def group_summary_widget():
    directory = TemporaryDirectory(prefix='warehouse-summary-')
    Path(directory.name, 'index.html').write_text("""
<!doctype html>
<html lang="en">
<meta charset="utf-8">
<style>
  body { margin: 0; font: 14px system-ui, sans-serif; }
  .table-wrap { overflow: auto; border-radius: 6px; }
  table { width: 100%; border-collapse: collapse; white-space: nowrap; }
  th, td { padding: 4px 8px; text-align: left; }
  th { color: white; }
  tbody td:nth-child(n+3), tfoot td:nth-child(n+3) { text-align: right; }
  tfoot { color: white; font-weight: bold; }
  input { vertical-align: middle; margin: 0 7px 0 0; cursor: pointer; }
</style>
<div id="report" class="table-wrap"></div>
<script>
const root = document.getElementById('report');
function send(type, fields = {}) {
  window.parent.postMessage({isStreamlitMessage: true, type, ...fields}, '*');
}
function add(row, tag, value) {
  const cell = row.appendChild(document.createElement(tag));
  cell.textContent = value;
  return cell;
}
window.addEventListener('message', ({data, source}) => {
  if (source !== window.parent || data?.type !== 'streamlit:render') return;
  const {columns, colors, rows, body, ink, total, height} = data.args;
  const table = document.createElement('table');
  const header = table.createTHead().insertRow();
  columns.forEach((name, i) => {
    const cell = add(header, 'th', name);
    cell.scope = 'col';
    cell.style.backgroundColor = colors[i];
  });
  const tbody = table.createTBody();
  tbody.style.backgroundColor = body;
  tbody.style.color = ink;
  const footer = table.createTFoot();
  footer.style.backgroundColor = total;
  rows.forEach((values, i) => {
    const isTotal = i === rows.length - 1;
    const row = (isTotal ? footer : tbody).insertRow();
    values.forEach((value) => add(row, 'td', value));
    if (!isTotal) {
      const box = document.createElement('input');
      box.type = 'checkbox';
      box.disabled = data.disabled;
      box.setAttribute('aria-label', 'View customers for ' + values[0]);
      box.addEventListener('change', () => {
        if (box.checked) {
          send('streamlit:setComponentValue', {value: values[0], dataType: 'json'});
        }
      });
      row.cells[0].prepend(box);
    }
  });
  root.style.maxHeight = height + 'px';
  root.replaceChildren(table);
  send('streamlit:setFrameHeight', {height: root.offsetHeight});
});
new ResizeObserver(() => {
  send('streamlit:setFrameHeight', {height: root.offsetHeight});
}).observe(root);
send('streamlit:componentReady', {apiVersion: 1});
</script>
</html>
""", encoding='utf-8')
    widget = components.declare_component('warehouse_group_summary', path=directory.name)
    return widget, directory

def show_group_summary(df, height):
    columns = ['Group', *df.columns]
    rows = [
        [str(group), str(row.iloc[0]), *(
            '—' if pd.isna(value) else f'{value:,.0f}' for value in row.iloc[1:]
        )]
        for group, row in df.iterrows()
    ]
    widget, _ = group_summary_widget()
    return widget(
        columns=columns, colors=[summary_header_color(column) for column in columns],
        rows=rows, body=SUMMARY_BODY, ink=INK, total=SUMMARY_TOTAL, height=height,
        key=f"warehouse_group_summary_{st.session_state.get('summary_table_visit', 0)}",
        default=None,
    )

def display(df, height, customer_view=False, **options):
    numeric = df.select_dtypes('number').columns
    if customer_view:
        dispatch = 'background-color:#fff1d6;color:#78350f'
        received = 'background-color:#f2e8ff;color:#581c87'
        neutral = 'background-color:#faf7ff;color:#3b245c'
        total = 'background-color:#593684;color:white;font-weight:bold'
    else:
        dispatch = received = neutral = f'background-color:#F8FAFC;color:{INK}'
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

def report_image(group, period_text, overall, monthly, panel_heading='Month-wise status'):
    scale = 2
    im = Image.new('RGB', (1000 * scale, 385 * scale), '#f3f6fa')
    draw = ImageDraw.Draw(im)
    def font(size, bold=False):
        try:
            return ImageFont.truetype('DejaVuSans-Bold.ttf' if bold else 'DejaVuSans.ttf', size * scale)
        except OSError:
            return ImageFont.load_default(size=size * scale)
    def rect(x, y, w, h, fill, r=0, outline=None):
        draw.rounded_rectangle((x * scale, y * scale, (x + w) * scale, (y + h) * scale), radius=r * scale, fill=fill, outline=outline, width=scale)
    def text(x, y, value, size=13, bold=False, color='#101827', anchor='lm'):
        draw.text((x * scale, y * scale), str(value), font=font(size, bold), fill=color, anchor=anchor)
    rect(12, 12, 976, 65, NAVY, 12)
    size = 24
    while draw.textlength(str(group), font=font(size, True)) > 930 * scale and size > 10:
        size -= 1
    text(500, 34, group, size, True, 'white', 'mm')
    text(500, 59, 'PACKAGING MATERIAL STATUS  |  ' + str(period_text).upper(), 11, False, '#ffffff', 'mm')
    for x, df, heading, sub, accent in [
        (12, overall, 'Overall status', 'All available dates', NAVY),
        (506, monthly, panel_heading, period_text, GREEN),
    ]:
        rect(x, 88, 482, 265, 'white', 12, '#dce4ee')
        rect(x + 10, 94, 462, 26, accent, 5)
        text(x + 14, 107, heading, 16, True, 'white')
        text(x + 468, 107, sub, 11, False, 'white', 'rm')
        rect(x + 10, 125, 462, 28, COLUMN_HEADER, 5)
        ends = [x + 250, x + 355, x + 464]
        text(x + 18, 139, 'Description', 12, True, INK)
        for end, label in zip(ends, df.columns):
            text(end, 139, label, 12, True, INK, 'rm')
        for i, (label, row) in enumerate(df.iterrows()):
            y = 158 + i * 30
            text(x + 18, y + 13.5, label, 13, True, DETAIL_LABEL_COLORS[label])
            for end, v in zip(ends, row):
                value = '-' if pd.isna(v) else (f'{v:.2%}' if label == 'Rejected %' else f'{v:.0%}' if label == 'Total%' else f'{v:,.0f}')
                color = RED if label.startswith('Rejected') or (label == 'Diff' and pd.notna(v) and v < 0) else INK
                text(end, y + 13.5, value, 13, True, color, 'rm')
    text(500, 369, 'Warehouse Real Time  |  Quantities in units', 11, False, '#344256', 'mm')
    out = BytesIO()
    im.save(out, format='PNG')
    return out.getvalue()

def detail_number_format(label):
    formats = {'Rejected %': '0.00%', 'Total%': '0%', 'Diff': '#,##0;[Red]-#,##0;0'}
    return {
        'font_color': RED if label.startswith('Rejected') else INK,
        'num_format': formats.get(label, '#,##0'),
    }

def report_filename(group, period_key):
    return re.sub(r'[^\w.-]+', '_', str(group)).strip('_') + '_' + str(period_key) + '.png'

def all_party_excel(group_names, period_text, overall, monthly, panel_heading='Month-wise status'):
    out = BytesIO()
    with pd.ExcelWriter(out, engine='xlsxwriter', engine_kwargs={'options': {'strings_to_formulas': False, 'strings_to_urls': False}}) as writer:
        book = writer.book
        title = book.add_format({'bold': True, 'font_size': 16, 'bg_color': NAVY, 'font_color': '#FFFFFF', 'align': 'center', 'valign': 'vcenter'})
        sub = book.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': NAVY, 'align': 'center', 'valign': 'vcenter'})
        month_sub = book.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': GREEN, 'align': 'center', 'valign': 'vcenter'})
        head = book.add_format({'bold': True, 'font_color': '#101827', 'bg_color': COLUMN_HEADER, 'align': 'center', 'border': 1, 'border_color': '#CBD5E1'})
        formats = {}
        for label, color in DETAIL_LABEL_COLORS.items():
            base = {'bold': True, 'border': 1, 'border_color': '#D5DEE8', 'valign': 'vcenter'}
            formats[label, 0] = book.add_format({**base, 'font_color': color})
            formats[label, 1] = book.add_format({**base, 'align': 'right', **detail_number_format(label)})
        used = set()
        for group in group_names:
            name = re.sub(r"[\[\]:*?/\\]", ' ', str(group)).strip(" '")[:31] or 'Party'
            candidate = name; i = 2
            while candidate.lower() in used:
                suffix = f' ({i})'; candidate = name[:31 - len(suffix)] + suffix; i += 1
            used.add(candidate.lower())
            ws = book.add_worksheet(candidate); writer.sheets[candidate] = ws
            ws.hide_gridlines(2); ws.set_zoom(90)
            ws.set_column('A:A', 19); ws.set_column('B:D', 14); ws.set_column('E:E', 3); ws.set_column('F:F', 19); ws.set_column('G:I', 14)
            ws.merge_range('A1:I1', str(group), title); ws.set_row(0, 32)
            ws.merge_range('A3:D3', 'Overall status | All available dates', sub)
            ws.merge_range('F3:I3', f'{panel_heading} | {period_text}', month_sub); ws.set_row(2, 24)
            for offset, df in [(0, detail(overall.loc[group])), (5, detail(monthly.loc[group]))]:
                for j, col in enumerate(['Description'] + list(df.columns)):
                    ws.write(3, offset + j, col, head)
                for k, (label, row) in enumerate(df.iterrows(), 4):
                    ws.set_row(k, 23); ws.write(k, offset, label, formats[label, 0])
                    for j, v in enumerate(row, 1):
                        if pd.notna(v):
                            ws.write_number(k, offset + j, float(v), formats[label, 1])
                        else:
                            ws.write_blank(k, offset + j, None, formats[label, 1])
            ws.set_landscape(); ws.set_paper(9); ws.fit_to_pages(1, 1); ws.print_area('A1:I10'); ws.center_horizontally(); ws.set_margins(.25, .25, .4, .4)
    return out.getvalue()

def write_month_wise_sheet(writer, df, filter_label):
    book = writer.book
    ws = book.add_worksheet('Month wise report')
    writer.sheets['Month wise report'] = ws
    ws.set_column('A:A', 18)
    ws.set_column('B:J', 14)
    f_disp = book.add_format({'bold': True, 'align': 'center', 'bg_color': '#E2EFDA', 'border': 1, 'border_color': '#D5DEE8'})
    f_ret = book.add_format({'bold': True, 'align': 'center', 'bg_color': '#EDEDED', 'border': 1, 'border_color': '#D5DEE8'})
    f_rej = book.add_format({'bold': True, 'align': 'center', 'bg_color': '#FFF2CC', 'border': 1, 'border_color': '#D5DEE8'})
    f_pal = book.add_format({'bold': True, 'align': 'center', 'bg_color': '#92D050', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'})
    f_lp = book.add_format({'bold': True, 'align': 'center', 'bg_color': '#D9D9D9', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'})
    f_top = [
        book.add_format({'bold': True, 'align': 'center', 'bg_color': '#E2EFDA', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'}),
        book.add_format({'bold': True, 'align': 'center', 'bg_color': '#EDEDED', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'}),
        book.add_format({'bold': True, 'align': 'center', 'bg_color': '#FFF2CC', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'}),
    ]
    f_lbl = book.add_format({'bold': True, 'border': 1, 'border_color': '#D5DEE8'})
    f_month = book.add_format({'border': 1, 'border_color': '#D5DEE8'})
    f_body = [
        book.add_format({'align': 'center', 'bg_color': '#E2EFDA', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'}),
        book.add_format({'align': 'center', 'bg_color': '#EDEDED', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'}),
        book.add_format({'align': 'center', 'bg_color': '#FFF2CC', 'border': 1, 'border_color': '#D5DEE8', 'num_format': '#,##0'}),
    ]
    ws.write(0, 0, filter_label, f_lbl)
    ws.merge_range(0, 1, 0, 3, 'Dispatches', f_disp)
    ws.merge_range(0, 4, 0, 6, 'Returned', f_ret)
    ws.merge_range(0, 7, 0, 9, 'Rejections', f_rej)
    ws.write(1, 0, 'Months', f_lbl)
    for g in range(3):
        base = 1 + g * 3
        ws.write(1, base, 'Pallets', f_pal)
        ws.write(1, base + 1, 'Layer pads', f_lp)
        ws.write(1, base + 2, 'Top Frames', f_top[g])
    for r_idx, (label, row) in enumerate(df.iterrows(), 2):
        is_total = label == 'Totals'
        ws.write(r_idx, 0, label, f_lbl if is_total else f_month)
        for c_idx, val in enumerate(row):
            g = c_idx // 3
            pos = c_idx % 3
            fmt = (f_pal if pos == 0 else f_lp if pos == 1 else f_top[g]) if is_total else f_body[g]
            ws.write_number(r_idx, c_idx + 1, float(val), fmt)

t1, t2, t_month, t3 = st.tabs(['Summary', 'Summary 2', 'Month wise report', 'Data audit'])

with t1:
    c1, c2, c3 = st.columns(3)
    years1 = c1.multiselect('Year', years, default=[], placeholder='All years', key='summary_years')
    months1 = c2.multiselect('Month', list(range(1, 13)), default=[], format_func=lambda m: calendar.month_name[m], placeholder='All months', key='summary_months')
    groups1 = c3.multiselect('Group (Parties)', groups.index.tolist(), default=[], placeholder='All groups', key='summary_groups')
    filtered = filter_fact(fact, years=years1, months=months1, groups=groups1)
    active_groups1 = groups.loc[groups1] if groups1 else groups
    period_label = ' · '.join([
        format_selection(sorted(months1), 'All months', lambda m: calendar.month_name[m]),
        format_selection(sorted(years1), 'All years'),
        format_selection(groups1, 'All groups', max_show=2),
    ])
    monthly1 = summary(filtered, active_groups1)
    summary1 = with_total(monthly1[SUMMARY_METRICS]).rename(columns=RECEIVED_LABELS)
    summary1.insert(0, 'Starting Date', active_groups1.dt.strftime('%d-%b-%Y').reindex(summary1.index).fillna(''))
    table_height = min(600, 38 * (len(summary1) + 1) + 8)
    selected_group = st.session_state.get('summary_drilldown_group')
    title, action = st.columns([5, 1], vertical_alignment='center')
    if selected_group in monthly1.index:
        title.subheader(f'Customer breakdown · {selected_group}')
        if action.button('← Back to groups', key='summary_back'):
            del st.session_state['summary_drilldown_group']
            st.session_state['summary_table_visit'] = st.session_state.get('summary_table_visit', 0) + 1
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

        group = show_group_summary(summary1, table_height)
        if group in monthly1.index:
            st.session_state['summary_drilldown_group'] = group
            st.rerun()
    total = detail(monthly1.sum())
    recovery = total.loc['Received'] / total.loc['Dispatch'].replace(0, float('nan'))
    st.write('Overall Percentage (Received / Dispatch)')
    cols = st.columns(3)
    for col, (label, value) in zip(cols, recovery.items()):
        col.metric(label, '—' if pd.isna(value) else f'{value:.2%}')

with t2:
    d1, d2, d3 = st.columns(3)
    groups2 = d1.multiselect('Group (Parties)', groups.index.tolist(), default=[], placeholder='All groups', key='detail_groups')
    years2 = d2.multiselect('Year', years, default=[], placeholder='All years', key='detail_years')
    months2 = d3.multiselect('Month', list(range(1, 13)), default=[], format_func=lambda m: calendar.month_name[m], placeholder='All months', key='detail_months')
    active_groups2 = groups2 if groups2 else groups.index.tolist()
    filtered2 = filter_fact(fact, years=years2, months=months2)
    period2_text, period2_key, panel2_heading = period_info(years2, months2)
    monthly = summary(filtered2, groups)
    selected_label = (
        active_groups2[0] if len(active_groups2) == 1
        else ('All Groups' if not groups2 else format_selection(active_groups2, 'All Groups', max_show=2))
    )
    full_detail = detail(all_rows.loc[active_groups2].sum())
    month_detail = detail(monthly.loc[active_groups2].sum())
    report = report_image(selected_label, period2_text, full_detail, month_detail, panel2_heading)
    st.image(report, use_container_width=True)
    a, b, c = st.columns(3)
    a.download_button('Download party image (PNG)', report, report_filename(selected_label, period2_key), 'image/png', key='party_png', use_container_width=True)
    archive = BytesIO()
    with ZipFile(archive, 'w', ZIP_DEFLATED) as z:
        for grp in active_groups2:
            z.writestr(report_filename(grp, period2_key), report_image(grp, period2_text, detail(all_rows.loc[grp]), detail(monthly.loc[grp]), panel2_heading))
    b.download_button('Download selected party images (ZIP)', archive.getvalue(), f'Party_Reports_{period2_key}.zip', 'application/zip', key='all_png', use_container_width=True)
    c.download_button('Download selected parties (Excel)', all_party_excel(active_groups2, period2_text, all_rows, monthly, panel2_heading), f'Parties_Summary_2_{period2_key}.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='all_excel', use_container_width=True)

with t_month:
    mw_c1, mw_c2, mw_c3 = st.columns(3)
    month_wise_years = mw_c1.multiselect('Year', years, default=[], placeholder='All years', key='month_wise_years')
    month_wise_groups = mw_c2.multiselect('Group (Parties)', groups.index.tolist(), default=[], placeholder='All groups', key='month_wise_groups')
    cust_scope = fact if not month_wise_groups else fact[fact['Group'].isin(month_wise_groups)]
    mw_customers = sorted(cust_scope['Customer Name'].dropna().astype(str).unique().tolist())
    month_wise_customers = mw_c3.multiselect('Customer', mw_customers, default=[], placeholder='All customers', key='month_wise_customers')
    month_wise_df = month_wise_summary(fact, month_wise_years, month_wise_groups, month_wise_customers)
    mw_caption = ' · '.join([
        format_selection(sorted(month_wise_years), 'All years'),
        format_selection(month_wise_groups, 'All groups', max_show=2),
        format_selection(month_wise_customers, 'All customers', max_show=2),
    ])
    st.caption(mw_caption)
    st.markdown(render_month_wise_html(month_wise_df), unsafe_allow_html=True)

with t3:
    st.write(f'Included rows: Dispatch {len(d):,} | Received {len(r):,} | Warehouse receiving {len(w):,}')
    for label, df in [('Dispatch', d), ('Received', r), ('Warehouse receiving', w)]:
        with st.expander(label):
            st.dataframe(df, use_container_width=True)

output = BytesIO()
with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
    sheets = {'Summary': summary1, 'Summary 2': full_detail, 'Month wise': month_detail}
    for name, df in sheets.items():
        df.to_excel(writer, sheet_name=name)
        ws = writer.sheets[name]; book = writer.book
        ws.freeze_panes(1, 1); ws.set_column(0, 0, 38); ws.set_column(1, len(df.columns), 19, book.add_format({'num_format': '#,##0.00'}))
        if name in ['Summary 2', 'Month wise']:
            heading = selected_label if name == 'Summary 2' else f'{selected_label} | {panel2_heading} — {period2_text}'
            ws.merge_range(0, 0, 0, 3, heading, book.add_format({'bold': True, 'align': 'center', 'bg_color': NAVY if name == 'Summary 2' else GREEN, 'font_color': '#FFFFFF'}))
            ws.freeze_panes(2, 1)
            for j, c in enumerate(['Description'] + list(df.columns)):
                ws.write(1, j, c, book.add_format({'bold': True, 'border': 1, 'bg_color': COLUMN_HEADER, 'font_color': INK}))
            for i, (label, row) in enumerate(df.iterrows(), 2):
                if label.startswith('Rejected'):
                    i += 1
                border = int(label in ('Dispatch', 'Received', 'Diff'))
                fmt = book.add_format({'font_color': DETAIL_LABEL_COLORS[label], 'border': border})
                ws.write(i, 0, label, fmt)
                cellfmt = book.add_format({**detail_number_format(label), 'border': border})
                for j, v in enumerate(row, 1):
                    if pd.notna(v):
                        ws.write_number(i, j, float(v), cellfmt)
                    else:
                        ws.write_blank(i, j, None, cellfmt)
            for j in range(4):
                ws.write_blank(6, j, None, book.add_format())
        else:
            for j, c in enumerate(['Group'] + list(df.columns)):
                ws.write(0, j, c, book.add_format({'bold': True, 'bg_color': summary_header_color(c), 'font_color': '#FFFFFF', 'text_wrap': True}))
            for i, (label, row) in enumerate(df.iterrows(), 1):
                for j, v in enumerate([label] + list(row), 0):
                    style = {'bg_color': SUMMARY_BODY, 'font_color': INK, 'num_format': '#,##0'}
                    if label == 'Grand Total':
                        style.update(bg_color=SUMMARY_TOTAL, font_color='#FFFFFF', bold=True)
                    fmt = book.add_format(style)
                    ws.write(i, j, v, fmt)
            ws.set_row(0, 30)
    write_month_wise_sheet(writer, month_wise_df, mw_caption)

st.download_button('Download Excel report', output.getvalue(), 'Warehouse_Report.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# Server-side export: the customer gets only a standalone report viewer.
from html_export import build_html
from mobile_export import build_static_html, build_pdf

st.divider()
st.subheader('Shareable Warehouse Report')
st.caption('Interactive HTML for browsers, static HTML for iPhone previews, or PDF for universal viewing. No workbook generator included.')

selected_tab_labels = st.multiselect(
    'Select tabs to include in Interactive HTML',
    list(TAB_OPTIONS.keys()),
    default=list(TAB_OPTIONS.keys()),
    key='html_selected_tabs',
)
selected_tabs = [TAB_OPTIONS[label] for label in selected_tab_labels]

if 'audit' in selected_tabs:
    include_audit = st.checkbox('Include detailed calculation audit', value=True, key='html_include_audit')
    if include_audit:
        st.caption('Audit contains transaction-level data and customer/vendor references. Share only with authorized recipients.')
else:
    include_audit = False

@st.cache_data(show_spinner=False, ttl=3600)
def cached_html(fact, groups, d, r, w, workbook_bytes, source, include_audit, view, tabs):
    return build_html(fact, groups, d, r, w, workbook_bytes, source, include_audit, view, tabs=tabs)

if not selected_tabs:
    st.warning('Select at least one tab above to generate the Interactive HTML report.')
else:
    try:
        with st.spinner('Preparing shareable HTML report…'):
            html_report = cached_html(
                fact, groups, d, r, w, upload.getvalue(), upload.name, include_audit,
                {
                    'tab': selected_tabs[0],
                    'sy': [str(y) for y in years1],
                    'sm': [str(m) for m in months1],
                    'sg': [str(g) for g in groups1],
                    'dg': [str(g) for g in groups2],
                    'dy': [str(y) for y in years2],
                    'dm': [str(m) for m in months2],
                    'my': [str(y) for y in month_wise_years],
                    'mg': [str(g) for g in month_wise_groups],
                    'mc': [str(c) for c in month_wise_customers],
                    'drill': st.session_state.get('summary_drilldown_group'),
                },
                tuple(selected_tabs),
            )
        st.download_button('Download Interactive HTML', html_report, 'Warehouse_Report.html',
                           'text/html', key='standalone_html', use_container_width=True)
        @st.cache_data(show_spinner=False, ttl=3600)
        def cached_static(summary_df, period_label, all_rows, monthly, active_groups, period_text, html_report, include_audit, panel_heading):
            details = [(g, detail(all_rows.loc[g]), detail(monthly.loc[g])) for g in active_groups]
            return build_static_html(summary_df, period_label, details, period_text, html_report, include_audit, panel_heading)
        static_report = cached_static(summary1, period_label, all_rows, monthly, tuple(active_groups2), period2_text, html_report, include_audit, panel2_heading)
        st.download_button('Download iPhone-Friendly HTML', static_report, 'Warehouse_Report_iPhone.html',
                           'text/html', key='static_html', use_container_width=True)
        st.caption('iPhone HTML contains fixed Summary filters and selected groups for the Summary 2 period; no JavaScript required.')
        @st.cache_data(show_spinner=False, ttl=3600)
        def cached_pdf(summary_df, period_label, all_rows, monthly, active_groups, period_text, panel_heading):
            images = [(g, report_image(g, period_text, detail(all_rows.loc[g]), detail(monthly.loc[g]), panel_heading)) for g in active_groups]
            return build_pdf(summary_df, period_label, images, period_text)
        pdf_report = cached_pdf(summary1, period_label, all_rows, monthly, tuple(active_groups2), period2_text, panel2_heading)
        st.download_button('Download PDF Report', pdf_report, 'Warehouse_Report.pdf',
                           'application/pdf', key='pdf_report', use_container_width=True)
        st.caption('PDF includes Summary and selected parties for the chosen period. No audit pages are included.')
    except Exception as e:
        st.error(f'Unable to prepare HTML report: {e}')
