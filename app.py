"""Environmental Tag Map Automator. Run: streamlit run app.py"""
import io
import re
from collections import defaultdict
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st

st.set_page_config(page_title='Tag Map Automator', page_icon='🏷️', layout='wide')

NUM = re.compile(r'^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)\s*(.*?)\s*$')
DEPTH = re.compile(r'(?i)(?:depth|interval|ft\s*bgs|feet\s*below)')


def exceedance(result, level):
    """Detected numeric result strictly greater than numeric screening level."""
    if result is None or level is None:
        return False
    text = str(result).strip()
    if not text or text.startswith('<') or text.startswith('≤'):
        return False
    match = NUM.match(text)
    if not match:
        return False
    qualifiers = match.group(2).upper().split()
    # U/UJ are nondetects; R is rejected. J, J+ and J- are estimated detects.
    if any(q in {'U', 'UJ', 'R'} or q.startswith('U') for q in qualifiers):
        return False
    try:
        return float(match.group(1)) > float(str(level).replace(',', ''))
    except (ValueError, TypeError):
        return False


def text(value):
    return '' if value is None else str(value).strip()


def display_date(value):
    if isinstance(value, (datetime, date)):
        return value.strftime('%Y-%m-%d')
    if not value:
        return ''
    return str(value).split('T')[0].split(' ')[0]


def read_table(content):
    wb = openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 6:
        raise ValueError('The sheet must contain sample metadata in rows 1-4 and analytes starting in row 5.')
    # Example_Table format: A1 location, A2 sample name, A3 parent, A4 date;
    # A5 analyte, B5 screening level, C5 units, D onward samples.
    metadata = {}
    for i, row in enumerate(rows[:5]):
        label = text(row[0]).lower()
        if label:
            metadata[label] = i
    locrow = next((i for k, i in metadata.items() if 'location' in k), 0)
    samplerow = next((i for k, i in metadata.items() if 'sample name' in k or 'sample id' in k), 1)
    parentrow = next((i for k, i in metadata.items() if 'parent' in k), 2)
    daterow = next((i for k, i in metadata.items() if 'date' in k), 3)
    depthrow = next((i for k, i in metadata.items() if DEPTH.search(k)), None)
    headerrow = next((i for i, row in enumerate(rows[:15]) if text(row[0]).lower() == 'analyte'), 4)
    samples = []
    max_cols = max(len(r) for r in rows)
    for col in range(3, max_cols):
        loc = text(rows[locrow][col]) if col < len(rows[locrow]) else ''
        sample_id = text(rows[samplerow][col]) if col < len(rows[samplerow]) else ''
        if not loc and not sample_id:
            continue
        parent = text(rows[parentrow][col]) if col < len(rows[parentrow]) else ''
        raw_date = rows[daterow][col] if col < len(rows[daterow]) else None
        depth = text(rows[depthrow][col]) if depthrow is not None and col < len(rows[depthrow]) else ''
        samples.append(dict(col=col, location=loc, sample_id=sample_id or loc,
                            parent=parent, date=display_date(raw_date), depth=depth))
    analytes = []
    group = ''
    for row in rows[headerrow + 1:]:
        name = text(row[0]) if row else ''
        if not name or name.lower().startswith(('notes:', 'cells exceeding', '-- =', 'mg/l =', 'µg/l =')):
            continue
        if re.match(r'^(?:J[+-]?|R|U|NSL)\s*=', name, re.I):
            continue
        level = row[1] if len(row) > 1 else None
        unit = text(row[2]) if len(row) > 2 else ''
        if level is None and not unit:
            group = name
            continue
        if not unit and not level:
            continue
        analytes.append(dict(name=name, level=level, unit=unit, group=group,
                             values={s['col']: row[s['col']] if s['col'] < len(row) else None for s in samples}))
    if not samples or not analytes:
        raise ValueError('No samples or analytes found. Expected the Example_Table.xlsx layout.')
    return samples, analytes


def sort_with_parents(selected, all_samples):
    by_id = defaultdict(list)
    for s in all_samples:
        by_id[s['sample_id']].append(s)
    expanded = {s['col']: s for s in selected}
    for s in selected:
        for child in all_samples:
            if child['parent'] == s['sample_id']:
                expanded[child['col']] = child
            if s['parent'] and child['sample_id'] == s['parent']:
                expanded[child['col']] = child
    items = list(expanded.values())
    children = defaultdict(list)
    for s in items:
        if s['parent']:
            children[s['parent']].append(s)
    ordered, seen = [], set()
    def add(s):
        if s['col'] in seen:
            return
        seen.add(s['col'])
        ordered.append(s)
        for child in children[s['sample_id']]:
            add(child)
    for s in items:
        if not s['parent'] or s['parent'] not in {x['sample_id'] for x in items}:
            add(s)
    for s in items:
        add(s)
    return ordered


def format_tag_date(value, fmt):
    try:
        return datetime.strptime(value[:10], '%Y-%m-%d').strftime(fmt)
    except (ValueError, TypeError, AttributeError):
        return value


def make_workbook(samples, analytes, highlight=True, show_ids=True, show_depth=True, show_parent=False,
                  header_color='E0E0E0', exceed_color='CCCCCC', font_size=10, font_name='Times New Roman', date_format='%Y-%m-%d', name_map=None, bold_exceed=True, border_color='777777'):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Tags'
    ws.column_dimensions['A'].width = 34
    ws.column_dimensions['B'].width = 27
    edge = Side(style='thin', color=border_color)
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    row = 1
    for sample in samples:
        # Separate, bordered metadata rows. No parent ID is printed.
        metadata = [('Location ID', sample['location']), ('Sample Name', sample['sample_id'])]
        if show_depth and sample['depth']:
            metadata.append(('Sample Depth', sample['depth']))
        for offset, (label, value) in enumerate(metadata):
            for col, entry in ((1, label), (2, value)):
                c = ws.cell(row + offset, col, entry)
                c.fill = PatternFill('solid', fgColor=header_color)
                c.font = Font(name=font_name, size=font_size, bold=True)
                c.alignment = Alignment(horizontal='left' if col == 1 else 'center',
                                        vertical='center', wrap_text=True)
                c.border = border
            ws.row_dimensions[row + offset].height = 23
        header_row = row + len(metadata)
        for col, value in ((1, 'Analyte'), (2, format_tag_date(sample['date'], date_format))):
            c = ws.cell(header_row, col, value)
            c.fill = PatternFill('solid', fgColor=header_color)
            c.font = Font(name=font_name, size=font_size, bold=True)
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = border
        for j, analyte in enumerate(analytes, start=header_row + 1):
            raw = analyte['values'].get(sample['col'])
            for col, value in ((1, (name_map or {}).get(analyte['name'], analyte['name'])), (2, raw)):
                c = ws.cell(j, col, value)
                c.font = Font(name=font_name, size=font_size)
                c.border = border
                c.alignment = Alignment(horizontal='left' if col == 1 else 'center', vertical='center')
            if highlight and exceedance(raw, analyte['level']):
                c = ws.cell(j, 2)
                c.fill = PatternFill('solid', fgColor=exceed_color)
                c.font = Font(name=font_name, size=font_size, bold=bold_exceed)
        row = header_row + len(analytes) + 3  # two blank rows between tags
    ws.sheet_view.showGridLines = True
    ws.print_options.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


st.markdown("# 🏷️ Tag Generator")
st.divider()
st.subheader('File Selection')
file_has_depth = st.checkbox('File contains sample depth information', value=False,
                             help='Enable if your input table includes a row labeled Sample Depth or Depth Interval.')
upload = st.file_uploader('Select Excel File', type=['xlsx'])
if not upload:
    st.info('📁 Please select an Excel file to begin')
    st.stop()
try:
    samples, analytes = read_table(upload.getvalue())
except Exception as exc:
    st.error(f'Unable to read the uploaded table: {exc}')
    st.stop()
if file_has_depth and not any(s['depth'] for s in samples):
    st.warning('No labeled depth row was found in the input file.')

c1, c2, c3 = st.columns(3)
locations = sorted(set(s['location'] for s in samples if s['location']))
groups = sorted(set(a['group'] for a in analytes if a['group']))
dates = sorted(set(s['date'] for s in samples if s['date']))
with c1:
    chosen_locations = st.multiselect('Locations', locations, default=locations)
with c2:
    chosen_groups = st.multiselect('Analytical groups (optional)', groups)
    possible = [a for a in analytes if not chosen_groups or a['group'] in chosen_groups]
    chosen_analytes = st.multiselect('Analytes', list(dict.fromkeys(a['name'] for a in possible)),
                                    default=list(dict.fromkeys(a['name'] for a in possible)))
with c3:
    chosen_dates = st.multiselect('Sampling dates', dates, default=dates)

with st.sidebar:
    st.header('⚙️ Customization Options')
    with st.expander('📝 Analyte Name Mapping'):
        st.caption('Optional: rename analytes in exported tags. Leave blank to keep original names.')
        mapping_text = st.text_area('Mappings (one per line: Original = Display)', value='', height=100)
        name_map = {}
        for line in mapping_text.splitlines():
            if '=' in line:
                old, new = line.split('=', 1)
                if old.strip() and new.strip():
                    name_map[old.strip()] = new.strip()
    with st.expander('🗓️ Date Format'):
        date_choice = st.selectbox('Sample date format',
                                   ['YYYY-MM-DD', 'MM/DD/YYYY', 'MM/DD/YY', 'DD-MMM-YYYY'])
        date_format = {'YYYY-MM-DD':'%Y-%m-%d', 'MM/DD/YYYY':'%m/%d/%Y',
                       'MM/DD/YY':'%m/%d/%y', 'DD-MMM-YYYY':'%d-%b-%Y'}[date_choice]
    with st.expander('🏷️ Tag Format Options'):
        include_fd = st.checkbox('Include FDs and parent samples', value=True)
        show_depth = st.checkbox('Show sample depths when available', value=True)
        st.caption('Location ID and Sample Name appear on separate bordered rows.')
    with st.expander('⚠️ Exceedance Handling'):
        highlight = st.checkbox('Highlight screening-level exceedances', value=True)
        bold_exceed = st.checkbox('Bold exceedance results', value=True)
        st.caption('Detected J, J+, and J- results exceeding screening levels are included; U/UJ and R results are excluded.')
    with st.expander('🎨 Colors'):
        header_color = st.color_picker('Header background', '#E0E0E0').lstrip('#')
        exceed_color = st.color_picker('Exceedance background', '#CCCCCC').lstrip('#')
        border_color = st.color_picker('Border color', '#777777').lstrip('#')
    with st.expander('🔤 Fonts'):
        font_name = st.selectbox('Font family', ['Times New Roman', 'Arial', 'Calibri', 'Aptos'])
        font_size = st.slider('Font size', 8, 16, 10)
    st.divider()
    st.header('📥 Export Tags')
    st.caption('Select locations, analytes, and dates to export tags.')

selected = [s for s in samples if s['location'] in chosen_locations and s['date'] in chosen_dates]
if include_fd:
    # Only include linked samples if they also satisfy the selected date filter.
    selected = [s for s in sort_with_parents(selected, samples) if s['date'] in chosen_dates]
selected_analytes = [a for a in possible if a['name'] in chosen_analytes]
if not selected or not selected_analytes:
    st.warning('Select at least one sample and one analyte.')
    st.stop()

st.subheader('Preview')
st.caption(f'{len(selected)} samples (including linked FDs, if enabled) · {len(selected_analytes)} analytes')
preview = []
for s in selected[:3]:
    for a in selected_analytes[:12]:
        raw = a['values'].get(s['col'])
        preview.append({'Location': s['location'], 'Sample': s['sample_id'], 'Parent': s['parent'],
                        'Depth': s['depth'], 'Date': s['date'], 'Analyte': a['name'],
                        'Result': text(raw), 'Exceedance': 'YES' if exceedance(raw, a['level']) else ''})
st.dataframe(preview, use_container_width=True, hide_index=True)
if len(selected) > 3 or len(selected_analytes) > 12:
    st.caption('Preview shows the first three samples and first twelve analytes; the export includes all selected records.')

output = make_workbook(selected, selected_analytes, highlight, True, show_depth, False,
                       header_color, exceed_color, font_size, font_name, date_format, name_map, bold_exceed, border_color)
with st.sidebar:
    st.download_button('⬇️ Download Excel Tag Map', data=output,
                       file_name='tag_map.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
