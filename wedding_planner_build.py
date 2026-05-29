from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              NamedStyle, GradientFill)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule, ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, PieChart, LineChart, DoughnutChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import openpyxl

# ── Design tokens ────────────────────────────────────────────────────────────
C = {
    'primary':   '2C4A6E',
    'secondary': '5B7FA6',
    'accent':    'A8C4D4',
    'rose':      'D4B8C7',
    'blush':     'EDD9E5',
    'gray':      'E0E5ED',
    'bg':        'F5F7FB',
    'data':      'FDFEFF',
    'sidebar':   'EEF2F8',
    'white':     'FFFFFF',
    'success':   '4A7C59',
    'warning':   'C9A84C',
    'danger':    'B85450',
    'dark':      '1A2E45',
}

TAB_NAMES = [
    'Instructions', 'Setup', 'Dashboard', 'Save the Date', 'Theme',
    'Calendar', 'Timeline', 'Day Itinerary', 'Packing List', 'Vendors',
    'Venue Options', 'Budget', 'Contact Info', 'Guest List', 'Seating Plan',
    'Wedding Party', 'Food & Drinks', 'Photoshoot', 'Photo Gallery',
    'Music', 'Gifts & Thanks', 'Honeymoon',
]

# ── Named styles ─────────────────────────────────────────────────────────────
def add_named_styles(wb):
    def ns(name, font=None, fill=None, alignment=None, border=None):
        s = NamedStyle(name=name)
        if font:      s.font = font
        if fill:      s.fill = fill
        if alignment: s.alignment = alignment
        if border:    s.border = border
        return s

    styles = [
        ns('pg_title',
           font=Font(name='Georgia', size=22, bold=True, color=C['primary']),
           alignment=Alignment(vertical='center')),
        ns('section_hdr',
           font=Font(name='Calibri', size=10, bold=True, color='FFFFFF'),
           fill=PatternFill(start_color=C['secondary'], fill_type='solid'),
           alignment=Alignment(horizontal='left', vertical='center')),
        ns('col_hdr',
           font=Font(name='Calibri', size=9, bold=True, color=C['primary']),
           fill=PatternFill(start_color=C['blush'], fill_type='solid'),
           alignment=Alignment(horizontal='center', vertical='center'),
           border=Border(bottom=Side(style='thin', color=C['secondary']))),
        ns('data_cell',
           font=Font(name='Calibri', size=9, color='333333'),
           fill=PatternFill(start_color=C['data'], fill_type='solid'),
           alignment=Alignment(vertical='center', wrap_text=False),
           border=Border(bottom=Side(style='thin', color=C['gray']))),
        ns('data_alt',
           font=Font(name='Calibri', size=9, color='333333'),
           fill=PatternFill(start_color='F0F4FA', fill_type='solid'),
           alignment=Alignment(vertical='center'),
           border=Border(bottom=Side(style='thin', color=C['gray']))),
        ns('total_row',
           font=Font(name='Calibri', size=9, bold=True, color=C['primary']),
           fill=PatternFill(start_color=C['gray'], fill_type='solid'),
           border=Border(top=Side(style='thin', color=C['secondary']),
                         bottom=Side(style='double', color=C['secondary']))),
        ns('kpi_val',
           font=Font(name='Calibri', size=20, bold=True, color=C['primary']),
           alignment=Alignment(horizontal='center', vertical='center')),
        ns('kpi_lbl',
           font=Font(name='Calibri', size=8, color='888888'),
           alignment=Alignment(horizontal='center', vertical='center')),
        ns('sidebar_link',
           font=Font(name='Calibri', size=9, color=C['primary']),
           fill=PatternFill(start_color=C['sidebar'], fill_type='solid'),
           alignment=Alignment(vertical='center')),
        ns('sidebar_active',
           font=Font(name='Calibri', size=9, bold=True, color='FFFFFF'),
           fill=PatternFill(start_color=C['secondary'], fill_type='solid'),
           alignment=Alignment(vertical='center')),
        ns('instr_body',
           font=Font(name='Calibri', size=10, color='444444'),
           fill=PatternFill(start_color=C['data'], fill_type='solid'),
           alignment=Alignment(vertical='center', wrap_text=True)),
    ]
    for s in styles:
        try:
            wb.add_named_style(s)
        except Exception:
            pass

# ── Sheet setup ───────────────────────────────────────────────────────────────
def setup_sheet(ws, title):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = C['secondary']
    bg = PatternFill(start_color=C['bg'], fill_type='solid')
    for row in ws.iter_rows(min_row=1, max_row=120, min_col=1, max_col=50):
        for cell in row:
            cell.fill = bg
    for r in range(1, 121):
        ws.row_dimensions[r].height = 16
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 32
    ws.column_dimensions['A'].width = 2.5
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 1.5
    t = ws['D2']
    t.value = title
    t.style = 'pg_title'

def thin_border(colors=None):
    g = C['gray']
    return Border(
        left=Side(style='thin', color=g),
        right=Side(style='thin', color=g),
        top=Side(style='thin', color=g),
        bottom=Side(style='thin', color=g),
    )

# ── Sidebar ───────────────────────────────────────────────────────────────────
def add_sidebar(ws, active):
    sb_fill  = PatternFill(start_color=C['sidebar'],  fill_type='solid')
    div_fill = PatternFill(start_color=C['blush'],    fill_type='solid')
    hdr_font = Font(name='Calibri', size=7, bold=True, color='888888')

    for r in range(1, 121):
        for c in (1, 2):
            ws.cell(row=r, column=c).fill = sb_fill

    # Logo / countdown at top
    ws['B2'].value = '💍 WEDDING PLANNER'
    ws['B2'].font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    ws['B2'].fill  = sb_fill

    ws['B3'].value = "=IF(Setup!D8=\"\",\"Set date in Setup\",IF(Setup!D8-TODAY()<0,\"✓ Married!\",\"Days left: \"&TEXT(Setup!D8-TODAY(),\"0\")))"
    ws['B3'].font  = Font(name='Calibri', size=8, color=C['secondary'])
    ws['B3'].fill  = sb_fill
    ws.row_dimensions[3].height = 14

    sections = [
        (5,  None, 'OVERVIEW',   None),
        (6,  None,  None,  'Instructions'),
        (7,  None,  None,  'Setup'),
        (8,  None,  None,  'Dashboard'),
        (10, None, 'PLANNING',   None),
        (11, None,  None,  'Save the Date'),
        (12, None,  None,  'Theme'),
        (13, None,  None,  'Calendar'),
        (14, None,  None,  'Timeline'),
        (15, None,  None,  'Day Itinerary'),
        (16, None,  None,  'Packing List'),
        (18, None, 'VENDORS',    None),
        (19, None,  None,  'Vendors'),
        (20, None,  None,  'Venue Options'),
        (22, None, 'FINANCES',   None),
        (23, None,  None,  'Budget'),
        (25, None, 'GUESTS',     None),
        (26, None,  None,  'Contact Info'),
        (27, None,  None,  'Guest List'),
        (28, None,  None,  'Seating Plan'),
        (30, None, 'WEDDING DAY',None),
        (31, None,  None,  'Wedding Party'),
        (32, None,  None,  'Food & Drinks'),
        (33, None,  None,  'Photoshoot'),
        (34, None,  None,  'Photo Gallery'),
        (35, None,  None,  'Music'),
        (37, None, 'AFTER',      None),
        (38, None,  None,  'Gifts & Thanks'),
        (39, None,  None,  'Honeymoon'),
    ]

    for row, _, section, link in sections:
        ws.row_dimensions[row].height = 15
        if section:
            c = ws.cell(row=row, column=2)
            c.value = section
            c.font  = hdr_font
            c.fill  = div_fill
            ws.cell(row=row, column=1).fill = div_fill
        elif link:
            c = ws.cell(row=row, column=2)
            c.value = link
            safe = link.replace(' ', '_').replace('&', 'and')
            c.hyperlink = f"#'{link}'!D2"
            if link == active:
                c.style = 'sidebar_active'
            else:
                c.style = 'sidebar_link'

# ── KPI card ──────────────────────────────────────────────────────────────────
def kpi_card(ws, r, col, label, formula, fmt='#,##0'):
    card_fill = PatternFill(start_color=C['data'], fill_type='solid')
    top_fill  = PatternFill(start_color=C['secondary'], fill_type='solid')
    b = thin_border()

    ws.row_dimensions[r].height   = 6
    ws.row_dimensions[r+1].height = 30
    ws.row_dimensions[r+2].height = 14
    ws.row_dimensions[r+3].height = 10

    # Merge each row separately so top-left cell of each row is writable
    for rr in range(r, r+4):
        ws.merge_cells(start_row=rr, start_column=col, end_row=rr, end_column=col+3)
        tl = ws.cell(row=rr, column=col)
        tl.fill   = card_fill
        tl.border = b

    # Top accent bar
    ws.cell(row=r, column=col).fill = top_fill

    val = ws.cell(row=r+1, column=col)
    val.value         = formula
    val.style         = 'kpi_val'
    val.number_format = fmt
    val.fill          = card_fill

    lbl = ws.cell(row=r+2, column=col)
    lbl.value = label
    lbl.style = 'kpi_lbl'
    lbl.fill  = card_fill

# ── Column headers + data rows ────────────────────────────────────────────────
def write_headers(ws, row, col, headers, widths=None):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col+i)
        c.value = h
        c.style = 'col_hdr'
        if widths and i < len(widths):
            ws.column_dimensions[get_column_letter(col+i)].width = widths[i]

def write_row(ws, row, col, values, alt=False):
    style = 'data_alt' if alt else 'data_cell'
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col+i)
        c.value = v
        c.style = style
        if isinstance(v, (int, float)):
            c.alignment = Alignment(horizontal='right', vertical='center')

def dv(formula1, sqref, type_='list', prompt=''):
    v = DataValidation(type=type_, formula1=formula1, allow_blank=True)
    v.sqref = sqref
    v.prompt = prompt
    return v

# ─────────────────────────────────────────────────────────────────────────────
#  TAB BUILDERS
# ─────────────────────────────────────────────────────────────────────────────

def build_instructions(ws):
    setup_sheet(ws, '💍  Wedding Planner — Instructions')
    add_sidebar(ws, 'Instructions')
    ws.column_dimensions['D'].width = 28
    ws.column_dimensions['E'].width = 60

    rows = [
        ('GETTING STARTED', None),
        ('Step 1', 'Open the Setup tab and fill in your wedding details — names, date, venue, and total budget. All other tabs pull from here.'),
        ('Step 2', 'Work through each tab in order. Tabs are grouped: Overview, Planning, Vendors, Finances, Guests, Wedding Day, After.'),
        ('Step 3', 'The Dashboard tab updates automatically as you fill in data across the workbook.'),
        ('', ''),
        ('TAB GUIDE', None),
        ('Setup',         'Enter your core wedding details once here. Other tabs reference this.'),
        ('Dashboard',     'Live summary: budget used, guest count, vendor status, task completion.'),
        ('Save the Date', 'Track who received your save-the-dates and confirmations.'),
        ('Theme',         'Document your colour palette, style inspiration, and decor notes.'),
        ('Calendar',      'Month-by-month planning milestones.'),
        ('Timeline',      '12-month task checklist with status tracking and priority.'),
        ('Day Itinerary', 'Hour-by-hour wedding day schedule.'),
        ('Packing List',  'Everything to pack, sorted by category.'),
        ('Vendors',       'All vendor contacts, quotes, deposits, and status.'),
        ('Venue Options', 'Side-by-side comparison of up to 5 venues.'),
        ('Budget',        'Itemised budget vs. actuals with variance. Feeds the Dashboard.'),
        ('Contact Info',  'Master contact list for everyone involved.'),
        ('Guest List',    'Full guest log: RSVP, meal choice, dietary needs, table.'),
        ('Seating Plan',  'Assign guests to tables. Auto-counts per table.'),
        ('Wedding Party', 'Roles, attire details, measurements, and contact info.'),
        ('Food & Drinks', 'Menu planning, course notes, bar requirements.'),
        ('Photoshoot',    'Shot list organised by moment/location.'),
        ('Photo Gallery', 'Log delivered photos and mark favourites.'),
        ('Music',         'Playlist for ceremony, cocktail hour, and reception.'),
        ('Gifts & Thanks','Gift log with thank-you card status tracker.'),
        ('Honeymoon',     'Destination, flights, hotels, day-by-day itinerary.'),
        ('', ''),
        ('TIPS', None),
        ('Tip 1', 'Yellow-highlighted cells are inputs. White/light cells contain formulas — do not overwrite.'),
        ('Tip 2', 'Drop-down menus appear in many columns — click the cell and choose from the list.'),
        ('Tip 3', 'Status columns use colour-coding: green = Complete, amber = In Progress, red = Not Started.'),
        ('Tip 4', 'Duplicate this file before editing so you always have a clean backup.'),
    ]

    r = 5
    for label, body in rows:
        ws.row_dimensions[r].height = 20
        if body is None:
            # section header
            for cc in range(4, 18):
                ws.cell(row=r, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
            c = ws.cell(row=r, column=4)
            c.value = label
            c.font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
            c.alignment = Alignment(vertical='center')
        elif label == '':
            pass
        else:
            lc = ws.cell(row=r, column=4)
            lc.value = label
            lc.font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
            lc.fill  = PatternFill(start_color=C['blush'], fill_type='solid')
            lc.alignment = Alignment(vertical='center')
            lc.border = Border(bottom=Side(style='thin', color=C['gray']))

            bc = ws.cell(row=r, column=5)
            bc.value = body
            bc.style = 'instr_body'
            bc.border = Border(bottom=Side(style='thin', color=C['gray']))
        r += 1


def build_setup(ws):
    setup_sheet(ws, '💍  Setup — Wedding Details')
    add_sidebar(ws, 'Setup')

    ws.column_dimensions['D'].width = 26
    ws.column_dimensions['E'].width = 30
    ws.column_dimensions['F'].width = 26
    ws.column_dimensions['G'].width = 30

    input_fill   = PatternFill(start_color='FEFBE8', fill_type='solid')
    input_border = Border(bottom=Side(style='medium', color=C['secondary']))
    label_font   = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    label_fill   = PatternFill(start_color=C['blush'], fill_type='solid')

    def label(r, col, text):
        c = ws.cell(row=r, column=col)
        c.value = text
        c.font  = label_font
        c.fill  = label_fill
        c.alignment = Alignment(vertical='center')
        c.border = Border(bottom=Side(style='thin', color=C['gray']))

    def inp(r, col, default=''):
        c = ws.cell(row=r, column=col)
        c.value  = default
        c.fill   = input_fill
        c.font   = Font(name='Calibri', size=10, color='333333')
        c.alignment = Alignment(vertical='center')
        c.border = input_border

    # Section: The Couple
    for cc in range(4, 16):
        ws.cell(row=4, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
    ws['D4'].value = 'THE COUPLE'
    ws['D4'].font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')

    pairs_left = [
        (5, 'Partner 1 Name', 'Alex Johnson'),
        (6, 'Partner 2 Name', 'Jamie Smith'),
        (7, 'Wedding Date',   ''),
        (8, 'Ceremony Time',  '4:00 PM'),
        (9, 'Reception Time', '6:00 PM'),
    ]
    pairs_right = [
        (5, 'Ceremony Venue',  'Rose Garden Estate'),
        (6, 'Reception Venue', 'Grand Ballroom'),
        (7, 'City / State',    'San Francisco, CA'),
        (8, 'Total Guest Count (est)', 120),
        (9, 'Total Budget ($)', 35000),
    ]

    for r, lbl, val in pairs_left:
        ws.row_dimensions[r].height = 22
        label(r, 4, lbl)
        inp(r, 5, val)
    for r, lbl, val in pairs_right:
        label(r, 6, lbl)
        inp(r, 7, val)

    # Date cell special format
    ws['E7'].number_format = 'DD MMMM YYYY'
    ws['E7'].value = None  # user fills in

    # Section: Key Contacts
    for cc in range(4, 16):
        ws.cell(row=11, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
    ws['D11'].value = 'KEY CONTACTS'
    ws['D11'].font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')

    contacts = [
        (12, 'Wedding Planner', 'Phone', ''),
        (13, 'Photographer',    'Phone', ''),
        (14, 'Florist',         'Phone', ''),
        (15, 'Caterer',         'Phone', ''),
        (16, 'DJ / Band',       'Phone', ''),
        (17, 'Officiant',       'Phone', ''),
    ]
    label(11, 4, 'Role'); label(11, 5, 'Name'); label(11, 6, 'Contact Type'); label(11, 7, 'Number / Email')
    for r, role, ctype, val in contacts:
        ws.row_dimensions[r].height = 20
        inp(r, 4, role); inp(r, 5, ''); inp(r, 6, ctype); inp(r, 7, val)

    # Section: Style
    for cc in range(4, 16):
        ws.cell(row=19, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
    ws['D19'].value = 'STYLE & THEME'
    ws['D19'].font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')

    style_fields = [
        (20, 'Wedding Style',    'Romantic Garden'),
        (21, 'Colour Palette',   'Dusty Blue, Ivory, Sage'),
        (22, 'Dress Code',       'Black Tie Optional'),
        (23, 'Hashtag',          '#AlexAndJamie2026'),
    ]
    for r, lbl, val in style_fields:
        ws.row_dimensions[r].height = 20
        label(r, 4, lbl); inp(r, 5, val)


def build_save_the_date(ws):
    setup_sheet(ws, '💌  Save the Date')
    add_sidebar(ws, 'Save the Date')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 22
    ws.column_dimensions['G'].width = 28
    ws.column_dimensions['H'].width = 16
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 14
    ws.column_dimensions['K'].width = 20

    headers = ['#', 'Guest Name', 'Partner / Family', 'Address', 'Email', 'STD Sent?', 'Confirmed?', 'Notes']
    write_headers(ws, 5, 4, headers)

    sample = [
        [1, 'Emily Chen',    '',           '123 Oak St, Portland OR', 'emily@email.com', 'Yes', 'Yes', ''],
        [2, 'Marcus Webb',   'Sarah Webb', '45 Elm Ave, Seattle WA',  'marcus@email.com','Yes', 'Yes', 'Long distance'],
        [3, 'Olivia Patel',  '',           '78 Pine Rd, Denver CO',   'olivia@email.com','Yes', '',    'Awaiting reply'],
        [4, 'James & Laura King', '',      '9 Rose Lane, Austin TX',  'james@email.com', '',   '',     ''],
        [5, 'Sophia Torres', '',           '200 Maple Dr, Miami FL',  'sophia@email.com','',   '',     ''],
    ]
    for i, row in enumerate(sample):
        write_row(ws, 6+i, 4, row, alt=i%2==1)

    # Dropdowns for Sent / Confirmed
    ws.add_data_validation(dv('"Yes,No,Pending"', 'I6:I200'))
    ws.add_data_validation(dv('"Yes,No,Pending"', 'J6:J200'))

    # Blank data rows
    for i in range(len(sample), 100):
        for cc in range(4, 12):
            c = ws.cell(row=6+i, column=cc)
            c.style = 'data_cell' if i%2==0 else 'data_alt'

    # Summary
    ws['D4'].value = '=COUNTA(E6:E200)&" guests tracked  |  "&COUNTIF(I6:I200,"Yes")&" STDs sent  |  "&COUNTIF(J6:J200,"Yes")&" confirmed"'
    ws['D4'].font  = Font(name='Calibri', size=9, italic=True, color=C['secondary'])

    # CF: Yes = green, No = red
    green_dxf = DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'))
    red_dxf   = DifferentialStyle(fill=PatternFill(fgColor='FFC7CE'))
    ws.conditional_formatting.add('I6:J200', Rule(type='containsText', operator='containsText', text='Yes',
        dxf=green_dxf, formula=['NOT(ISERROR(SEARCH("Yes",I6)))']))
    ws.conditional_formatting.add('I6:J200', Rule(type='containsText', operator='containsText', text='No',
        dxf=red_dxf, formula=['NOT(ISERROR(SEARCH("No",I6)))']))


def build_theme(ws):
    setup_sheet(ws, '🎨  Theme & Style')
    add_sidebar(ws, 'Theme')

    ws.column_dimensions['D'].width = 24
    ws.column_dimensions['E'].width = 40
    ws.column_dimensions['F'].width = 24
    ws.column_dimensions['G'].width = 40

    input_fill = PatternFill(start_color='FEFBE8', fill_type='solid')
    lbl_fill   = PatternFill(start_color=C['blush'],  fill_type='solid')
    lbl_font   = Font(name='Calibri', size=9, bold=True, color=C['primary'])

    def section_bar(r, title):
        for cc in range(4, 18):
            ws.cell(row=r, column=cc).fill = PatternFill(start_color=C['rose'], fill_type='solid')
        c = ws.cell(row=r, column=4)
        c.value = title
        c.font  = Font(name='Calibri', size=10, bold=True, color=C['dark'])

    def lbl_inp(r, col_l, col_i, label, val=''):
        lc = ws.cell(row=r, column=col_l)
        lc.value = label; lc.font = lbl_font; lc.fill = lbl_fill
        lc.alignment = Alignment(vertical='center')
        ic = ws.cell(row=r, column=col_i)
        ic.value = val; ic.fill = input_fill
        ic.font  = Font(name='Calibri', size=10)
        ic.alignment = Alignment(vertical='center', wrap_text=True)
        ws.row_dimensions[r].height = 22

    section_bar(4, 'COLOUR PALETTE')
    colours = ['Colour 1', 'Colour 2', 'Colour 3', 'Colour 4', 'Colour 5', 'Colour 6']
    vals    = ['Dusty Blue #A8C4D4', 'Ivory #FFFFF0', 'Sage #B2C5B2', 'Blush #EDD9E5', '', '']
    for i, (lbl, v) in enumerate(zip(colours, vals)):
        r = 5 + i
        lbl_inp(r, 4, 5, lbl, v)
        if i < 4 and v:
            hex_val = v.split('#')[1].strip() if '#' in v else 'FFFFFF'
            ws.cell(row=r, column=6).fill = PatternFill(start_color=hex_val[:6], fill_type='solid')
            ws.cell(row=r, column=6).border = thin_border()

    section_bar(12, 'FLOWERS & DECOR')
    decor_items = [
        (13, 4, 5, 'Bridal Bouquet',   'White peonies, dusty blue thistle, eucalyptus'),
        (14, 4, 5, 'Centrepieces',     'Low arrangements in mercury glass vases'),
        (15, 4, 5, 'Ceremony Arch',    'Greenery arch with white roses'),
        (16, 4, 5, 'Table Linens',     'Ivory linen with sage napkins'),
        (13, 6, 7, 'Boutonnieres',     'Single white rose + eucalyptus'),
        (14, 6, 7, 'Aisle Decor',      'Lanterns with pillar candles'),
        (15, 6, 7, 'Cake Design',      '3-tier, textured ivory, fresh florals'),
        (16, 6, 7, 'Lighting',         'String lights + uplighting'),
    ]
    for r, cl, ci, lbl, v in decor_items:
        lbl_inp(r, cl, ci, lbl, v)

    section_bar(18, 'INSPIRATION & NOTES')
    ws.row_dimensions[19].height = 80
    note = ws.cell(row=19, column=4)
    note.value = 'Add Pinterest boards, magazine inspiration, notes on the overall vibe you want to create...'
    note.font  = Font(name='Calibri', size=9, color='888888', italic=True)
    note.fill  = input_fill
    note.alignment = Alignment(vertical='top', wrap_text=True)
    ws.merge_cells('D19:L23')


def build_calendar(ws):
    setup_sheet(ws, '📅  Planning Calendar')
    add_sidebar(ws, 'Calendar')

    months = ['January', 'February', 'March', 'April', 'May', 'June',
              'July', 'August', 'September', 'October', 'November', 'December']
    tasks_per_month = {
        'January':   ['Book ceremony venue', 'Book reception venue', 'Set overall budget'],
        'February':  ['Book photographer', 'Book videographer', 'Start guest list'],
        'March':     ['Book caterer', 'Book florist', 'Send engagement party invites'],
        'April':     ['Book DJ / band', 'Choose wedding party', 'Begin dress shopping'],
        'May':       ['Book hair & makeup', 'Send save the dates', 'Plan honeymoon'],
        'June':      ['Order wedding dress', 'Register for gifts', 'Book hotels for guests'],
        'July':      ['Order bridesmaids dresses', 'Finalise menu', 'Book rehearsal dinner'],
        'August':    ['Send invitations', 'Finalise guest list', 'Order wedding cake'],
        'September': ['Final dress fitting', 'Create seating plan', 'Confirm all vendors'],
        'October':   ['Send rehearsal details', 'Prepare final payments', 'Create day timeline'],
        'November':  ['Final payments due', 'Pick up dress', 'Write vows'],
        'December':  ['Confirm day-of schedule', 'Pack for honeymoon', 'Enjoy your wedding! 🎉'],
    }

    col_start = 4
    col_width = 14
    row_start = 4

    for m_idx, month in enumerate(months):
        col = col_start + (m_idx % 4) * (col_width + 1)
        row = row_start + (m_idx // 4) * 9

        ws.column_dimensions[get_column_letter(col)].width = 3
        for dc in range(1, col_width):
            ws.column_dimensions[get_column_letter(col+dc)].width = 13.5 / (col_width-1)

        # Month header
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+col_width-1)
        hc = ws.cell(row=row, column=col)
        hc.value = month.upper()
        hc.font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
        hc.fill  = PatternFill(start_color=C['secondary'], fill_type='solid')
        hc.alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[row].height = 20

        for t_idx, task in enumerate(tasks_per_month.get(month, [])):
            tr = row + 1 + t_idx
            ws.row_dimensions[tr].height = 18
            ws.merge_cells(start_row=tr, start_column=col+1, end_row=tr, end_column=col+col_width-2)
            tc = ws.cell(row=tr, column=col+1)
            tc.value = f'☐  {task}'
            tc.font  = Font(name='Calibri', size=9, color='333333')
            tc.fill  = PatternFill(start_color=C['data'], fill_type='solid')
            tc.alignment = Alignment(vertical='center')
            tc.border = Border(bottom=Side(style='thin', color=C['gray']))


def build_timeline(ws):
    setup_sheet(ws, '✅  Wedding Timeline & Checklist')
    add_sidebar(ws, 'Timeline')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 20
    ws.column_dimensions['F'].width = 36
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 14
    ws.column_dimensions['I'].width = 18
    ws.column_dimensions['J'].width = 22

    headers = ['#', 'Timeframe', 'Task', 'Category', 'Priority', 'Status', 'Owner']
    write_headers(ws, 5, 4, headers)

    tasks = [
        # timeframe, task, category, priority, status, owner
        ('12+ Months',  'Set wedding date',                      'Planning',   'High',   'Complete',   'Both'),
        ('12+ Months',  'Determine total budget',                'Budget',     'High',   'Complete',   'Both'),
        ('12+ Months',  'Book ceremony venue',                   'Venue',      'High',   'Complete',   'Both'),
        ('12+ Months',  'Book reception venue',                  'Venue',      'High',   'Complete',   'Both'),
        ('12+ Months',  'Book photographer',                     'Vendors',    'High',   'In Progress','Partner 1'),
        ('12+ Months',  'Book videographer',                     'Vendors',    'Medium', 'Not Started','Partner 1'),
        ('9–12 Months', 'Send save the dates',                   'Guests',     'High',   'Not Started','Both'),
        ('9–12 Months', 'Book caterer',                          'Vendors',    'High',   'In Progress','Partner 2'),
        ('9–12 Months', 'Book florist',                          'Vendors',    'High',   'Not Started','Partner 2'),
        ('9–12 Months', 'Book DJ / band',                        'Vendors',    'High',   'Not Started','Both'),
        ('9–12 Months', 'Start wedding dress shopping',          'Attire',     'High',   'Not Started','Partner 1'),
        ('9–12 Months', 'Choose wedding party',                  'Planning',   'Medium', 'Not Started','Both'),
        ('6–9 Months',  'Order wedding dress',                   'Attire',     'High',   'Not Started','Partner 1'),
        ('6–9 Months',  'Book hair & makeup artist',             'Vendors',    'High',   'Not Started','Partner 1'),
        ('6–9 Months',  'Plan honeymoon',                        'Travel',     'Medium', 'Not Started','Both'),
        ('6–9 Months',  'Register for gifts',                    'Guests',     'Medium', 'Not Started','Both'),
        ('6–9 Months',  'Order bridesmaids dresses',             'Attire',     'Medium', 'Not Started','Partner 1'),
        ('6–9 Months',  'Finalise menu with caterer',            'Food',       'High',   'Not Started','Partner 2'),
        ('3–6 Months',  'Send invitations',                      'Guests',     'High',   'Not Started','Both'),
        ('3–6 Months',  'Order wedding cake',                    'Food',       'High',   'Not Started','Partner 2'),
        ('3–6 Months',  'Book rehearsal dinner venue',           'Planning',   'Medium', 'Not Started','Both'),
        ('3–6 Months',  'Purchase wedding rings',                'Attire',     'High',   'Not Started','Both'),
        ('3–6 Months',  'Arrange guest accommodation',           'Guests',     'Medium', 'Not Started','Both'),
        ('1–3 Months',  'Final dress fitting',                   'Attire',     'High',   'Not Started','Partner 1'),
        ('1–3 Months',  'Create seating plan',                   'Guests',     'High',   'Not Started','Both'),
        ('1–3 Months',  'Confirm all vendors',                   'Vendors',    'High',   'Not Started','Both'),
        ('1–3 Months',  'Write vows',                            'Ceremony',   'High',   'Not Started','Both'),
        ('1–3 Months',  'Create day-of timeline',                'Planning',   'High',   'Not Started','Both'),
        ('< 1 Month',   'Final payments to vendors',             'Budget',     'High',   'Not Started','Both'),
        ('< 1 Month',   'Confirm rehearsal details',             'Planning',   'High',   'Not Started','Both'),
        ('< 1 Month',   'Pack for honeymoon',                    'Travel',     'Medium', 'Not Started','Both'),
        ('< 1 Month',   'Delegate day-of tasks to wedding party','Planning',   'High',   'Not Started','Both'),
    ]

    for i, (timeframe, task, cat, priority, status, owner) in enumerate(tasks):
        row = 6 + i
        alt = i % 2 == 1
        write_row(ws, row, 4, [i+1, timeframe, task, cat, priority, status, owner], alt=alt)

    # Dropdowns
    ws.add_data_validation(dv('"Complete,In Progress,Not Started,On Hold"', 'I6:I200'))
    ws.add_data_validation(dv('"High,Medium,Low"', 'H6:H200'))
    ws.add_data_validation(dv('"Planning,Budget,Venue,Vendors,Attire,Food,Guests,Ceremony,Travel"', 'G6:G200'))

    # Conditional formatting on Status column (I)
    green_dxf  = DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'),
                                    font=Font(color='276221'))
    amber_dxf  = DifferentialStyle(fill=PatternFill(fgColor='FFEB9C'),
                                    font=Font(color='9C5700'))
    red_dxf    = DifferentialStyle(fill=PatternFill(fgColor='FFC7CE'),
                                    font=Font(color='9C0006'))

    ws.conditional_formatting.add('I6:I200', Rule(type='containsText', operator='containsText',
        text='Complete', dxf=green_dxf,
        formula=['NOT(ISERROR(SEARCH("Complete",I6)))']))
    ws.conditional_formatting.add('I6:I200', Rule(type='containsText', operator='containsText',
        text='In Progress', dxf=amber_dxf,
        formula=['NOT(ISERROR(SEARCH("In Progress",I6)))']))
    ws.conditional_formatting.add('I6:I200', Rule(type='containsText', operator='containsText',
        text='Not Started', dxf=red_dxf,
        formula=['NOT(ISERROR(SEARCH("Not Started",I6)))']))

    # Summary row
    total_tasks = len(tasks)
    ws.row_dimensions[6+total_tasks+1].height = 20
    s_row = 6 + total_tasks + 1
    ws.cell(row=s_row, column=4).value  = 'TOTALS'
    ws.cell(row=s_row, column=4).style  = 'total_row'
    ws.cell(row=s_row, column=9).value  = f'=COUNTIF(I6:I{5+total_tasks},"Complete")&" of {total_tasks} complete"'
    ws.cell(row=s_row, column=9).style  = 'total_row'


def build_itinerary(ws):
    setup_sheet(ws, '🕐  Day-Of Itinerary')
    add_sidebar(ws, 'Day Itinerary')

    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 28
    ws.column_dimensions['G'].width = 22
    ws.column_dimensions['H'].width = 20
    ws.column_dimensions['I'].width = 22

    headers = ['Start Time', 'End Time', 'Event / Activity', 'Location', 'Responsible', 'Notes']
    write_headers(ws, 5, 4, headers)

    schedule = [
        ('7:00 AM',  '8:00 AM',  'Hair & makeup begins — Bride',         'Bridal Suite',        'Hair/Makeup Artist', ''),
        ('8:00 AM',  '9:00 AM',  'Bridesmaids hair & makeup',             'Bridal Suite',        'Hair/Makeup Artist', ''),
        ('9:00 AM',  '10:00 AM', 'Getting-ready photos',                  'Bridal Suite',        'Photographer',       'Detail shots, dress, accessories'),
        ('10:00 AM', '11:00 AM', 'Groom & groomsmen prep',                'Groom Suite',         'Photographer',       ''),
        ('11:00 AM', '12:00 PM', 'First look photos',                     'Garden Terrace',      'Photographer',       'Private moment before ceremony'),
        ('12:00 PM', '1:00 PM',  'Wedding party photos',                  'Venue Grounds',       'Photographer',       ''),
        ('1:00 PM',  '2:00 PM',  'Lunch break — wedding party',           'Bridal Suite',        'Coordinator',        'Catered by venue'),
        ('2:00 PM',  '3:00 PM',  'Guest arrival & seating',               'Ceremony Lawn',       'Ushers',             'Music begins at 2:30'),
        ('3:00 PM',  '3:30 PM',  'Processional & ceremony begins',        'Ceremony Lawn',       'Officiant',          ''),
        ('3:30 PM',  '4:00 PM',  'Vows & ring exchange',                  'Ceremony Lawn',       'Officiant',          ''),
        ('4:00 PM',  '4:30 PM',  'Recessional & congratulations',         'Ceremony Lawn',       'Coordinator',        ''),
        ('4:30 PM',  '5:30 PM',  'Cocktail hour',                         'Garden Terrace',      'Catering Staff',     'Passed apps + bar open'),
        ('4:30 PM',  '5:30 PM',  'Couple & family portraits',             'Various Locations',   'Photographer',       'List in Photoshoot tab'),
        ('5:30 PM',  '6:00 PM',  'Guest move to reception',               'Grand Ballroom',      'Coordinator',        ''),
        ('6:00 PM',  '6:30 PM',  'Grand entrance & first dance',          'Grand Ballroom',      'DJ',                 ''),
        ('6:30 PM',  '7:30 PM',  'Dinner service',                        'Grand Ballroom',      'Catering Staff',     ''),
        ('7:00 PM',  '7:30 PM',  'Toasts & speeches',                     'Grand Ballroom',      'Best Man / MOH',     'Max 5 min each'),
        ('7:30 PM',  '8:00 PM',  'Cake cutting',                          'Grand Ballroom',      'Coordinator',        ''),
        ('8:00 PM',  '11:00 PM', 'Dancing & celebrations',                'Grand Ballroom',      'DJ',                 ''),
        ('10:30 PM', '11:00 PM', 'Last dance & send-off',                 'Grand Ballroom Foyer','Coordinator',        'Sparkler send-off'),
        ('11:00 PM', '12:00 AM', 'Venue clean-up & vendor departure',     'All Areas',           'Coordinator',        ''),
    ]

    for i, row in enumerate(schedule):
        write_row(ws, 6+i, 4, list(row), alt=i%2==1)


def build_packing(ws):
    setup_sheet(ws, '🧳  Packing List')
    add_sidebar(ws, 'Packing List')

    ws.column_dimensions['D'].width = 3
    ws.column_dimensions['E'].width = 30
    ws.column_dimensions['F'].width = 12
    ws.column_dimensions['G'].width = 3
    ws.column_dimensions['H'].width = 30
    ws.column_dimensions['I'].width = 12

    categories = {
        'BRIDE': [
            ('Wedding dress (in garment bag)',), ('Veil / headpiece',), ('Wedding shoes',),
            ('Jewellery — earrings, necklace, bracelet',), ('Garter',), ('Something old/new/borrowed/blue',),
            ('Wedding day perfume',), ('Emergency kit (pins, tape, stain remover)',), ('Touch-up makeup',),
        ],
        'GROOM': [
            ('Suit / tuxedo',), ('Dress shirt',), ('Tie / bow tie',), ('Cufflinks',),
            ('Dress shoes',), ('Pocket square',), ('Boutonnière (pre-pinned)',),
        ],
        'CEREMONY': [
            ('Rings (kept by best man)',), ('Vows printed / cards',), ('Programmes',),
            ('Aisle runner',), ('Unity candle / sand set',), ('Officiant payment envelope',),
        ],
        'RECEPTION': [
            ('Place cards',), ('Table numbers',), ('Centrepieces (if self-supplied)',),
            ('Guest book + pen',), ('Card box',), ('Cake cutting set',), ('Toasting flutes',),
            ('Favours',), ('Photo booth props',), ('DJ song list',),
        ],
        'DOCUMENTS & ADMIN': [
            ('Marriage licence',), ('Vendor payment envelopes',), ('Day-of timeline (copies)',),
            ('Emergency contacts list',), ('Seating plan copy',),
        ],
        'HONEYMOON': [
            ('Passports / travel docs',), ('Flight tickets / boarding passes',),
            ('Hotel confirmations',), ('Travel insurance docs',), ('Foreign currency',),
            ('Phone chargers',), ('Camera',),
        ],
    }

    # Two columns of categories
    col_sets = list(categories.items())
    left_cats  = col_sets[:3]
    right_cats = col_sets[3:]

    def write_category(start_row, col_e, cat_name, items):
        r = start_row
        # Header
        for cc in (col_e, col_e+1):
            ws.cell(row=r, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
        c = ws.cell(row=r, column=col_e)
        c.value = cat_name
        c.font  = Font(name='Calibri', size=9, bold=True, color='FFFFFF')
        ws.row_dimensions[r].height = 18
        r += 1
        for i, (item,) in enumerate(items):
            ws.row_dimensions[r].height = 17
            tc = ws.cell(row=r, column=col_e)
            tc.value = f'☐  {item}'
            tc.font  = Font(name='Calibri', size=9, color='333333')
            tc.fill  = PatternFill(start_color=C['data'] if i%2==0 else 'F0F4FA', fill_type='solid')
            tc.alignment = Alignment(vertical='center')
            tc.border = Border(bottom=Side(style='thin', color=C['gray']))
            sc = ws.cell(row=r, column=col_e+1)
            sc.fill = PatternFill(start_color=C['data'] if i%2==0 else 'F0F4FA', fill_type='solid')
            sc.border = Border(bottom=Side(style='thin', color=C['gray']))
            r += 1
        return r + 1

    r = 5
    for cat_name, items in left_cats:
        r = write_category(r, 5, cat_name, items)

    r = 5
    for cat_name, items in right_cats:
        r = write_category(r, 8, cat_name, items)


def build_vendors(ws):
    setup_sheet(ws, '🤝  Vendors')
    add_sidebar(ws, 'Vendors')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 22
    ws.column_dimensions['G'].width = 18
    ws.column_dimensions['H'].width = 16
    ws.column_dimensions['I'].width = 12
    ws.column_dimensions['J'].width = 13
    ws.column_dimensions['K'].width = 13
    ws.column_dimensions['L'].width = 13
    ws.column_dimensions['M'].width = 14
    ws.column_dimensions['N'].width = 20

    headers = ['#', 'Vendor Type', 'Company / Name', 'Contact Person', 'Phone / Email',
               'Quote ($)', 'Deposit ($)', 'Balance ($)', 'Paid?', 'Status', 'Notes']
    write_headers(ws, 5, 4, headers)

    vendors = [
        [1, 'Photographer',    'Golden Hour Studio',   'Mia Torres',   'mia@goldenhour.com',  3500, 1000, '',   'Yes', 'Booked',      '8hrs coverage + album'],
        [2, 'Florist',         'Bloom & Blossom',      'Kate Green',   'kate@bloom.com',       2200, 500,  '',   'Yes', 'Booked',      'Ceremony + 10 centrepieces'],
        [3, 'Caterer',         'Harvest Table Co.',    'Chef Marco',   'marco@harvest.com',    8500, 2000, '',   'Yes', 'In Progress', 'Menu finalisation pending'],
        [4, 'DJ',              'DJ Waves',             'Tyler Bass',   'tyler@djwaves.com',    1800, 500,  '',   'Yes', 'Booked',      'Ceremony + reception 6hrs'],
        [5, 'Hair & Makeup',   'Glam Studio',          'Priya Nair',   'priya@glam.com',       1200, 300,  '',   'Yes', 'Booked',      'Bride + 4 bridesmaids'],
        [6, 'Cake',            'Sweet Layers Bakery',  'Anna White',   'anna@sweetlayers.com', 750,  200,  '',   'No',  'In Progress', '3-tier, delivery needed'],
        [7, 'Officiant',       'Rev. James Park',      'James Park',   'james@ceremony.com',   600,  0,    '',   'No',  'Booked',      'Custom vows ceremony'],
        [8, 'Photo Booth',     'Snap Happy Booth',     'Leo Kim',      'leo@snaphappy.com',    800,  200,  '',   'No',  'Not Started', 'Includes props & prints'],
        [9, 'Transport',       'Elite Limo Service',   'Dave Ross',    'dave@elitelimo.com',   450,  100,  '',   'No',  'Not Started', 'Rolls Royce for 2hrs'],
        [10,'Videographer',    'Story Frame Films',    'Nina Chu',     'nina@storyframe.com',  2800, 800,  '',   'Yes', 'Booked',      'Highlight reel + full edit'],
    ]

    for i, row in enumerate(vendors):
        # Balance = Quote - Deposit
        row[7] = f'=I{6+i}-J{6+i}'
        write_row(ws, 6+i, 4, row, alt=i%2==1)

    # Total row
    tr = 6 + len(vendors)
    ws.row_dimensions[tr].height = 20
    ws.cell(row=tr, column=4).value  = 'TOTALS'
    ws.cell(row=tr, column=4).style  = 'total_row'
    ws.cell(row=tr, column=9).value  = f'=SUM(I6:I{tr-1})'
    ws.cell(row=tr, column=9).style  = 'total_row'
    ws.cell(row=tr, column=9).number_format = '$#,##0'
    ws.cell(row=tr, column=10).value = f'=SUM(J6:J{tr-1})'
    ws.cell(row=tr, column=10).style = 'total_row'
    ws.cell(row=tr, column=10).number_format = '$#,##0'
    ws.cell(row=tr, column=11).value = f'=SUM(K6:K{tr-1})'
    ws.cell(row=tr, column=11).style = 'total_row'
    ws.cell(row=tr, column=11).number_format = '$#,##0'

    # Dropdowns
    ws.add_data_validation(dv('"Booked,In Progress,Not Started,Cancelled"', 'M6:M200'))
    ws.add_data_validation(dv('"Yes,No,Partial"', 'L6:L200'))

    # CF on status
    green_dxf = DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'))
    amber_dxf = DifferentialStyle(fill=PatternFill(fgColor='FFEB9C'))
    red_dxf   = DifferentialStyle(fill=PatternFill(fgColor='FFC7CE'))
    ws.conditional_formatting.add('M6:M200', Rule(type='containsText', operator='containsText',
        text='Booked', dxf=green_dxf, formula=['NOT(ISERROR(SEARCH("Booked",M6)))']))
    ws.conditional_formatting.add('M6:M200', Rule(type='containsText', operator='containsText',
        text='In Progress', dxf=amber_dxf, formula=['NOT(ISERROR(SEARCH("In Progress",M6)))']))
    ws.conditional_formatting.add('M6:M200', Rule(type='containsText', operator='containsText',
        text='Not Started', dxf=red_dxf, formula=['NOT(ISERROR(SEARCH("Not Started",M6)))']))


def build_venue(ws):
    setup_sheet(ws, '🏛️  Venue Options')
    add_sidebar(ws, 'Venue Options')

    ws.column_dimensions['D'].width = 26
    for i, w in enumerate([22, 22, 22, 22, 22]):
        ws.column_dimensions[get_column_letter(5+i)].width = w

    # Venue name headers
    venues = ['Venue 1', 'Venue 2', 'Venue 3', 'Venue 4', 'Venue 5']
    defaults = ['Rose Garden Estate', 'The Grand Manor', 'Lakeside Lodge', '', '']

    ws.cell(row=4, column=4).value = 'CRITERIA'
    ws.cell(row=4, column=4).style = 'col_hdr'
    for i, (v, d) in enumerate(zip(venues, defaults)):
        c = ws.cell(row=4, column=5+i)
        c.value = d or v
        c.style = 'col_hdr'

    criteria = [
        ('Venue Name', ['Rose Garden Estate', 'The Grand Manor', 'Lakeside Lodge', '', '']),
        ('Location', ['Napa, CA', 'San Francisco, CA', 'Lake Tahoe, CA', '', '']),
        ('Capacity (guests)', [150, 200, 100, '', '']),
        ('Hire Fee ($)', [8500, 12000, 6500, '', '']),
        ('Catering Included?', ['No', 'Yes', 'No', '', '']),
        ('Accommodation?', ['Yes – 12 rooms', 'No', 'Yes – 20 cabins', '', '']),
        ('Parking?', ['Yes – 100 cars', 'Valet only', 'Yes – 50 cars', '', '']),
        ('Indoor/Outdoor?', ['Both', 'Indoor', 'Both', '', '']),
        ('Ceremony On-Site?', ['Yes', 'Yes', 'Yes', '', '']),
        ('In-House Catering?', ['No', 'Yes', 'No', '', '']),
        ('Vendor Restrictions?', ['Preferred list', 'In-house only', 'None', '', '']),
        ('Noise Restrictions?', ['10 PM curfew', '11 PM curfew', 'None', '', '']),
        ('Deposit Required ($)', [2500, 3000, 2000, '', '']),
        ('Date Available?', ['Yes', 'Yes', 'Check needed', '', '']),
        ('Website', ['rosegarden.com', 'grandmanor.com', 'lakesidelodge.com', '', '']),
        ('Rating (1–10)', [8, 7, 9, '', '']),
        ('TOTAL SCORE', ['=SUM(E21:E21)', '=SUM(F21:F21)', '=SUM(G21:G21)', '', '']),
    ]

    for i, (label, vals) in enumerate(criteria):
        r = 5 + i
        ws.row_dimensions[r].height = 20
        lc = ws.cell(row=r, column=4)
        lc.value = label
        lc.font  = Font(name='Calibri', size=9, bold=(label == 'TOTAL SCORE'), color=C['primary'])
        lc.fill  = PatternFill(start_color=C['blush'] if label != 'TOTAL SCORE' else C['gray'], fill_type='solid')
        lc.alignment = Alignment(vertical='center')
        lc.border = Border(bottom=Side(style='thin', color=C['gray']))

        for j, v in enumerate(vals):
            c = ws.cell(row=r, column=5+j)
            c.value = v
            c.style = 'data_cell' if i%2==0 else 'data_alt'
            if label == 'TOTAL SCORE':
                c.style = 'total_row'


def build_budget(ws):
    setup_sheet(ws, '💰  Budget Tracker')
    add_sidebar(ws, 'Budget')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 20
    ws.column_dimensions['F'].width = 26
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 14
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 14
    ws.column_dimensions['K'].width = 18

    # Summary bar
    for cc in range(4, 16):
        ws.cell(row=4, column=cc).fill = PatternFill(start_color=C['rose'], fill_type='solid')

    ws['D4'].value = 'Total Budget:'
    ws['D4'].font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
    ws['E4'].value = "=Setup!G9"
    ws['E4'].font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    ws['E4'].number_format = '$#,##0'

    ws['G4'].value = 'Total Budgeted:'
    ws['G4'].font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
    ws['H4'].value = '=SUM(H7:H200)'
    ws['H4'].font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    ws['H4'].number_format = '$#,##0'

    ws['J4'].value = 'Total Spent:'
    ws['J4'].font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
    ws['K4'].value = '=SUM(I7:I200)'
    ws['K4'].font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    ws['K4'].number_format = '$#,##0'

    headers = ['#', 'Category', 'Item / Vendor', 'Budgeted ($)', 'Actual ($)', 'Variance ($)', 'Deposit Paid', 'Notes']
    write_headers(ws, 6, 4, headers)

    items = [
        ('Venue',       'Ceremony venue hire',      8500,  8500),
        ('Venue',       'Reception venue hire',      0,     0),
        ('Catering',    'Food & service',            8500,  2000),
        ('Catering',    'Bar package',               2000,  0),
        ('Catering',    'Wedding cake',              750,   200),
        ('Photography', 'Photographer',              3500,  1000),
        ('Photography', 'Videographer',              2800,  800),
        ('Flowers',     'Bridal bouquet & flowers',  2200,  500),
        ('Music',       'DJ / band',                 1800,  500),
        ('Attire',      'Wedding dress & alterations',3200, 0),
        ('Attire',      'Groom attire',              800,   0),
        ('Attire',      'Bridesmaids dresses',       1200,  0),
        ('Hair & Beauty','Hair & makeup',            1200,  300),
        ('Stationery',  'Invitations & postage',     600,   0),
        ('Stationery',  'Day-of stationery',         400,   0),
        ('Transport',   'Bridal car',                450,   100),
        ('Extras',      'Photo booth',               800,   200),
        ('Extras',      'Favours',                   300,   0),
        ('Extras',      'Wedding rings',             2000,  0),
        ('Extras',      'Honeymoon',                 5000,  0),
        ('Contingency', 'Contingency fund (10%)',    3500,  0),
    ]

    for i, (cat, item, budgeted, actual) in enumerate(items):
        row = 7 + i
        variance = f'=H{row}-I{row}'
        write_row(ws, row, 4, [i+1, cat, item, budgeted, actual, variance, '', ''], alt=i%2==1)
        ws.cell(row=row, column=7).number_format = '$#,##0'
        ws.cell(row=row, column=8).number_format = '$#,##0'
        ws.cell(row=row, column=9).number_format = '$#,##0'

    # Total row
    tr = 7 + len(items)
    ws.row_dimensions[tr].height = 20
    for label, col, formula in [
        ('TOTALS', 4, None),
        (None, 7, f'=SUM(H7:H{tr-1})'),
        (None, 8, f'=SUM(I7:I{tr-1})'),
        (None, 9, f'=H{tr}-I{tr}'),
    ]:
        c = ws.cell(row=tr, column=col)
        c.style = 'total_row'
        if label: c.value = label
        if formula:
            c.value = formula
            c.number_format = '$#,##0'

    # CF: negative variance = red
    red_dxf = DifferentialStyle(fill=PatternFill(fgColor='FFC7CE'), font=Font(color='9C0006'))
    ws.conditional_formatting.add(f'I7:I{tr-1}', Rule(type='cellIs', operator='greaterThan',
        formula=['0'], dxf=DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'))))
    ws.conditional_formatting.add(f'I7:I{tr-1}', Rule(type='cellIs', operator='lessThan',
        formula=['0'], dxf=red_dxf))


def build_contacts(ws):
    setup_sheet(ws, '📞  Contact Info')
    add_sidebar(ws, 'Contact Info')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 22
    ws.column_dimensions['H'].width = 22
    ws.column_dimensions['I'].width = 16
    ws.column_dimensions['J'].width = 20

    headers = ['#', 'Name', 'Role', 'Phone', 'Email', 'Company', 'Notes']
    write_headers(ws, 5, 4, headers)

    contacts = [
        [1, 'Mia Torres',     'Photographer',      '(415) 555-0101', 'mia@goldenhour.com',     'Golden Hour Studio',   ''],
        [2, 'Kate Green',     'Florist',            '(415) 555-0102', 'kate@bloom.com',          'Bloom & Blossom',      ''],
        [3, 'Chef Marco',     'Caterer',            '(415) 555-0103', 'marco@harvest.com',       'Harvest Table Co.',    ''],
        [4, 'Tyler Bass',     'DJ',                 '(415) 555-0104', 'tyler@djwaves.com',       'DJ Waves',             ''],
        [5, 'Priya Nair',     'Hair & Makeup',      '(415) 555-0105', 'priya@glam.com',          'Glam Studio',          ''],
        [6, 'Anna White',     'Baker',              '(415) 555-0106', 'anna@sweetlayers.com',    'Sweet Layers Bakery',  ''],
        [7, 'Rev. James Park','Officiant',          '(415) 555-0107', 'james@ceremony.com',      '',                     ''],
        [8, 'Leo Kim',        'Photo Booth',        '(415) 555-0108', 'leo@snaphappy.com',       'Snap Happy Booth',     ''],
        [9, 'Dave Ross',      'Transport',          '(415) 555-0109', 'dave@elitelimo.com',      'Elite Limo Service',   ''],
        [10,'Nina Chu',       'Videographer',       '(415) 555-0110', 'nina@storyframe.com',     'Story Frame Films',    ''],
        [11,'Sarah Johnson',  'MOH',                '(415) 555-0111', 'sarah@email.com',         '',                     'Partner 1 sister'],
        [12,'Tom Smith',      'Best Man',           '(415) 555-0112', 'tom@email.com',           '',                     'Partner 2 brother'],
        [13,'Emily Chen',     'Bridesmaid',         '(415) 555-0113', 'emily@email.com',         '',                     ''],
        [14,'Marcus Webb',    'Groomsman',          '(415) 555-0114', 'marcus@email.com',        '',                     ''],
    ]

    for i, row in enumerate(contacts):
        write_row(ws, 6+i, 4, row, alt=i%2==1)

    for i in range(len(contacts), 80):
        for cc in range(4, 11):
            ws.cell(row=6+i, column=cc).style = 'data_cell' if i%2==0 else 'data_alt'


def build_guest_list(ws):
    setup_sheet(ws, '👥  Guest List')
    add_sidebar(ws, 'Guest List')

    ws.column_dimensions['D'].width = 5
    ws.column_dimensions['E'].width = 24
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 20
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 14
    ws.column_dimensions['K'].width = 14
    ws.column_dimensions['L'].width = 16
    ws.column_dimensions['M'].width = 18

    # Summary bar
    for cc in range(4, 17):
        ws.cell(row=4, column=cc).fill = PatternFill(start_color=C['rose'], fill_type='solid')
    summary_items = [
        ('D', 'Total Invited:', None),
        ('E', '=COUNTA(E7:E500)', '$#,##0'),
        ('F', 'Attending:', None),
        ('G', '=COUNTIF(G7:G500,"Yes")', '#,##0'),
        ('H', 'Declined:', None),
        ('I', '=COUNTIF(G7:G500,"No")', '#,##0'),
        ('J', 'Pending:', None),
        ('K', '=COUNTIF(G7:G500,"Pending")', '#,##0'),
    ]
    for col, val, fmt in summary_items:
        c = ws[f'{col}4']
        c.value = val
        c.font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
        if fmt: c.number_format = fmt

    headers = ['#', 'Full Name', 'Party Size', 'RSVP', 'Email', 'Phone', 'Meal Choice', 'Dietary', 'Table #', 'Gift Received']
    write_headers(ws, 6, 4, headers)

    guests = [
        [1,  'Emily & Daniel Chen',     2, 'Yes',     'emily@email.com',  '(503) 555-001', 'Chicken',    'None',      1,  'Yes'],
        [2,  'Marcus & Sarah Webb',      2, 'Yes',     'marcus@email.com', '(206) 555-002', 'Fish',       'None',      1,  'Yes'],
        [3,  'Olivia Patel',             1, 'Pending', 'olivia@email.com', '(720) 555-003', '',           'Vegetarian',2,  ''],
        [4,  'James & Laura King',       2, 'Yes',     'james@email.com',  '(512) 555-004', 'Beef',       'None',      2,  'No'],
        [5,  'Sophia Torres',            1, 'No',      'sophia@email.com', '(305) 555-005', '',           '',          '',  ''],
        [6,  'Robert & Anne Johnson',    2, 'Yes',     'robert@email.com', '(415) 555-006', 'Chicken',    'Gluten Free',3, 'Yes'],
        [7,  'Michelle Park',            1, 'Yes',     'michelle@email.com','(213) 555-007','Fish',       'None',      3,  ''],
        [8,  'David & Carol Smith',      2, 'Pending', 'david@email.com',  '(617) 555-008', '',           'Vegan',     4,  ''],
    ]

    for i, row in enumerate(guests):
        write_row(ws, 7+i, 4, row, alt=i%2==1)

    for i in range(len(guests), 150):
        for cc in range(4, 14):
            ws.cell(row=7+i, column=cc).style = 'data_cell' if i%2==0 else 'data_alt'

    ws.add_data_validation(dv('"Yes,No,Pending"', 'G7:G500'))
    ws.add_data_validation(dv('"Chicken,Fish,Beef,Vegetarian,Vegan,Kids Meal"', 'J7:J500'))
    ws.add_data_validation(dv('"None,Vegetarian,Vegan,Gluten Free,Nut Allergy,Halal,Kosher,Other"', 'K7:K500'))

    green_dxf = DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'))
    red_dxf   = DifferentialStyle(fill=PatternFill(fgColor='FFC7CE'))
    amber_dxf = DifferentialStyle(fill=PatternFill(fgColor='FFEB9C'))
    ws.conditional_formatting.add('G7:G500', Rule(type='containsText', operator='containsText',
        text='Yes', dxf=green_dxf, formula=['NOT(ISERROR(SEARCH("Yes",G7)))']))
    ws.conditional_formatting.add('G7:G500', Rule(type='containsText', operator='containsText',
        text='No', dxf=red_dxf, formula=['NOT(ISERROR(SEARCH("No",G7)))']))
    ws.conditional_formatting.add('G7:G500', Rule(type='containsText', operator='containsText',
        text='Pending', dxf=amber_dxf, formula=['NOT(ISERROR(SEARCH("Pending",G7)))']))


def build_seating(ws):
    setup_sheet(ws, '🪑  Seating Plan')
    add_sidebar(ws, 'Seating Plan')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 6
    ws.column_dimensions['H'].width = 22
    ws.column_dimensions['I'].width = 14

    # Left: assignment list
    headers_l = ['#', 'Guest Name', 'Table #']
    write_headers(ws, 5, 4, headers_l)

    # Right: table summary
    headers_r = ['Table #', 'Table Name / Theme', 'Seats Used']
    write_headers(ws, 5, 7, headers_r)

    assignments = [
        [1, 'Emily & Daniel Chen',    1],
        [2, 'Marcus & Sarah Webb',    1],
        [3, 'Robert & Anne Johnson',  2],
        [4, 'Michelle Park',          2],
        [5, 'David & Carol Smith',    3],
        [6, 'James & Laura King',     3],
        [7, 'Olivia Patel',           4],
        [8, 'Thomas & Grace Lee',     4],
    ]

    for i, row in enumerate(assignments):
        write_row(ws, 6+i, 4, row, alt=i%2==1)

    # Blank rows for more guests
    for i in range(len(assignments), 100):
        for cc in (4, 5, 6):
            ws.cell(row=6+i, column=cc).style = 'data_cell' if i%2==0 else 'data_alt'

    # Table summary with COUNTIF formulas
    tables = [
        (1, 'Bridal Table'),
        (2, 'Family — Bride'),
        (3, 'Family — Groom'),
        (4, 'College Friends'),
        (5, 'Work Friends'),
        (6, 'Neighbours & Community'),
        (7, 'Childhood Friends'),
        (8, 'Extended Family'),
    ]
    for i, (tnum, tname) in enumerate(tables):
        r = 6 + i
        ws.row_dimensions[r].height = 18
        ws.cell(row=r, column=7).value  = tnum
        ws.cell(row=r, column=7).style  = 'data_cell' if i%2==0 else 'data_alt'
        ws.cell(row=r, column=8).value  = tname
        ws.cell(row=r, column=8).style  = 'data_cell' if i%2==0 else 'data_alt'
        ws.cell(row=r, column=9).value  = f'=COUNTIF(F6:F200,{tnum})'
        ws.cell(row=r, column=9).style  = 'data_cell' if i%2==0 else 'data_alt'

    ws.add_data_validation(dv('"1,2,3,4,5,6,7,8,9,10"', 'F6:F200'))


def build_wedding_party(ws):
    setup_sheet(ws, '💐  Wedding Party')
    add_sidebar(ws, 'Wedding Party')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 16
    ws.column_dimensions['H'].width = 14
    ws.column_dimensions['I'].width = 20
    ws.column_dimensions['J'].width = 16
    ws.column_dimensions['K'].width = 16

    headers = ['#', 'Name', 'Role', 'Phone', 'Attire Colour', 'Attire Details', 'Fitting Date', 'Notes']
    write_headers(ws, 5, 4, headers)

    party = [
        [1, 'Sarah Johnson', 'Maid of Honour', '(415) 555-0111', 'Dusty Blue', 'Floor-length chiffon', '2026-03-15', ''],
        [2, 'Emily Chen',    'Bridesmaid',     '(415) 555-0113', 'Dusty Blue', 'Floor-length chiffon', '2026-03-15', ''],
        [3, 'Laura King',    'Bridesmaid',     '(415) 555-0114', 'Dusty Blue', 'Floor-length chiffon', '2026-03-22', ''],
        [4, 'Nina Park',     'Bridesmaid',     '(415) 555-0115', 'Dusty Blue', 'Floor-length chiffon', '2026-03-22', ''],
        [5, 'Tom Smith',     'Best Man',       '(415) 555-0112', 'Navy',       'Navy suit, ivory tie', '2026-04-01', ''],
        [6, 'Marcus Webb',   'Groomsman',      '(415) 555-0114', 'Navy',       'Navy suit, ivory tie', '2026-04-01', ''],
        [7, 'Jake Torres',   'Groomsman',      '(415) 555-0116', 'Navy',       'Navy suit, ivory tie', '2026-04-08', ''],
        [8, 'Liam Chen',     'Groomsman',      '(415) 555-0117', 'Navy',       'Navy suit, ivory tie', '2026-04-08', ''],
        [9, 'Lily Johnson',  'Flower Girl',    '',               'Ivory',      'Short lace dress',     '',           'Age 6'],
        [10,'Finn Smith',    'Ring Bearer',    '',               'Navy',       'Mini suit',            '',           'Age 4'],
    ]

    for i, row in enumerate(party):
        write_row(ws, 6+i, 4, row, alt=i%2==1)


def build_food(ws):
    setup_sheet(ws, '🍽️  Food & Drinks')
    add_sidebar(ws, 'Food & Drinks')

    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 40
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 22

    def sec(r, title):
        for cc in range(4, 18):
            ws.cell(row=r, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
        c = ws.cell(row=r, column=4)
        c.value = title
        c.font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
        ws.row_dimensions[r].height = 20

    def food_row(r, label, detail, count='', notes=''):
        ws.row_dimensions[r].height = 18
        lc = ws.cell(row=r, column=4)
        lc.value = label; lc.style = 'data_cell'
        lc.font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
        dc = ws.cell(row=r, column=5)
        dc.value = detail; dc.style = 'data_cell'
        cc = ws.cell(row=r, column=6)
        cc.value = count; cc.style = 'data_cell'
        nc = ws.cell(row=r, column=7)
        nc.value = notes; nc.style = 'data_cell'

    sec(4, '🥂 COCKTAIL HOUR')
    write_headers(ws, 5, 4, ['Item', 'Description', 'Count / Qty', 'Notes'])
    food_row(6, 'Passed Appetiser 1',  'Caprese skewers with basil oil',      '200 pcs', '')
    food_row(7, 'Passed Appetiser 2',  'Mini crab cakes with remoulade',       '150 pcs', 'Shellfish alert')
    food_row(8, 'Passed Appetiser 3',  'Mushroom bruschetta (V)',               '150 pcs', 'Vegan option')
    food_row(9, 'Charcuterie Station', 'Artisan cheeses, cured meats, crackers','1 board', 'Serves ~60')

    sec(11, '🍽 DINNER SERVICE')
    write_headers(ws, 12, 4, ['Course', 'Description', 'Count / Qty', 'Notes'])
    food_row(13, 'Salad',    'Arugula, shaved parmesan, lemon vinaigrette', '120', 'V')
    food_row(14, 'Entrée 1', 'Pan-roasted chicken, herb jus, roasted veg',  '70',  '')
    food_row(15, 'Entrée 2', 'Pan-seared salmon, lemon butter, asparagus',  '30',  '')
    food_row(16, 'Entrée 3', 'Beef tenderloin, truffle sauce, potato gratin','15', 'Premium upgrade')
    food_row(17, 'Veg/Vegan','Roasted portobello, quinoa, tomato coulis',    '10',  'V/VE')
    food_row(18, 'Dessert',  'Wedding cake + macarons + fruit station',      '120', '')

    sec(20, '🍸 BAR')
    write_headers(ws, 21, 4, ['Item', 'Details', 'Quantity', 'Notes'])
    food_row(22, 'Signature Cocktail', '"Azure Dream" — gin, elderflower, blue curacao', '120 serves', 'Pre-batched')
    food_row(23, 'Wine – White',       'Sauvignon Blanc',    '20 bottles', '')
    food_row(24, 'Wine – Red',         'Pinot Noir',         '15 bottles', '')
    food_row(25, 'Champagne',          'Brut for toasts',    '12 bottles', '')
    food_row(26, 'Beer',               'Craft IPA + Lager',  '4 cases',    '')
    food_row(27, 'Non-Alcoholic',      'Sparkling water, juices, mocktails', 'Plentiful', '')

    sec(29, '🍰 DIETARY SUMMARY')
    write_headers(ws, 30, 4, ['Requirement', 'Count', 'Caterer Notified?', 'Notes'])
    dietary = [
        ('Vegetarian', '=COUNTIF(\'Guest List\'!K7:K500,"Vegetarian")', 'Yes', ''),
        ('Vegan',      '=COUNTIF(\'Guest List\'!K7:K500,"Vegan")',       'Yes', ''),
        ('Gluten Free','=COUNTIF(\'Guest List\'!K7:K500,"Gluten Free")', 'Yes', ''),
        ('Nut Allergy', '=COUNTIF(\'Guest List\'!K7:K500,"Nut Allergy")','Yes', 'Notify chef'),
        ('Halal',      '=COUNTIF(\'Guest List\'!K7:K500,"Halal")',       'No',  'Check with caterer'),
        ('Kosher',     '=COUNTIF(\'Guest List\'!K7:K500,"Kosher")',      'No',  ''),
    ]
    for i, (req, cnt, notified, notes) in enumerate(dietary):
        write_row(ws, 31+i, 4, [req, cnt, notified, notes], alt=i%2==1)


def build_photoshoot(ws):
    setup_sheet(ws, '📷  Photoshoot Shot List')
    add_sidebar(ws, 'Photoshoot')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 20
    ws.column_dimensions['F'].width = 36
    ws.column_dimensions['G'].width = 22
    ws.column_dimensions['H'].width = 12
    ws.column_dimensions['I'].width = 16

    headers = ['#', 'Moment', 'Shot Description', 'People Involved', 'Priority', 'Done?']
    write_headers(ws, 5, 4, headers)

    shots = [
        ('Getting Ready', 'Close-up of wedding dress hanging',            'Photographer only', 'Must Have', ''),
        ('Getting Ready', 'Bride putting on jewellery',                   'Bride',             'Must Have', ''),
        ('Getting Ready', 'Bridesmaids helping bride into dress',         'Bridal party',      'Must Have', ''),
        ('Getting Ready', 'Groom tying tie / getting boutonnière pinned', 'Groom + Best Man',  'Must Have', ''),
        ('Getting Ready', 'Bride first look in mirror',                   'Bride only',        'Must Have', ''),
        ('First Look',    'Private first look reaction',                  'Couple',            'Must Have', ''),
        ('First Look',    'Couple embracing after first look',            'Couple',            'Must Have', ''),
        ('Pre-Ceremony',  'Couple portrait — laughing/candid',            'Couple',            'Must Have', ''),
        ('Pre-Ceremony',  'Couple by ceremony arch',                      'Couple',            'Must Have', ''),
        ('Pre-Ceremony',  'Full wedding party group',                     'All wedding party', 'Must Have', ''),
        ('Pre-Ceremony',  'Bridesmaids only',                             'Bridesmaids',       'Must Have', ''),
        ('Pre-Ceremony',  'Groomsmen only',                               'Groomsmen',         'Must Have', ''),
        ('Ceremony',      'Processional walk down the aisle',             'Each person',       'Must Have', ''),
        ('Ceremony',      'Groom reaction to bride entering',             'Groom',             'Must Have', ''),
        ('Ceremony',      'Exchange of vows — wide shot',                 'Couple + guests',   'Must Have', ''),
        ('Ceremony',      'Ring exchange close-up',                       'Couple hands',      'Must Have', ''),
        ('Ceremony',      'First kiss',                                   'Couple',            'Must Have', ''),
        ('Ceremony',      'Recessional — walking back up the aisle',      'Couple',            'Must Have', ''),
        ('Family',        'Couple with both families',                    'Full families',     'Must Have', ''),
        ('Family',        'Couple with Bride\'s parents',                 'Bride + parents',   'Must Have', ''),
        ('Family',        'Couple with Groom\'s parents',                 'Groom + parents',   'Must Have', ''),
        ('Reception',     'Venue details — table settings, centrepieces', 'Photographer only', 'Nice to Have',''),
        ('Reception',     'Couple grand entrance',                        'Couple',            'Must Have', ''),
        ('Reception',     'First dance — close and wide',                 'Couple',            'Must Have', ''),
        ('Reception',     'Father-daughter / parent dance',               'Bride + dad',       'Must Have', ''),
        ('Reception',     'Cake cutting',                                 'Couple',            'Must Have', ''),
        ('Reception',     'Candid guests laughing / dancing',             'Various guests',    'Nice to Have',''),
        ('Reception',     'Couple sunset portraits (golden hour)',        'Couple',            'Must Have', ''),
        ('Send-Off',      'Sparkler send-off',                            'Couple + guests',   'Must Have', ''),
    ]

    for i, (moment, desc, people, priority, done) in enumerate(shots):
        write_row(ws, 6+i, 4, [i+1, moment, desc, people, priority, done], alt=i%2==1)

    ws.add_data_validation(dv('"Must Have,Nice to Have,If Time Allows"', 'H6:H200'))
    ws.add_data_validation(dv('"Yes,No"', 'I6:I200'))

    green_dxf = DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'))
    ws.conditional_formatting.add('I6:I200', Rule(type='containsText', operator='containsText',
        text='Yes', dxf=green_dxf, formula=['NOT(ISERROR(SEARCH("Yes",I6)))']))


def build_photo_gallery(ws):
    setup_sheet(ws, '🖼️  Photo Gallery Log')
    add_sidebar(ws, 'Photo Gallery')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 12
    ws.column_dimensions['H'].width = 14
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 22

    headers = ['#', 'Filename / Description', 'Moment', 'Favourite?', 'For Album?', 'Print Size', 'Notes']
    write_headers(ws, 5, 4, headers)

    samples = [
        [1, 'DSC_001_first_look',       'First Look',    'Yes', 'Yes', '10x8',  'Frame for home'],
        [2, 'DSC_045_ceremony_kiss',     'Ceremony',      'Yes', 'Yes', '12x10', 'Hero shot'],
        [3, 'DSC_102_first_dance',       'Reception',     'Yes', 'Yes', '10x8',  ''],
        [4, 'DSC_203_sparkler_sendoff',  'Send-Off',      'Yes', 'Yes', '10x8',  ''],
        [5, 'DSC_300_candid_guests',     'Reception',     'No',  'No',  '',      ''],
    ]

    for i, row in enumerate(samples):
        write_row(ws, 6+i, 4, row, alt=i%2==1)

    for i in range(len(samples), 100):
        for cc in range(4, 11):
            ws.cell(row=6+i, column=cc).style = 'data_cell' if i%2==0 else 'data_alt'

    ws.add_data_validation(dv('"Yes,No"', 'G6:H200'))


def build_music(ws):
    setup_sheet(ws, '🎵  Music & Playlist')
    add_sidebar(ws, 'Music')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 28
    ws.column_dimensions['F'].width = 24
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 18

    def sec(r, title):
        for cc in range(4, 16):
            ws.cell(row=r, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
        c = ws.cell(row=r, column=4)
        c.value = title
        c.font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
        ws.row_dimensions[r].height = 20

    def song_row(r, title, artist, moment, notes='', alt=False):
        write_row(ws, r, 4, ['', title, artist, moment, notes], alt=alt)

    r = 4
    sec(r, '🎻 CEREMONY'); r += 1
    write_headers(ws, r, 4, ['#', 'Song Title', 'Artist', 'Moment', 'Notes']); r += 1
    songs_cer = [
        ('Canon in D',               'Pachelbel',            'Prelude / Guest seating', ''),
        ('A Thousand Years',         'Christina Perri',      'Bridesmaids processional', ''),
        ('Marry Me',                 'Train',                'Bride processional',        'MUST HAVE'),
        ('Can\'t Help Falling in Love','Elvis Presley',      'Signing of register',       ''),
        ('All of Me',                'John Legend',          'Recessional',               ''),
    ]
    for i, (t, a, m, n) in enumerate(songs_cer):
        write_row(ws, r, 4, [i+1, t, a, m, n], alt=i%2==1); r += 1

    r += 1
    sec(r, '🥂 COCKTAIL HOUR'); r += 1
    write_headers(ws, r, 4, ['#', 'Song Title', 'Artist', 'Genre', 'Notes']); r += 1
    songs_cock = [
        ('La Vie En Rose',         'Édith Piaf',          'Jazz', ''),
        ('The Way You Look Tonight','Frank Sinatra',       'Jazz', ''),
        ('Beyond the Sea',         'Bobby Darin',         'Jazz', ''),
        ('Fly Me to the Moon',     'Frank Sinatra',       'Jazz', ''),
        ('At Last',                'Etta James',          'Soul', ''),
    ]
    for i, (t, a, g, n) in enumerate(songs_cock):
        write_row(ws, r, 4, [i+1, t, a, g, n], alt=i%2==1); r += 1

    r += 1
    sec(r, '🪩 RECEPTION / DANCING'); r += 1
    write_headers(ws, r, 4, ['#', 'Song Title', 'Artist', 'Moment', 'Notes']); r += 1
    songs_rec = [
        ('Thinking Out Loud',    'Ed Sheeran',        'First Dance',       'MUST HAVE'),
        ('Sugar',                'Maroon 5',          'Dancing',           ''),
        ('Uptown Funk',          'Bruno Mars',        'Dancing',           ''),
        ('September',            'Earth Wind & Fire', 'Dancing',           ''),
        ('Dancing Queen',        'ABBA',              'Dancing',           ''),
        ('Mr Brightside',        'The Killers',       'Dancing',           ''),
        ('Sweet Caroline',       'Neil Diamond',      'Group sing-along',  'MUST HAVE'),
        ('Last Dance',           'Donna Summer',      'Last Song',         ''),
    ]
    for i, (t, a, m, n) in enumerate(songs_rec):
        write_row(ws, r, 4, [i+1, t, a, m, n], alt=i%2==1); r += 1

    r += 1
    sec(r, '🚫 DO NOT PLAY'); r += 1
    write_headers(ws, r, 4, ['#', 'Song Title', 'Artist', 'Reason', '']); r += 1
    for i in range(5):
        for cc in range(4, 9):
            ws.cell(row=r+i, column=cc).style = 'data_cell' if i%2==0 else 'data_alt'


def build_gifts(ws):
    setup_sheet(ws, '🎁  Gifts & Thank You')
    add_sidebar(ws, 'Gifts & Thanks')

    ws.column_dimensions['D'].width = 6
    ws.column_dimensions['E'].width = 24
    ws.column_dimensions['F'].width = 22
    ws.column_dimensions['G'].width = 16
    ws.column_dimensions['H'].width = 13
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 18
    ws.column_dimensions['K'].width = 18

    # Summary
    for cc in range(4, 16):
        ws.cell(row=4, column=cc).fill = PatternFill(start_color=C['rose'], fill_type='solid')
    ws['D4'].value = 'Total Gifts:'
    ws['D4'].font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
    ws['E4'].value = '=COUNTA(F7:F500)'
    ws['E4'].font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    ws['G4'].value = 'Thank You Sent:'
    ws['G4'].font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
    ws['H4'].value = '=COUNTIF(J7:J500,"Yes")'
    ws['H4'].font  = Font(name='Calibri', size=9, bold=True, color=C['primary'])
    ws['I4'].value = 'Still Pending:'
    ws['I4'].font  = Font(name='Calibri', size=9, bold=True, color=C['dark'])
    ws['J4'].value = '=COUNTA(F7:F500)-COUNTIF(J7:J500,"Yes")'
    ws['J4'].font  = Font(name='Calibri', size=9, bold=True, color=C['danger'])

    headers = ['#', 'From', 'Gift Description', 'Approx Value ($)', 'Received?', 'Thank You?', 'Date Sent', 'Notes']
    write_headers(ws, 6, 4, headers)

    gifts = [
        [1, 'Emily & Daniel Chen',   'KitchenAid Stand Mixer',          450, 'Yes', 'Yes', '2026-06-20', 'From registry'],
        [2, 'Marcus & Sarah Webb',   'Cash gift',                        200, 'Yes', 'Yes', '2026-06-20', ''],
        [3, 'Robert & Anne Johnson', 'Dyson vacuum cleaner',             550, 'Yes', 'No',  '',           'Thank you overdue'],
        [4, 'Michelle Park',         'Personalised photo album + frame', 120, 'Yes', 'No',  '',           ''],
        [5, 'James & Laura King',    'Weekend getaway voucher',          300, 'Yes', 'No',  '',           ''],
    ]

    for i, row in enumerate(gifts):
        write_row(ws, 7+i, 4, row, alt=i%2==1)

    for i in range(len(gifts), 100):
        for cc in range(4, 12):
            ws.cell(row=7+i, column=cc).style = 'data_cell' if i%2==0 else 'data_alt'

    ws.add_data_validation(dv('"Yes,No"', 'H7:I500'))
    ws.add_data_validation(dv('"Yes,No,In Progress"', 'J7:J500'))

    green_dxf = DifferentialStyle(fill=PatternFill(fgColor='C6EFCE'))
    red_dxf   = DifferentialStyle(fill=PatternFill(fgColor='FFC7CE'))
    ws.conditional_formatting.add('J7:J500', Rule(type='containsText', operator='containsText',
        text='Yes', dxf=green_dxf, formula=['NOT(ISERROR(SEARCH("Yes",J7)))']))
    ws.conditional_formatting.add('J7:J500', Rule(type='containsText', operator='containsText',
        text='No', dxf=red_dxf, formula=['NOT(ISERROR(SEARCH("No",J7)))']))


def build_honeymoon(ws):
    setup_sheet(ws, '✈️  Honeymoon')
    add_sidebar(ws, 'Honeymoon')

    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 36
    ws.column_dimensions['F'].width = 22
    ws.column_dimensions['G'].width = 36

    input_fill = PatternFill(start_color='FEFBE8', fill_type='solid')
    lbl_fill   = PatternFill(start_color=C['blush'],  fill_type='solid')
    lbl_font   = Font(name='Calibri', size=9, bold=True, color=C['primary'])

    def sec(r, title):
        for cc in range(4, 18):
            ws.cell(row=r, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
        c = ws.cell(row=r, column=4)
        c.value = title
        c.font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
        ws.row_dimensions[r].height = 20

    def inp_row(r, col_l, col_i, label, val=''):
        ws.row_dimensions[r].height = 20
        lc = ws.cell(row=r, column=col_l)
        lc.value = label; lc.font = lbl_font; lc.fill = lbl_fill
        lc.alignment = Alignment(vertical='center')
        lc.border = Border(bottom=Side(style='thin', color=C['gray']))
        ic = ws.cell(row=r, column=col_i)
        ic.value = val; ic.fill = input_fill
        ic.font  = Font(name='Calibri', size=10)
        ic.alignment = Alignment(vertical='center')
        ic.border = Border(bottom=Side(style='thin', color=C['gray']))

    sec(4, '🌍 DESTINATION OVERVIEW')
    left = [(5,'Destination','Santorini, Greece'),(6,'Departure Date',''),(7,'Return Date',''),
            (8,'Duration','10 nights'),(9,'Budget ($)',7000)]
    right= [(5,'Airline','Delta / Aegean Air'),(6,'Flight Numbers','DL 401 / A3 612'),
            (7,'Hotel Name','Mystique Resort'),(8,'Hotel Address','Oia, Santorini 84702'),
            (9,'Confirmation #','HTL-98765')]

    for r, lbl, val in left:
        inp_row(r, 4, 5, lbl, val)
    for r, lbl, val in right:
        inp_row(r, 6, 7, lbl, val)

    sec(11, '📋 PACKING LIST — HONEYMOON')
    pack = ['Passports','Travel insurance docs','Flight + hotel confirmations','Foreign currency / travel card',
            'Sunscreen (SPF 50+)','Swimwear','Formal outfit for nice dinners','Camera + charger',
            'Universal power adapter','Guidebook / offline maps','Medication','Emergency contact list']
    for i, item in enumerate(pack):
        r = 12 + i
        ws.row_dimensions[r].height = 17
        ws.merge_cells(f'D{r}:G{r}')
        c = ws.cell(row=r, column=4)
        c.value = f'☐  {item}'
        c.font  = Font(name='Calibri', size=9, color='333333')
        c.fill  = PatternFill(start_color=C['data'] if i%2==0 else 'F0F4FA', fill_type='solid')
        c.alignment = Alignment(vertical='center')
        c.border = Border(bottom=Side(style='thin', color=C['gray']))

    sec(25, '📅 DAY-BY-DAY ITINERARY')
    write_headers(ws, 26, 4, ['Day', 'Date', 'Morning', 'Afternoon / Evening'])
    days = [
        ('Day 1', 'Arrival day', 'Transfer to hotel, check in', 'Sunset dinner at Ammoudi Bay'),
        ('Day 2', '',            'Explore Oia village',          'Catamaran sailing sunset cruise'),
        ('Day 3', '',            'Akrotiri archaeological site',  'Wine tasting at Santo Wines'),
        ('Day 4', '',            'Beach day at Red Beach',        'Fira nightlife'),
        ('Day 5', '',            'Cooking class',                 'Private villa dinner'),
        ('Day 6', '',            'Day trip to Thirassia island',  'Spa treatment'),
        ('Day 7', '',            'Perissa black sand beach',      'Farewell dinner'),
        ('Day 8', '',            'Last-minute shopping in Fira',  'Early rest — departure day'),
    ]
    for i, row in enumerate(days):
        write_row(ws, 27+i, 4, list(row), alt=i%2==1)


# ─────────────────────────────────────────────────────────────────────────────
#  DASHBOARD (built last so all source tabs exist)
# ─────────────────────────────────────────────────────────────────────────────

def build_dashboard(ws):
    setup_sheet(ws, '📊  Wedding Dashboard')
    add_sidebar(ws, 'Dashboard')

    # Wide content columns
    for i, w in enumerate([14, 2, 14, 2, 14, 2, 14, 2, 14, 2, 14]):
        ws.column_dimensions[get_column_letter(4+i)].width = w

    ws['D3'].value = "=Setup!E5&\" & \"&Setup!E6&\" — \"&TEXT(Setup!E7,\"DD MMMM YYYY\")"
    ws['D3'].font  = Font(name='Calibri', size=12, italic=True, color=C['secondary'])

    # ── KPI cards row 1 (row 5, each card 4 wide x 4 tall) ──────────────────
    kpi_data = [
        (5,  4,  '=COUNTIF(\'Guest List\'!G7:G500,"Yes")',              '#,##0',    'GUESTS ATTENDING'),
        (5,  9,  '=COUNTIF(\'Timeline\'!I6:I200,"Complete")',            '#,##0',    'TASKS COMPLETE'),
        (5,  14, '=COUNTIF(Vendors!M6:M200,"Booked")',                   '#,##0',    'VENDORS BOOKED'),
        (5,  19, '=IF(Setup!E7="","—",Setup!E7-TODAY())',               '#,##0',    'DAYS TO WEDDING'),
    ]
    for r, col, formula, fmt, label in kpi_data:
        kpi_card(ws, r, col, label, formula, fmt)

    kpi_data2 = [
        (12, 4,  '=IFERROR(Budget!K4/Budget!E4,0)',                     '0%',       'BUDGET USED'),
        (12, 9,  '=COUNTA(\'Guest List\'!E7:E500)',                     '#,##0',    'TOTAL INVITED'),
        (12, 14, '=COUNTIF(\'Guest List\'!G7:G500,"Pending")',          '#,##0',    'RSVPs PENDING'),
        (12, 19, '=IFERROR(COUNTIF(\'Timeline\'!I6:I200,"Complete")/COUNTIF(\'Timeline\'!I6:I200,"<>"),0)', '0%', 'PLANNING PROGRESS'),
    ]
    for r, col, formula, fmt, label in kpi_data2:
        kpi_card(ws, r, col, label, formula, fmt)

    # ── Charts ───────────────────────────────────────────────────────────────
    # Chart 1: Budget by Category (Bar)
    chart1 = BarChart()
    chart1.type = 'col'
    chart1.title = 'Budget vs Actual by Category'
    chart1.style = 10
    chart1.y_axis.title = 'Amount ($)'
    chart1.x_axis.title = 'Category'
    chart1.width  = 18
    chart1.height = 12

    # Use static ranges from Budget tab
    # Budget tab: col E = Category (col 5), col G = Budgeted (col 7), col H = Actual (col 8)
    # rows 7 to 27
    budgeted_ref = Reference(ws.parent['Budget'], min_col=7, max_col=7, min_row=7, max_row=27)
    actual_ref   = Reference(ws.parent['Budget'], min_col=8, max_col=8, min_row=7, max_row=27)
    cats_ref     = Reference(ws.parent['Budget'], min_col=6, max_col=6, min_row=7, max_row=27)

    from openpyxl.chart import Series
    s1 = Series(budgeted_ref, title='Budgeted')
    s2 = Series(actual_ref,   title='Actual')
    chart1.series.append(s1)
    chart1.series.append(s2)
    chart1.set_categories(cats_ref)
    ws.add_chart(chart1, 'D19')

    # Chart 2: RSVP Breakdown (Doughnut)
    chart2 = DoughnutChart()
    chart2.title  = 'Guest RSVP Status'
    chart2.style  = 10
    chart2.width  = 14
    chart2.height = 12

    rsvp_ws = ws.parent.create_sheet('_rsvp_data')
    rsvp_ws.sheet_state = 'hidden'
    rsvp_ws['A1'] = 'Status'; rsvp_ws['B1'] = 'Count'
    rsvp_ws['A2'] = 'Attending';  rsvp_ws['B2'] = "=COUNTIF('Guest List'!G7:G500,\"Yes\")"
    rsvp_ws['A3'] = 'Declined';   rsvp_ws['B3'] = "=COUNTIF('Guest List'!G7:G500,\"No\")"
    rsvp_ws['A4'] = 'Pending';    rsvp_ws['B4'] = "=COUNTIF('Guest List'!G7:G500,\"Pending\")"

    data_ref  = Reference(rsvp_ws, min_col=2, min_row=1, max_row=4)
    label_ref = Reference(rsvp_ws, min_col=1, min_row=2, max_row=4)
    chart2.add_data(data_ref, titles_from_data=True)
    chart2.set_categories(label_ref)
    ws.add_chart(chart2, 'O19')

    # Chart 3: Task completion by category (Bar)
    chart3 = BarChart()
    chart3.type  = 'bar'
    chart3.title = 'Timeline Tasks — Complete vs Total'
    chart3.style = 10
    chart3.width  = 18
    chart3.height = 12

    task_ws = ws.parent.create_sheet('_task_data')
    task_ws.sheet_state = 'hidden'
    categories = ['Planning', 'Vendors', 'Budget', 'Venue', 'Attire', 'Food', 'Guests', 'Ceremony', 'Travel']
    task_ws['A1'] = 'Category'; task_ws['B1'] = 'Complete'; task_ws['C1'] = 'Total'
    for i, cat in enumerate(categories):
        r = i + 2
        task_ws.cell(row=r, column=1).value = cat
        task_ws.cell(row=r, column=2).value = f'=COUNTIFS(\'Timeline\'!G6:G200,A{r},\'Timeline\'!I6:I200,"Complete")'
        task_ws.cell(row=r, column=3).value = f'=COUNTIF(\'Timeline\'!G6:G200,A{r})'

    complete_ref = Reference(task_ws, min_col=2, max_col=2, min_row=1, max_row=10)
    total_ref    = Reference(task_ws, min_col=3, max_col=3, min_row=1, max_row=10)
    cat_ref      = Reference(task_ws, min_col=1, min_row=2, max_row=10)
    s3 = Series(complete_ref, title='Complete')
    s4 = Series(total_ref,    title='Total')
    chart3.series.append(s3)
    chart3.series.append(s4)
    chart3.set_categories(cat_ref)
    ws.add_chart(chart3, 'D34')

    # Chart 4: Vendor spend (Bar)
    chart4 = BarChart()
    chart4.type  = 'col'
    chart4.title = 'Vendor Spend — Quote vs Deposit Paid'
    chart4.style = 10
    chart4.width  = 14
    chart4.height = 12

    vend_ws = ws.parent.create_sheet('_vendor_data')
    vend_ws.sheet_state = 'hidden'
    vend_ws['A1'] = 'Vendor';     vend_ws['B1'] = 'Quote';   vend_ws['C1'] = 'Deposit'
    vend_ws['A2'] = "='Vendors'!F6"; vend_ws['B2'] = "='Vendors'!I6"; vend_ws['C2'] = "='Vendors'!J6"
    for i in range(10):
        r = i + 2
        vend_ws.cell(row=r, column=1).value = f"='Vendors'!F{6+i}"
        vend_ws.cell(row=r, column=2).value = f"='Vendors'!I{6+i}"
        vend_ws.cell(row=r, column=3).value = f"='Vendors'!J{6+i}"

    vquote_ref = Reference(vend_ws, min_col=2, max_col=2, min_row=1, max_row=11)
    vdep_ref   = Reference(vend_ws, min_col=3, max_col=3, min_row=1, max_row=11)
    vname_ref  = Reference(vend_ws, min_col=1, min_row=2, max_row=11)
    s5 = Series(vquote_ref, title='Quote ($)')
    s6 = Series(vdep_ref,   title='Deposit Paid ($)')
    chart4.series.append(s5)
    chart4.series.append(s6)
    chart4.set_categories(vname_ref)
    ws.add_chart(chart4, 'O34')


# ─────────────────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    wb = Workbook()
    wb.remove(wb.active)
    add_named_styles(wb)

    # All data tabs first, Dashboard last (it references other sheets)
    tab_builders = [
        ('Instructions',  build_instructions),
        ('Setup',         build_setup),
        ('Save the Date', build_save_the_date),
        ('Theme',         build_theme),
        ('Calendar',      build_calendar),
        ('Timeline',      build_timeline),
        ('Day Itinerary', build_itinerary),
        ('Packing List',  build_packing),
        ('Vendors',       build_vendors),
        ('Venue Options', build_venue),
        ('Budget',        build_budget),
        ('Contact Info',  build_contacts),
        ('Guest List',    build_guest_list),
        ('Seating Plan',  build_seating),
        ('Wedding Party', build_wedding_party),
        ('Food & Drinks', build_food),
        ('Photoshoot',    build_photoshoot),
        ('Photo Gallery', build_photo_gallery),
        ('Music',         build_music),
        ('Gifts & Thanks',build_gifts),
        ('Honeymoon',     build_honeymoon),
        ('Dashboard',     build_dashboard),  # last — references all other sheets
    ]

    for name, builder in tab_builders:
        ws = wb.create_sheet(name)
        builder(ws)
        print(f'  ✓  {name}')

    # Move Dashboard to position 3 (after Instructions and Setup)
    wb.move_sheet('Dashboard', offset=-(len(tab_builders)-3))

    out = '/Users/gailjordan/Library/Mobile Documents/com~apple~CloudDocs/Claude/WeddingPlanner_Premium.xlsx'
    wb.save(out)
    print(f'\nSaved → {out}')
    return out

if __name__ == '__main__':
    main()
