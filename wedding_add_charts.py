"""
Patch: add pie and line charts to WeddingPlanner_Premium.xlsx
Adds 8 new charts across Dashboard, Budget, Guest List tabs.
"""
from openpyxl import load_workbook
from openpyxl.chart import (PieChart, DoughnutChart, LineChart, BarChart,
                             Reference, Series)
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

PATH = '/Users/gailjordan/Library/Mobile Documents/com~apple~CloudDocs/Claude/WeddingPlanner_Premium.xlsx'

C = {
    'primary':   '2C4A6E',
    'secondary': '5B7FA6',
    'bg':        'F5F7FB',
    'data':      'FDFEFF',
    'blush':     'EDD9E5',
    'gray':      'E0E5ED',
}

def pie_labels(chart):
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showPercent  = True
    chart.dataLabels.showCatName  = True
    chart.dataLabels.showVal      = False
    chart.dataLabels.showLegendKey = False
    return chart

def line_labels(chart):
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    return chart


def main():
    wb = load_workbook(PATH)

    # ─────────────────────────────────────────────────────────────────────────────
    #  HIDDEN HELPER SHEETS  (data backing the new charts)
    # ─────────────────────────────────────────────────────────────────────────────

    # ── Helper 1: Budget category totals ─────────────────────────────────────────
    bcat_ws = wb.create_sheet('_bcat_data')
    bcat_ws.sheet_state = 'hidden'
    bcat_ws['A1'] = 'Category'; bcat_ws['B1'] = 'Budgeted'; bcat_ws['C1'] = 'Actual'
    categories = [
        'Venue', 'Catering', 'Photography', 'Flowers',
        'Music', 'Attire', 'Hair & Beauty', 'Stationery',
        'Transport', 'Extras', 'Contingency',
    ]
    for i, cat in enumerate(categories):
        r = i + 2
        bcat_ws.cell(row=r, column=1).value = cat
        bcat_ws.cell(row=r, column=2).value = f'=SUMIF(Budget!E7:E200,A{r},Budget!H7:H200)'
        bcat_ws.cell(row=r, column=3).value = f'=SUMIF(Budget!E7:E200,A{r},Budget!I7:I200)'

    # ── Helper 2: Meal choice counts ─────────────────────────────────────────────
    meal_ws = wb.create_sheet('_meal_data')
    meal_ws.sheet_state = 'hidden'
    meal_ws['A1'] = 'Meal'; meal_ws['B1'] = 'Count'
    meals = ['Chicken', 'Fish', 'Beef', 'Vegetarian', 'Vegan', 'Kids Meal']
    for i, m in enumerate(meals):
        meal_ws.cell(row=i+2, column=1).value = m
        meal_ws.cell(row=i+2, column=2).value = f"=COUNTIF('Guest List'!J7:J500,\"{m}\")"

    # ── Helper 3: Vendor status counts ───────────────────────────────────────────
    vstatus_ws = wb.create_sheet('_vstatus_data')
    vstatus_ws.sheet_state = 'hidden'
    vstatus_ws['A1'] = 'Status'; vstatus_ws['B1'] = 'Count'
    statuses = ['Booked', 'In Progress', 'Not Started', 'Cancelled']
    for i, s in enumerate(statuses):
        vstatus_ws.cell(row=i+2, column=1).value = s
        vstatus_ws.cell(row=i+2, column=2).value = f"=COUNTIF(Vendors!M6:M200,\"{s}\")"

    # ── Helper 4: Timeline progress by timeframe ──────────────────────────────────
    tframe_ws = wb.create_sheet('_tframe_data')
    tframe_ws.sheet_state = 'hidden'
    tframe_ws['A1'] = 'Timeframe'; tframe_ws['B1'] = 'Complete'; tframe_ws['C1'] = 'Total'
    timeframes = ['12+ Months', '9–12 Months', '6–9 Months', '3–6 Months', '1–3 Months', '< 1 Month']
    for i, tf in enumerate(timeframes):
        r = i + 2
        tframe_ws.cell(row=r, column=1).value = tf
        tframe_ws.cell(row=r, column=2).value = (
            f"=COUNTIFS(Timeline!F6:F200,A{r},Timeline!I6:I200,\"Complete\")"
        )
        tframe_ws.cell(row=r, column=3).value = (
            f"=COUNTIF(Timeline!F6:F200,A{r})"
        )

    # ── Helper 5: Cumulative budget spend (for line chart) ───────────────────────
    cumul_ws = wb.create_sheet('_cumul_data')
    cumul_ws.sheet_state = 'hidden'
    cumul_ws['A1'] = 'Item #'; cumul_ws['B1'] = 'Cum. Budgeted'; cumul_ws['C1'] = 'Cum. Actual'
    budget_items = 21  # rows 7–27 in Budget tab
    for i in range(budget_items):
        r = i + 2
        brow = 7 + i
        cumul_ws.cell(row=r, column=1).value = i + 1
        if i == 0:
            cumul_ws.cell(row=r, column=2).value = f'=Budget!H{brow}'
            cumul_ws.cell(row=r, column=3).value = f'=Budget!I{brow}'
        else:
            cumul_ws.cell(row=r, column=2).value = f'=B{r-1}+Budget!H{brow}'
            cumul_ws.cell(row=r, column=3).value = f'=C{r-1}+Budget!I{brow}'

    # ── Helper 6: Dietary requirement counts ─────────────────────────────────────
    diet_ws = wb.create_sheet('_diet_data')
    diet_ws.sheet_state = 'hidden'
    diet_ws['A1'] = 'Requirement'; diet_ws['B1'] = 'Count'
    diets = ['Vegetarian', 'Vegan', 'Gluten Free', 'Nut Allergy', 'Halal', 'Kosher']
    for i, d in enumerate(diets):
        diet_ws.cell(row=i+2, column=1).value = d
        diet_ws.cell(row=i+2, column=2).value = f"=COUNTIF('Guest List'!K7:K500,\"{d}\")"

    # ─────────────────────────────────────────────────────────────────────────────
    #  DASHBOARD — 4 new charts (rows 50+)
    # ─────────────────────────────────────────────────────────────────────────────
    dash = wb['Dashboard']

    # Section header for new charts
    for cc in range(4, 26):
        dash.cell(row=49, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
    dash['D49'].value = 'ADDITIONAL INSIGHTS'
    dash['D49'].font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
    dash.row_dimensions[49].height = 20

    # Chart A: Budget Allocation Pie ──────────────────────────────────────────────
    chartA = PieChart()
    chartA.title  = 'Budget Allocation by Category'
    chartA.style  = 10
    chartA.width  = 14
    chartA.height = 12
    chartA = pie_labels(chartA)
    chartA.legend.position = 'r'

    dataA  = Reference(bcat_ws, min_col=2, max_col=2, min_row=1, max_row=len(categories)+1)
    labelA = Reference(bcat_ws, min_col=1, min_row=2, max_row=len(categories)+1)
    chartA.add_data(dataA, titles_from_data=True)
    chartA.set_categories(labelA)
    dash.add_chart(chartA, 'D50')

    # Chart B: Meal Choice Pie ────────────────────────────────────────────────────
    chartB = PieChart()
    chartB.title  = 'Guest Meal Choices'
    chartB.style  = 10
    chartB.width  = 14
    chartB.height = 12
    chartB = pie_labels(chartB)
    chartB.legend.position = 'r'

    dataB  = Reference(meal_ws, min_col=2, max_col=2, min_row=1, max_row=len(meals)+1)
    labelB = Reference(meal_ws, min_col=1, min_row=2, max_row=len(meals)+1)
    chartB.add_data(dataB, titles_from_data=True)
    chartB.set_categories(labelB)
    dash.add_chart(chartB, 'O50')

    # Chart C: Vendor Status Pie ──────────────────────────────────────────────────
    chartC = DoughnutChart()
    chartC.title  = 'Vendor Status Breakdown'
    chartC.style  = 10
    chartC.width  = 14
    chartC.height = 12
    chartC = pie_labels(chartC)
    chartC.legend.position = 'r'

    dataC  = Reference(vstatus_ws, min_col=2, max_col=2, min_row=1, max_row=len(statuses)+1)
    labelC = Reference(vstatus_ws, min_col=1, min_row=2, max_row=len(statuses)+1)
    chartC.add_data(dataC, titles_from_data=True)
    chartC.set_categories(labelC)
    dash.add_chart(chartC, 'D65')

    # Chart D: Planning Timeline Line (Complete vs Total per timeframe) ────────────
    chartD = LineChart()
    chartD.title   = 'Tasks Complete vs Total — by Timeframe'
    chartD.style   = 10
    chartD.y_axis.title = 'Number of Tasks'
    chartD.x_axis.title = 'Planning Window'
    chartD.width   = 14
    chartD.height  = 12
    chartD.legend.position = 'b'

    completeD = Reference(tframe_ws, min_col=2, max_col=2, min_row=1, max_row=len(timeframes)+1)
    totalD    = Reference(tframe_ws, min_col=3, max_col=3, min_row=1, max_row=len(timeframes)+1)
    catD      = Reference(tframe_ws, min_col=1, min_row=2, max_row=len(timeframes)+1)
    sD1 = Series(completeD, title='Complete')
    sD2 = Series(totalD,    title='Total')
    chartD.series.append(sD1)
    chartD.series.append(sD2)
    chartD.set_categories(catD)
    dash.add_chart(chartD, 'O65')

    print('  ✓  Dashboard: +4 charts (budget pie, meal pie, vendor donut, timeline line)')

    # ─────────────────────────────────────────────────────────────────────────────
    #  BUDGET TAB — 2 new charts
    # ─────────────────────────────────────────────────────────────────────────────
    budget_ws = wb['Budget']

    # Section header
    budget_ws.row_dimensions[32].height = 20
    for cc in range(4, 26):
        budget_ws.cell(row=32, column=cc).fill = PatternFill(start_color=C['secondary'], fill_type='solid')
    budget_ws['D32'].value = 'CHARTS'
    budget_ws['D32'].font  = Font(name='Calibri', size=10, bold=True, color='FFFFFF')

    # Chart E: Budget by Category Donut ──────────────────────────────────────────
    chartE = DoughnutChart()
    chartE.title  = 'Budget Allocation by Category'
    chartE.style  = 10
    chartE.width  = 16
    chartE.height = 14
    chartE = pie_labels(chartE)
    chartE.legend.position = 'r'

    dataE  = Reference(bcat_ws, min_col=2, max_col=2, min_row=1, max_row=len(categories)+1)
    labelE = Reference(bcat_ws, min_col=1, min_row=2, max_row=len(categories)+1)
    chartE.add_data(dataE, titles_from_data=True)
    chartE.set_categories(labelE)
    budget_ws.add_chart(chartE, 'D33')

    # Chart F: Cumulative Budget vs Actual Line ────────────────────────────────────
    chartF = LineChart()
    chartF.title   = 'Cumulative Budget vs Actual Spend'
    chartF.style   = 10
    chartF.y_axis.title = 'Amount ($)'
    chartF.x_axis.title = 'Budget Item #'
    chartF.width   = 16
    chartF.height  = 14
    chartF.legend.position = 'b'

    budgetedF = Reference(cumul_ws, min_col=2, max_col=2, min_row=1, max_row=budget_items+1)
    actualF   = Reference(cumul_ws, min_col=3, max_col=3, min_row=1, max_row=budget_items+1)
    catF      = Reference(cumul_ws, min_col=1, min_row=2, max_row=budget_items+1)
    sF1 = Series(budgetedF, title='Cumulative Budgeted')
    sF2 = Series(actualF,   title='Cumulative Actual')
    chartF.series.append(sF1)
    chartF.series.append(sF2)
    chartF.set_categories(catF)
    budget_ws.add_chart(chartF, 'N33')

    print('  ✓  Budget: +2 charts (category donut, cumulative spend line)')

    # ─────────────────────────────────────────────────────────────────────────────
    #  GUEST LIST TAB — 2 new charts
    # ─────────────────────────────────────────────────────────────────────────────
    guest_ws = wb['Guest List']

    # Find a safe row below the data (data goes to ~row 160 for 150 blank rows)
    chart_start_row = 12  # use a separate column area to the right (col R+)
    # Place charts to the right of the table in col R (18)

    # Chart G: Meal Choice Pie ────────────────────────────────────────────────────
    chartG = PieChart()
    chartG.title  = 'Meal Choice Breakdown'
    chartG.style  = 10
    chartG.width  = 14
    chartG.height = 12
    chartG = pie_labels(chartG)
    chartG.legend.position = 'b'

    dataG  = Reference(meal_ws, min_col=2, max_col=2, min_row=1, max_row=len(meals)+1)
    labelG = Reference(meal_ws, min_col=1, min_row=2, max_row=len(meals)+1)
    chartG.add_data(dataG, titles_from_data=True)
    chartG.set_categories(labelG)
    guest_ws.add_chart(chartG, 'R6')

    # Chart H: Dietary Requirements Bar ──────────────────────────────────────────
    chartH = BarChart()
    chartH.type   = 'col'
    chartH.title  = 'Dietary Requirements Count'
    chartH.style  = 10
    chartH.y_axis.title = 'Number of Guests'
    chartH.x_axis.title = 'Requirement'
    chartH.width  = 14
    chartH.height = 12
    chartH.legend.position = 'b'

    dataH  = Reference(diet_ws, min_col=2, max_col=2, min_row=1, max_row=len(diets)+1)
    labelH = Reference(diet_ws, min_col=1, min_row=2, max_row=len(diets)+1)
    sH = Series(dataH, title='Guests')
    chartH.series.append(sH)
    chartH.set_categories(labelH)
    guest_ws.add_chart(chartH, 'R24')

    print('  ✓  Guest List: +2 charts (meal pie, dietary bar)')

    # ─────────────────────────────────────────────────────────────────────────────
    #  VENDORS TAB — 1 new pie chart
    # ─────────────────────────────────────────────────────────────────────────────
    vendor_ws = wb['Vendors']

    chartI = PieChart()
    chartI.title  = 'Vendor Status Overview'
    chartI.style  = 10
    chartI.width  = 14
    chartI.height = 12
    chartI = pie_labels(chartI)
    chartI.legend.position = 'b'

    dataI  = Reference(vstatus_ws, min_col=2, max_col=2, min_row=1, max_row=len(statuses)+1)
    labelI = Reference(vstatus_ws, min_col=1, min_row=2, max_row=len(statuses)+1)
    chartI.add_data(dataI, titles_from_data=True)
    chartI.set_categories(labelI)
    vendor_ws.add_chart(chartI, 'R6')

    print('  ✓  Vendors: +1 chart (status pie)')

    # ─────────────────────────────────────────────────────────────────────────────
    #  SAVE
    # ─────────────────────────────────────────────────────────────────────────────
    wb.save(PATH)
    print(f'\nSaved → {PATH}')
    print(f'Total new charts added: 9')

    # Quality gate
    issues = []
    for ws in wb.worksheets:
        if ws.sheet_state == 'hidden':
            continue
        if ws.sheet_view.showGridLines:
            issues.append(f"{ws.title}: gridlines ON")
        for c in ws._charts:
            if not c.title:
                issues.append(f"{ws.title}: chart missing title")

    if issues:
        print('QUALITY ISSUES:', issues)
    else:
        print('Quality gate: PASSED')


if __name__ == '__main__':
    main()
