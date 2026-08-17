"""
Builds Brand_Reach_Audience_Growth_Dashboard.xlsx
- AudienceData: raw daily data (Power Query-style loaded table)
- Measures: monthly follower growth %, avg reach, avg impressions,
  engagement-per-post proxy, computed with SUMIFS/AVERAGEIFS formulas
- Dashboard: platform + month dropdown driving KPI cards and charts
"""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

daily = pd.read_csv("data/audience_growth.csv")
daily["month"] = pd.to_datetime(daily["date"]).dt.strftime("%Y-%m")
platforms = sorted(daily["platform"].unique().tolist())

FONT = "Arial"
NAVY = "1F2937"
BLUE = "2563EB"
LIGHT = "F3F4F6"

wb = Workbook()

# --- AudienceData sheet ---
ws1 = wb.active
ws1.title = "AudienceData"
ws1.append(list(daily.columns))
for row in daily.itertuples(index=False):
    ws1.append(list(row))
for cell in ws1[1]:
    cell.font = Font(name=FONT, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=NAVY)
tbl1 = Table(displayName="AudienceData", ref=f"A1:{get_column_letter(ws1.max_column)}{ws1.max_row}")
tbl1.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws1.add_table(tbl1)
for col in ws1.columns:
    ws1.column_dimensions[col[0].column_letter].width = 15

# --- Measures sheet: monthly x platform ---
ws2 = wb.create_sheet("Measures")
headers = ["month", "platform", "end_of_month_followers", "total_new_followers",
           "prior_month_followers", "growth_pct", "avg_daily_reach",
           "avg_daily_impressions", "total_posts", "reach_per_post"]
ws2.append(headers)
for cell in ws2[1]:
    cell.font = Font(name=FONT, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=NAVY)

months = sorted(daily["month"].unique().tolist())
r = 2
cell_map = {}
for platform in platforms:
    for i, m in enumerate(months):
        cell_map[(m, platform)] = r
        prior_ref = f"C{cell_map[(months[i-1], platform)]}" if i > 0 else ""

        ws2.cell(row=r, column=1, value=m)
        ws2.cell(row=r, column=2, value=platform)
        # end-of-month followers = MAX followers in that month (since it's cumulative)
        ws2.cell(row=r, column=3,
                  value=f'=_xlfn.MAXIFS(AudienceData[followers],AudienceData[month],A{r},AudienceData[platform],B{r})')
        # total new followers that month
        ws2.cell(row=r, column=4,
                  value=f'=SUMIFS(AudienceData[new_followers],AudienceData[month],A{r},AudienceData[platform],B{r})')
        # prior month followers
        ws2.cell(row=r, column=5, value=f"={prior_ref}" if prior_ref else 0)
        # growth %
        ws2.cell(row=r, column=6, value=f'=IFERROR((C{r}-E{r})/E{r},"n/a")')
        # avg daily reach
        ws2.cell(row=r, column=7,
                  value=f'=AVERAGEIFS(AudienceData[reach],AudienceData[month],A{r},AudienceData[platform],B{r})')
        # avg daily impressions
        ws2.cell(row=r, column=8,
                  value=f'=AVERAGEIFS(AudienceData[impressions],AudienceData[month],A{r},AudienceData[platform],B{r})')
        # total posts
        ws2.cell(row=r, column=9,
                  value=f'=SUMIFS(AudienceData[posts_published],AudienceData[month],A{r},AudienceData[platform],B{r})')
        # reach per post
        ws2.cell(row=r, column=10, value=f'=IFERROR(G{r}/I{r},"n/a")')
        r += 1

tbl2 = Table(displayName="Measures", ref=f"A1:{get_column_letter(ws2.max_column)}{ws2.max_row}")
tbl2.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
ws2.add_table(tbl2)
for col in ws2.columns:
    ws2.column_dimensions[col[0].column_letter].width = 20
ws2.freeze_panes = "A2"

# --- Dashboard sheet ---
ws3 = wb.create_sheet("Dashboard", 0)
ws3.sheet_view.showGridLines = False

ws3["B2"] = "BRAND REACH & AUDIENCE GROWTH DASHBOARD"
ws3["B2"].font = Font(name=FONT, size=16, bold=True, color=NAVY)

ws3["B4"] = "Select Platform:"
ws3["B4"].font = Font(name=FONT, bold=True)
ws3["C4"] = platforms[0]
ws3["C4"].font = Font(name=FONT, bold=True, color="FFFFFF")
ws3["C4"].fill = PatternFill("solid", fgColor=BLUE)
ws3["C4"].alignment = Alignment(horizontal="center")
dv = DataValidation(type="list", formula1=f'"{",".join(platforms)}"', allow_blank=False)
ws3.add_data_validation(dv)
dv.add(ws3["C4"])

ws3["B5"] = "Select Month:"
ws3["B5"].font = Font(name=FONT, bold=True)
ws3["C5"] = months[-1]
ws3["C5"].font = Font(name=FONT, bold=True, color="FFFFFF")
ws3["C5"].fill = PatternFill("solid", fgColor=BLUE)
ws3["C5"].alignment = Alignment(horizontal="center")
dv2 = DataValidation(type="list", formula1=f'"{",".join(months)}"', allow_blank=False)
ws3.add_data_validation(dv2)
dv2.add(ws3["C5"])

kpis = [
    ("Followers (EOM)", '=SUMIFS(Measures[end_of_month_followers],Measures[platform],$C$4,Measures[month],$C$5)', "#,##0"),
    ("New Followers", '=SUMIFS(Measures[total_new_followers],Measures[platform],$C$4,Measures[month],$C$5)', "#,##0"),
    ("MoM Growth %", '=IFERROR(SUMIFS(Measures[growth_pct],Measures[platform],$C$4,Measures[month],$C$5),0)', "0.0%"),
    ("Avg Daily Reach", '=SUMIFS(Measures[avg_daily_reach],Measures[platform],$C$4,Measures[month],$C$5)', "#,##0"),
    ("Avg Daily Impressions", '=SUMIFS(Measures[avg_daily_impressions],Measures[platform],$C$4,Measures[month],$C$5)', "#,##0"),
    ("Reach per Post", '=IFERROR(SUMIFS(Measures[reach_per_post],Measures[platform],$C$4,Measures[month],$C$5),0)', "#,##0"),
]

start_row = 8
col_start = 2
for i, (label, formula, numfmt) in enumerate(kpis):
    c = col_start + i * 2
    ws3.merge_cells(start_row=start_row, start_column=c, end_row=start_row, end_column=c + 1)
    cell = ws3.cell(row=start_row, column=c, value=label)
    cell.font = Font(name=FONT, bold=True, size=10, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(horizontal="center")

    ws3.merge_cells(start_row=start_row + 1, start_column=c, end_row=start_row + 2, end_column=c + 1)
    vcell = ws3.cell(row=start_row + 1, column=c, value=formula)
    vcell.number_format = numfmt
    vcell.font = Font(name=FONT, bold=True, size=14, color=BLUE)
    vcell.alignment = Alignment(horizontal="center", vertical="center")
    vcell.fill = PatternFill("solid", fgColor=LIGHT)

# Chart 1: follower growth trend for selected platform
ws3["B13"] = "Follower Growth Trend — Selected Platform"
ws3["B13"].font = Font(name=FONT, bold=True, size=12, color=NAVY)
ws3["B14"] = "month"
ws3["C14"] = "followers"
for i, m in enumerate(months):
    ws3.cell(row=15 + i, column=2, value=m)
    ws3.cell(row=15 + i, column=3,
              value=f'=SUMIFS(Measures[end_of_month_followers],Measures[platform],$C$4,Measures[month],B{15+i})')

chart1 = LineChart()
chart1.title = "Follower Growth Trend"
chart1.style = 10
data = Reference(ws3, min_col=3, min_row=14, max_row=14 + len(months))
cats = Reference(ws3, min_col=2, min_row=15, max_row=14 + len(months))
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats)
chart1.width, chart1.height = 16, 8
ws3.add_chart(chart1, "F13")

# Chart 2: platform comparison for selected month
comp_row = 15 + len(months) + 2
ws3.cell(row=comp_row, column=2, value="Platform Comparison — Selected Month").font = Font(name=FONT, bold=True, size=12, color=NAVY)
ws3.cell(row=comp_row + 1, column=2, value="platform")
ws3.cell(row=comp_row + 1, column=3, value="followers")
for i, platform in enumerate(platforms):
    ws3.cell(row=comp_row + 2 + i, column=2, value=platform)
    ws3.cell(row=comp_row + 2 + i, column=3,
              value=f'=SUMIFS(Measures[end_of_month_followers],Measures[platform],B{comp_row+2+i},Measures[month],$C$5)')

chart2 = BarChart()
chart2.title = "Followers by Platform"
chart2.style = 12
data2 = Reference(ws3, min_col=3, min_row=comp_row + 1, max_row=comp_row + 1 + len(platforms))
cats2 = Reference(ws3, min_col=2, min_row=comp_row + 2, max_row=comp_row + 1 + len(platforms))
chart2.add_data(data2, titles_from_data=True)
chart2.set_categories(cats2)
chart2.width, chart2.height = 16, 8
ws3.add_chart(chart2, f"F{comp_row}")

for col, width in {"A": 3, "B": 24, "C": 16}.items():
    ws3.column_dimensions[col].width = width

wb.save("Brand_Reach_Audience_Growth_Dashboard.xlsx")
print("Saved Brand_Reach_Audience_Growth_Dashboard.xlsx")
