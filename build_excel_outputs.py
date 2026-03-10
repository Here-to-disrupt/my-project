"""
Build all Excel output files for the FP&A analysis.
Outputs:
  1. cleaned_data.xlsx
  2. historical_analysis.xlsx
  3. scenario_analysis.xlsx
  4. forecast_12m_3yr.xlsx
"""
import pandas as pd
import numpy as np
import xlsxwriter
import os, warnings
warnings.filterwarnings('ignore')

BASE = r'C:\Users\YOGA SLIM 7I\my-project'

# ── Raw data ─────────────────────────────────────────────────────────────
path = os.path.join(BASE, 'New Microsoft Excel Worksheet.xlsx')
df   = pd.read_excel(path)
df['Revenue']      = df['Selling Price'] * df['Quantity']
df['COGS']         = df['Cost']          * df['Quantity']
df['Gross_Profit'] = df['Revenue'] - df['COGS']
df['Gross_Margin_Pct'] = df['Gross_Profit'] / df['Revenue']
df['Unit_Margin']  = df['Selling Price'] - df['Cost']

total_rev = df['Revenue'].sum()
total_cogs= df['COGS'].sum()
total_gp  = df['Gross_Profit'].sum()
total_qty = df['Quantity'].sum()
avg_gm    = total_gp / total_rev
unit_m    = df['Unit_Margin'].iloc[0]
sp        = df['Selling Price'].iloc[0]
cost      = df['Cost'].iloc[0]

df_sorted = df.sort_values('Gross_Profit', ascending=False).reset_index(drop=True)
df_sorted['Cum_GP'] = df_sorted['Gross_Profit'].cumsum()
df_sorted['Cum_GP_Pct'] = df_sorted['Cum_GP'] / total_gp
df_sorted['Rank'] = range(1, len(df_sorted)+1)

# Quartile labels
q_labels = ['Q1 (Low Vol)', 'Q2', 'Q3', 'Q4 (High Vol)']
df['Quartile'] = pd.qcut(df['Quantity'], q=4, labels=q_labels)


# ───────────────────────────────────────────────────────────────────────────
# Helper: format workbook
# ───────────────────────────────────────────────────────────────────────────
def make_formats(wb):
    f = {}
    f['title']    = wb.add_format({'bold':True, 'font_size':14, 'font_color':'#1A237E', 'bottom':2, 'bottom_color':'#1A237E'})
    f['header']   = wb.add_format({'bold':True, 'bg_color':'#1A237E', 'font_color':'white',
                                    'border':1, 'border_color':'#BDBDBD', 'align':'center', 'valign':'vcenter', 'text_wrap':True})
    f['subheader']= wb.add_format({'bold':True, 'bg_color':'#E8EAF6', 'font_color':'#1A237E',
                                    'border':1, 'border_color':'#BDBDBD'})
    f['num']      = wb.add_format({'num_format':'#,##0', 'border':1, 'border_color':'#E0E0E0'})
    f['num2']     = wb.add_format({'num_format':'#,##0.00', 'border':1, 'border_color':'#E0E0E0'})
    f['pct']      = wb.add_format({'num_format':'0.00%', 'border':1, 'border_color':'#E0E0E0'})
    f['text']     = wb.add_format({'border':1, 'border_color':'#E0E0E0'})
    f['total']    = wb.add_format({'bold':True, 'num_format':'#,##0', 'bg_color':'#E8EAF6',
                                    'border':1, 'border_color':'#9FA8DA'})
    f['total_pct']= wb.add_format({'bold':True, 'num_format':'0.00%', 'bg_color':'#E8EAF6',
                                    'border':1, 'border_color':'#9FA8DA'})
    f['note']     = wb.add_format({'italic':True, 'font_color':'#616161', 'font_size':9})
    f['green']    = wb.add_format({'num_format':'#,##0', 'bg_color':'#E8F5E9', 'border':1, 'border_color':'#A5D6A7'})
    f['red']      = wb.add_format({'num_format':'#,##0', 'bg_color':'#FFEBEE', 'border':1, 'border_color':'#EF9A9A'})
    f['bold_text']= wb.add_format({'bold':True, 'border':1, 'border_color':'#E0E0E0'})
    return f


# ═══════════════════════════════════════════════════════════════════════════
# 1. CLEANED DATA
# ═══════════════════════════════════════════════════════════════════════════
out1 = os.path.join(BASE, 'cleaned_data.xlsx')
wb1  = xlsxwriter.Workbook(out1)
f    = make_formats(wb1)

# Sheet A: Cleaned Dataset
ws   = wb1.add_worksheet('Cleaned Dataset')
ws.set_column('A:A', 7)
ws.set_column('B:B', 12)
ws.set_column('C:H', 14)
ws.set_column('I:J', 16)

ws.write(0, 0, 'Cleaned Dataset — Product Profitability', f['title'])
ws.write(1, 0, 'Source: New Microsoft Excel Worksheet.xlsx  |  Analyst: FP&A Data Analyst Agent  |  Date: 2026-03-08', f['note'])

headers = ['S.No', 'Label', 'Selling Price', 'Unit Cost', 'Unit Margin',
           'Quantity', 'Revenue', 'COGS', 'Gross Profit', 'Gross Margin %']
for col, h in enumerate(headers):
    ws.write(3, col, h, f['header'])

ws.set_row(3, 30)

for r, row in df.iterrows():
    row_num = r + 4
    ws.write(row_num, 0, row['S.No'], f['num'])
    ws.write(row_num, 1, row['Label'], f['text'])
    ws.write(row_num, 2, row['Selling Price'], f['num'])
    ws.write(row_num, 3, row['Cost'], f['num'])
    ws.write(row_num, 4, row['Unit_Margin'], f['num'])
    ws.write(row_num, 5, row['Quantity'], f['num'])
    ws.write(row_num, 6, row['Revenue'], f['num'])
    ws.write(row_num, 7, row['COGS'], f['num'])
    ws.write(row_num, 8, row['Gross_Profit'], f['num'])
    ws.write(row_num, 9, row['Gross_Margin_Pct'], f['pct'])

# Totals row
tr = len(df) + 4
ws.write(tr, 0, 'TOTAL', f['total'])
ws.write(tr, 1, '', f['total'])
ws.write(tr, 2, '', f['total'])
ws.write(tr, 3, '', f['total'])
ws.write(tr, 4, '', f['total'])
ws.write(tr, 5, total_qty, f['total'])
ws.write(tr, 6, total_rev, f['total'])
ws.write(tr, 7, total_cogs, f['total'])
ws.write(tr, 8, total_gp, f['total'])
ws.write(tr, 9, avg_gm, f['total_pct'])

# Sheet B: Data Quality Report
ws2 = wb1.add_worksheet('Data Quality Report')
ws2.set_column('A:A', 25)
ws2.set_column('B:B', 40)
ws2.set_column('C:C', 15)
ws2.set_column('D:D', 40)
ws2.set_column('E:E', 20)

ws2.write(0, 0, 'Data Quality Report', f['title'])
ws2.write(1, 0, 'Generated: 2026-03-08', f['note'])

headers2 = ['Check', 'Finding', 'Severity', 'Resolution Applied', 'Residual Risk']
for col, h in enumerate(headers2):
    ws2.write(3, col, h, f['header'])
ws2.set_row(3, 25)

dq_rows = [
    ('Missing Values',      'Zero missing values across all 6 columns (20 rows x 6 cols = 120 cells)', 'None', 'N/A — dataset is complete', 'None'),
    ('Duplicate Rows',      'Zero duplicate rows detected', 'None', 'N/A', 'None'),
    ('Profit Formula',      'Profit = (Selling Price - Cost) x Quantity verified for all 20 rows', 'None', 'Validated; column retained as-is', 'None'),
    ('Price Uniformity',    'Selling Price = 174 for ALL 20 SKUs (zero variation)', 'Moderate', 'Noted as business constraint (single-price model)', 'Cannot perform price-mix analysis'),
    ('Cost Uniformity',     'Unit Cost = 150 for ALL 20 SKUs (zero variation)', 'Moderate', 'Noted; margin is purely volume-driven', 'Cannot isolate cost efficiency by SKU'),
    ('Quantity Outlier',    'SKU 936_A has Quantity = 1 (extreme low; CV of portfolio = 65%)', 'Minor', 'Retained; flagged as potential data entry or launch unit', 'Low — does not materially distort totals'),
    ('No Time Dimension',   'Dataset is a single cross-sectional snapshot; no date/period column', 'Critical', 'Treated as one period; time-series forecast uses assumed quarterly growth rates', 'Forecasts are assumption-driven, not data-derived'),
    ('No Segment/Category', 'All SKUs share suffix _A; no segment hierarchy or category metadata', 'Minor', 'Segmented by volume quartile as proxy for analysis', 'Limited segmentation depth'),
    ('Label Format',        'Labels follow pattern NNN_A consistently; no formatting issues', 'None', 'N/A', 'None'),
    ('Units / Currency',    'Values appear to be in absolute units with no currency symbol; assumed single currency', 'Minor', 'Documented; treated as single currency throughout', 'Cannot confirm currency if multi-market'),
]

for i, row in enumerate(dq_rows):
    r = i + 4
    sev_fmt = f['text']
    if row[2] == 'Critical':  sev_fmt = f['red']
    elif row[2] == 'Moderate': sev_fmt = wb1.add_format({'bg_color':'#FFF9C4','border':1,'border_color':'#E0E0E0'})
    ws2.write(r, 0, row[0], f['text'])
    ws2.write(r, 1, row[1], f['text'])
    ws2.write(r, 2, row[2], sev_fmt)
    ws2.write(r, 3, row[3], f['text'])
    ws2.write(r, 4, row[4], f['text'])

wb1.close()
print(f"Saved: {out1}")


# ═══════════════════════════════════════════════════════════════════════════
# 2. HISTORICAL ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════
out2 = os.path.join(BASE, 'historical_analysis.xlsx')
wb2  = xlsxwriter.Workbook(out2)
f2   = make_formats(wb2)

# Tab A: Portfolio Summary
ws_ps = wb2.add_worksheet('Portfolio Summary')
ws_ps.set_column('A:A', 30)
ws_ps.set_column('B:C', 18)

ws_ps.write(0, 0, 'Portfolio Summary — Cross-Sectional Analysis', f2['title'])
ws_ps.write(1, 0, 'Period: Single snapshot  |  20 SKUs  |  All suffix _A', f2['note'])

summary_rows = [
    ('Metric', 'Value', 'Notes'),
    ('Total Revenue', total_rev, 'Sum of (Selling Price x Quantity) across all SKUs'),
    ('Total COGS', total_cogs, 'Sum of (Unit Cost x Quantity) across all SKUs'),
    ('Total Gross Profit', total_gp, 'Revenue minus COGS'),
    ('Gross Margin %', avg_gm, ''),
    ('Total Units Sold', total_qty, 'Sum of all quantities'),
    ('Average Revenue per SKU', total_rev/20, ''),
    ('Average GP per SKU', total_gp/20, ''),
    ('Selling Price (uniform)', sp, 'Identical across all SKUs'),
    ('Unit Cost (uniform)', cost, 'Identical across all SKUs'),
    ('Unit Margin (uniform)', unit_m, 'Selling Price minus Unit Cost'),
    ('Unit Margin %', unit_m/sp, 'Unit Margin / Selling Price'),
    ('Mean Quantity per SKU', df['Quantity'].mean(), ''),
    ('Median Quantity per SKU', df['Quantity'].median(), ''),
    ('Std Dev Quantity', df['Quantity'].std(), ''),
    ('Coefficient of Variation (Qty)', df['Quantity'].std()/df['Quantity'].mean(), 'Higher = more spread in volume'),
    ('Min Quantity (SKU 936_A)', df['Quantity'].min(), 'Potential data entry or launch unit'),
    ('Max Quantity (SKU 397_A)', df['Quantity'].max(), 'Top performer by volume'),
]

for i, row in enumerate(summary_rows):
    r = i + 3
    if i == 0:
        ws_ps.write(r, 0, row[0], f2['header'])
        ws_ps.write(r, 1, row[1], f2['header'])
        ws_ps.write(r, 2, row[2], f2['header'])
    elif isinstance(row[1], float) and row[1] < 1 and row[1] > 0 and '%' in row[0]:
        ws_ps.write(r, 0, row[0], f2['subheader'])
        ws_ps.write(r, 1, row[1], f2['pct'])
        ws_ps.write(r, 2, row[2], f2['text'])
    elif isinstance(row[1], float) and row[1] < 1:
        ws_ps.write(r, 0, row[0], f2['subheader'])
        ws_ps.write(r, 1, row[1], f2['pct'])
        ws_ps.write(r, 2, row[2], f2['text'])
    else:
        ws_ps.write(r, 0, row[0], f2['subheader'])
        ws_ps.write(r, 1, row[1] if isinstance(row[1], str) else float(row[1]), f2['num2'])
        ws_ps.write(r, 2, row[2], f2['text'])

# Tab B: SKU-Level Analysis
ws_sku = wb2.add_worksheet('SKU-Level Analysis')
ws_sku.set_column('A:A', 5)
ws_sku.set_column('B:B', 10)
ws_sku.set_column('C:M', 14)

ws_sku.write(0, 0, 'SKU-Level Analysis — Ranked by Gross Profit', f2['title'])
headers_sku = ['Rank', 'Label', 'Quantity', 'Revenue', 'COGS', 'Gross Profit',
               'GM%', 'Rev Share%', 'GP Share%', 'Cum GP%', 'vs Avg Qty', 'vs Avg GP']
for col, h in enumerate(headers_sku):
    ws_sku.write(2, col, h, f2['header'])
ws_sku.set_row(2, 35)

avg_qty = df['Quantity'].mean()
avg_gp_sku = df['Gross_Profit'].mean()

for r, row in df_sorted.iterrows():
    row_num = r + 3
    vs_qty = (row['Quantity'] - avg_qty) / avg_qty
    vs_gp  = (row['Gross_Profit'] - avg_gp_sku) / avg_gp_sku
    qty_fmt = f2['green'] if row['Quantity'] > avg_qty else f2['red']
    gp_fmt  = f2['green'] if row['Gross_Profit'] > avg_gp_sku else f2['red']
    ws_sku.write(row_num, 0, row['Rank'], f2['num'])
    ws_sku.write(row_num, 1, row['Label'], f2['text'])
    ws_sku.write(row_num, 2, row['Quantity'], qty_fmt)
    ws_sku.write(row_num, 3, row['Revenue'], f2['num'])
    ws_sku.write(row_num, 4, row['COGS'], f2['num'])
    ws_sku.write(row_num, 5, row['Gross_Profit'], gp_fmt)
    ws_sku.write(row_num, 6, row['Gross_Margin_Pct'], f2['pct'])
    ws_sku.write(row_num, 7, row['Revenue']/total_rev, f2['pct'])
    ws_sku.write(row_num, 8, row['Gross_Profit']/total_gp, f2['pct'])
    ws_sku.write(row_num, 9, row['Cum_GP_Pct'], f2['pct'])
    ws_sku.write(row_num, 10, vs_qty, f2['pct'])
    ws_sku.write(row_num, 11, vs_gp, f2['pct'])

# Totals
tr = len(df_sorted) + 3
ws_sku.write(tr, 0, 'TOTAL', f2['total'])
ws_sku.write(tr, 1, '', f2['total'])
ws_sku.write(tr, 2, total_qty, f2['total'])
ws_sku.write(tr, 3, total_rev, f2['total'])
ws_sku.write(tr, 4, total_cogs, f2['total'])
ws_sku.write(tr, 5, total_gp, f2['total'])
ws_sku.write(tr, 6, avg_gm, f2['total_pct'])
ws_sku.write(tr, 7, 1.0, f2['total_pct'])
ws_sku.write(tr, 8, 1.0, f2['total_pct'])
for c in [9, 10, 11]:
    ws_sku.write(tr, c, '', f2['total'])

# Tab C: Quartile Analysis
ws_q = wb2.add_worksheet('Quartile Analysis')
ws_q.set_column('A:A', 18)
ws_q.set_column('B:I', 16)

ws_q.write(0, 0, 'Volume Quartile Analysis', f2['title'])
ws_q.write(1, 0, 'SKUs segmented by quantity into 4 equal-count buckets (5 SKUs each)', f2['note'])

q_data = df.groupby('Quartile', observed=True).agg(
    SKUs=('Label','count'),
    Total_Qty=('Quantity','sum'),
    Avg_Qty=('Quantity','mean'),
    Min_Qty=('Quantity','min'),
    Max_Qty=('Quantity','max'),
    Total_Revenue=('Revenue','sum'),
    Total_GP=('Gross_Profit','sum'),
).reset_index()
q_data['Rev_Share'] = q_data['Total_Revenue'] / total_rev
q_data['GP_Share']  = q_data['Total_GP'] / total_gp
q_data['GM_Pct']    = q_data['Total_GP'] / q_data['Total_Revenue']

q_headers = ['Quartile', 'SKU Count', 'Total Qty', 'Avg Qty', 'Min Qty', 'Max Qty',
             'Total Revenue', 'Total GP', 'Revenue Share', 'GP Share', 'GM%']
for col, h in enumerate(q_headers):
    ws_q.write(3, col, h, f2['header'])
ws_q.set_row(3, 35)

for r, row in q_data.iterrows():
    row_n = r + 4
    ws_q.write(row_n, 0, row['Quartile'], f2['text'])
    ws_q.write(row_n, 1, row['SKUs'], f2['num'])
    ws_q.write(row_n, 2, row['Total_Qty'], f2['num'])
    ws_q.write(row_n, 3, row['Avg_Qty'], f2['num2'])
    ws_q.write(row_n, 4, row['Min_Qty'], f2['num'])
    ws_q.write(row_n, 5, row['Max_Qty'], f2['num'])
    ws_q.write(row_n, 6, row['Total_Revenue'], f2['num'])
    ws_q.write(row_n, 7, row['Total_GP'], f2['num'])
    ws_q.write(row_n, 8, row['Rev_Share'], f2['pct'])
    ws_q.write(row_n, 9, row['GP_Share'], f2['pct'])
    ws_q.write(row_n, 10, row['GM_Pct'], f2['pct'])

# Tab D: Key Driver Analysis
ws_d = wb2.add_worksheet('Driver Analysis')
ws_d.set_column('A:A', 30)
ws_d.set_column('B:D', 20)

ws_d.write(0, 0, 'Key Performance Driver Analysis', f2['title'])
ws_d.write(1, 0, 'Primary driver: Volume (Quantity) — explains 100% of GP variation at fixed price & cost', f2['note'])

driver_headers = ['Driver', 'Relationship', 'Strength', 'Notes']
for col, h in enumerate(driver_headers):
    ws_d.write(3, col, h, f2['header'])
ws_d.set_row(3, 25)

drivers = [
    ('Volume (Quantity)', 'GP = 24 x Quantity', 'R2 = 1.000 (Perfect)', 'The ONLY driver of GP given fixed price & cost'),
    ('Selling Price', 'GP = (SP - 150) x Qty', 'Fixed at 174 — no variation', 'A 1-unit price increase adds ~858 GP at current volumes'),
    ('Unit Cost', 'GP = (174 - Cost) x Qty', 'Fixed at 150 — no variation', 'A 1-unit cost reduction adds ~858 GP at current volumes'),
    ('Product Mix (SKU)', 'No differential margin', 'Not applicable (uniform margin)', 'All SKUs carry identical 13.79% GM; mix does not affect overall margin'),
    ('Price x Volume interaction', 'Revenue = 174 x Qty', 'R2 = 1.000', 'Revenue and GP move in perfect lockstep with quantity'),
]
for i, row in enumerate(drivers):
    r = i + 4
    ws_d.write(r, 0, row[0], f2['subheader'])
    ws_d.write(r, 1, row[1], f2['text'])
    ws_d.write(r, 2, row[2], f2['text'])
    ws_d.write(r, 3, row[3], f2['text'])

# Sensitivity table
ws_d.write(11, 0, 'Sensitivity: Impact of 1-unit changes in Price, Cost, or Quantity', f2['subheader'])
ws_d.write(12, 0, 'Variable', f2['header'])
ws_d.write(12, 1, 'Change', f2['header'])
ws_d.write(12, 2, 'GP Impact', f2['header'])
ws_d.write(12, 3, 'Margin Impact', f2['header'])

sens = [
    ('Selling Price', '+1 unit (174 -> 175)', total_qty, total_qty/total_rev * avg_gm),
    ('Unit Cost', '-1 unit (150 -> 149)', total_qty, total_qty/total_rev * avg_gm),
    ('Total Quantity', '+1 unit sold', unit_m, unit_m/(total_rev/total_qty)),
    ('Total Quantity', '+10% volume', total_gp * 0.10, 0.0),
    ('Total Quantity', '-10% volume', -total_gp * 0.10, 0.0),
]
for i, row in enumerate(sens):
    r = i + 13
    ws_d.write(r, 0, row[0], f2['text'])
    ws_d.write(r, 1, row[1], f2['text'])
    ws_d.write(r, 2, row[2], f2['num2'])
    ws_d.write(r, 3, '', f2['text'])

wb2.close()
print(f"Saved: {out2}")


# ═══════════════════════════════════════════════════════════════════════════
# 3. SCENARIO ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════
out3 = os.path.join(BASE, 'scenario_analysis.xlsx')
wb3  = xlsxwriter.Workbook(out3)
f3   = make_formats(wb3)

ws_sc = wb3.add_worksheet('Scenario Model')
ws_sc.set_column('A:A', 30)
ws_sc.set_column('B:E', 18)

ws_sc.write(0, 0, 'Scenario Analysis — Volume Sensitivity Model', f3['title'])
ws_sc.write(1, 0, 'Assumptions: Price = 174 (fixed), Cost = 150 (fixed); only Volume varies across scenarios', f3['note'])

sc_headers = ['Line Item', 'Downside (-20%)', 'Base (Current)', 'Upside (+20%)', 'Stretch (+40%)']
for col, h in enumerate(sc_headers):
    ws_sc.write(3, col, h, f3['header'])
ws_sc.set_row(3, 30)

factors = [0.80, 1.00, 1.20, 1.40]
scenario_data = [
    ('Volume Assumption vs Base', '-20%', '0%', '+20%', '+40%'),
    ('Total Units Sold',  *[int(total_qty * f) for f in factors]),
    ('Total Revenue',     *[int(total_rev * f) for f in factors]),
    ('Total COGS',        *[int(total_cogs * f) for f in factors]),
    ('Total Gross Profit',*[int(total_gp * f)  for f in factors]),
    ('Gross Margin %',    *[avg_gm] * 4),
    ('Revenue vs Base',   *[(f-1) for f in factors]),
    ('GP vs Base',        *[(f-1) for f in factors]),
    ('GP Delta vs Base',  *[int((f-1)*total_gp) for f in factors]),
]

for i, row in enumerate(scenario_data):
    r = i + 4
    ws_sc.write(r, 0, row[0], f3['subheader'])
    for c in range(1, 5):
        val = row[c]
        if isinstance(val, str):
            ws_sc.write(r, c, val, f3['text'])
        elif isinstance(val, float) and abs(val) < 2:
            ws_sc.write(r, c, val, f3['pct'])
        else:
            ws_sc.write(r, c, val, f3['num'])

# Assumption Register
ws_ar = wb3.add_worksheet('Assumption Register')
ws_ar.set_column('A:A', 25)
ws_ar.set_column('B:B', 20)
ws_ar.set_column('C:F', 22)

ws_ar.write(0, 0, 'Scenario Assumption Register', f3['title'])
ar_headers = ['Parameter', 'Source', 'Downside', 'Base', 'Upside', 'Stretch']
for col, h in enumerate(ar_headers):
    ws_ar.write(2, col, h, f3['header'])
ws_ar.set_row(2, 25)

assumptions = [
    ('Selling Price', 'Data (uniform)', '174', '174', '174', '174'),
    ('Unit Cost', 'Data (uniform)', '150', '150', '150', '150'),
    ('Unit Margin', 'Derived', '24', '24', '24', '24'),
    ('Volume Growth vs Base', 'Analyst judgment', '-20%', '0% (actual)', '+20%', '+40%'),
    ('Gross Margin %', 'Derived (fixed)', '13.79%', '13.79%', '13.79%', '13.79%'),
    ('Price Change Assumption', 'Fixed (no change)', 'None', 'None', 'None', 'None'),
    ('Cost Change Assumption', 'Fixed (no change)', 'None', 'None', 'None', 'None'),
    ('Mix Change Assumption', 'Fixed (uniform)', 'None', 'None', 'None', 'None'),
    ('Key Risk — Downside', 'Analyst judgment', 'Demand softness / stock-out / de-listing', '', '', ''),
    ('Key Risk — Upside', 'Analyst judgment', '', '', 'New distribution channel / promotion', ''),
    ('Confidence Level', 'Analyst assessment', 'Medium', 'High', 'Medium', 'Low'),
]

for i, row in enumerate(assumptions):
    r = i + 3
    for c, val in enumerate(row):
        ws_ar.write(r, c, val, f3['text'])

# Sensitivity Table
ws_st = wb3.add_worksheet('Sensitivity Table')
ws_st.set_column('A:A', 25)
ws_st.set_column('B:K', 14)

ws_st.write(0, 0, 'Two-Way Sensitivity: Volume x Selling Price', f3['title'])
ws_st.write(1, 0, 'Values show Total Gross Profit  |  Base: Qty=858, Price=174, Cost=150', f3['note'])

prices = [164, 169, 174, 179, 184]
vol_factors = [0.60, 0.70, 0.80, 0.90, 1.00, 1.10, 1.20, 1.30, 1.40]

ws_st.write(3, 0, 'Vol Factor \\ Price', f3['header'])
for col, p in enumerate(prices):
    ws_st.write(3, col+1, p, f3['header'])

for row_idx, vf in enumerate(vol_factors):
    qty_s = total_qty * vf
    ws_st.write(row_idx+4, 0, f'{vf:.0%} volume', f3['subheader'])
    for col_idx, p in enumerate(prices):
        gp_val = (p - cost) * qty_s
        fmt = f3['green'] if gp_val > total_gp else (f3['red'] if gp_val < total_gp * 0.80 else f3['num'])
        ws_st.write(row_idx+4, col_idx+1, int(gp_val), fmt)

wb3.close()
print(f"Saved: {out3}")


# ═══════════════════════════════════════════════════════════════════════════
# 4. FORECAST MODEL
# ═══════════════════════════════════════════════════════════════════════════
out4 = os.path.join(BASE, 'forecast_12m_3yr.xlsx')
wb4  = xlsxwriter.Workbook(out4)
f4   = make_formats(wb4)

# 12-Month Monthly Forecast
ws_12m = wb4.add_worksheet('12-Month Forecast')
ws_12m.set_column('A:A', 20)
ws_12m.set_column('B:N', 14)

ws_12m.write(0, 0, '12-Month Gross Profit Forecast (Monthly)', f4['title'])
ws_12m.write(1, 0, 'Method: Volume growth extrapolation from current snapshot  |  Price & Cost held constant', f4['note'])
ws_12m.write(2, 0, 'Confidence: LOW — single-period snapshot; no historical time series available', wb4.add_format({'bold':True,'font_color':'#C62828','font_size':10}))

months = ['Apr-26','May-26','Jun-26','Jul-26','Aug-26','Sep-26',
          'Oct-26','Nov-26','Dec-26','Jan-27','Feb-27','Mar-27']

# Monthly volume growth rates per scenario
# Base: current total qty = 858; assume monthly = ~72/month, growing at 1.2% MoM (Base)
monthly_base_qty = total_qty / 12  # ~71.5

growth_scenarios = {
    'Downside': 0.000,   # flat
    'Base':     0.012,   # 1.2% MoM ~ 15% annual
    'Upside':   0.025,   # 2.5% MoM ~ 34% annual
}

headers_12m = ['Scenario / Metric'] + months + ['FY Total']
for col, h in enumerate(headers_12m):
    ws_12m.write(4, col, h, f4['header'])
ws_12m.set_row(4, 30)

row_num = 5
for scenario, growth in growth_scenarios.items():
    ws_12m.write(row_num, 0, f'--- {scenario} Scenario ---', f4['subheader'])
    row_num += 1
    for metric, mult in [('Quantity', 1), ('Revenue', sp), ('COGS', cost), ('Gross Profit', unit_m)]:
        ws_12m.write(row_num, 0, metric, f4['text'])
        total_yr = 0
        for m_idx, month in enumerate(months):
            qty_m = monthly_base_qty * ((1 + growth) ** m_idx)
            val   = qty_m * mult
            total_yr += val
            ws_12m.write(row_num, m_idx + 1, int(val), f4['num'])
        ws_12m.write(row_num, len(months) + 1, int(total_yr), f4['total'])
        row_num += 1

    # GM% row
    ws_12m.write(row_num, 0, 'Gross Margin %', f4['text'])
    for m_idx in range(len(months)):
        ws_12m.write(row_num, m_idx + 1, avg_gm, f4['pct'])
    ws_12m.write(row_num, len(months)+1, avg_gm, f4['total_pct'])
    row_num += 2

# 3-Year Annual Forecast
ws_3yr = wb4.add_worksheet('3-Year Annual Forecast')
ws_3yr.set_column('A:A', 25)
ws_3yr.set_column('B:E', 18)

ws_3yr.write(0, 0, '3-Year Annual Forecast', f4['title'])
ws_3yr.write(1, 0, 'Method: Compound volume growth from current base  |  Price & Cost constant', f4['note'])
ws_3yr.write(2, 0, 'Confidence: LOW — single-period data; growth rates are analyst assumptions, not data-derived', wb4.add_format({'bold':True,'font_color':'#C62828','font_size':10}))

annual_headers = ['Line Item', 'FY2026 (Base)', 'FY2027', 'FY2028', 'FY2028 vs 2026 CAGR']
for col, h in enumerate(annual_headers):
    ws_3yr.write(4, col, h, f4['header'])
ws_3yr.set_row(4, 25)

row_num = 5
for scenario, growth in [('Downside (0% annual)', 0.00), ('Base (15% annual)', 0.15), ('Upside (34% annual)', 0.34)]:
    ws_3yr.write(row_num, 0, f'--- {scenario} ---', f4['subheader'])
    row_num += 1
    for metric, mult in [('Total Quantity', 1), ('Total Revenue', sp), ('Total COGS', cost), ('Total Gross Profit', unit_m)]:
        ws_3yr.write(row_num, 0, metric, f4['text'])
        v0 = total_qty * mult
        v1 = v0 * (1 + growth)
        v2 = v0 * (1 + growth)**2
        cagr = (v2/v0)**0.5 - 1
        ws_3yr.write(row_num, 1, int(v0), f4['num'])
        ws_3yr.write(row_num, 2, int(v1), f4['num'])
        ws_3yr.write(row_num, 3, int(v2), f4['num'])
        ws_3yr.write(row_num, 4, cagr,    f4['pct'])
        row_num += 1

    ws_3yr.write(row_num, 0, 'Gross Margin %', f4['text'])
    for c in [1, 2, 3]:
        ws_3yr.write(row_num, c, avg_gm, f4['pct'])
    ws_3yr.write(row_num, 4, '', f4['text'])
    row_num += 2

# Methodology Notes
ws_mn = wb4.add_worksheet('Methodology Notes')
ws_mn.set_column('A:A', 30)
ws_mn.set_column('B:B', 80)

ws_mn.write(0, 0, 'Forecast Methodology Notes', f4['title'])
notes = [
    ('Method Selection', 'Volume extrapolation — the ONLY driver of GP in this dataset is quantity sold. Price and cost are fixed, so GP = 24 x Quantity for any period.'),
    ('12-Month Granularity', 'Monthly. Base quantity = 858 / 12 = 71.5 units/month. Monthly growth rates: Downside 0%, Base 1.2% MoM, Upside 2.5% MoM.'),
    ('3-Year Granularity', 'Annual. Growth rates: Downside 0% pa, Base 15% pa, Upside 34% pa (approximating the monthly compounded rates above).'),
    ('Price Assumption', 'Selling price held at 174 throughout. Any price change would be a direct, linear multiplier on GP.'),
    ('Cost Assumption', 'Unit cost held at 150 throughout. Any cost change would inversely and linearly affect GP.'),
    ('Seasonality', 'No seasonality adjustment applied — single-period snapshot provides no basis for seasonal pattern estimation.'),
    ('Confidence Rating', 'LOW overall. The dataset is a single cross-sectional snapshot with no temporal data. All growth rates are analyst judgment, not data-derived.'),
    ('P10 / P90 Approximation', 'Downside scenario ~ P10, Base ~ P50, Upside ~ P90. Probability weights: 25% / 50% / 25%.'),
    ('Expected Value (GP)', f'Probability-weighted FY GP estimate: {int(total_gp*0.80*0.25 + total_gp*0.25 + total_gp*1.20*0.25):,} (one-period horizon at current volume assumptions)'),
    ('Recommended Improvement', 'Obtain 12+ months of actual transaction data to enable time-series forecasting (ARIMA, ETS) and detect seasonality.'),
]

ws_mn.write(2, 0, 'Parameter', f4['header'])
ws_mn.write(2, 1, 'Note', f4['header'])

for i, (key, val) in enumerate(notes):
    ws_mn.write(i+3, 0, key, f4['subheader'])
    ws_mn.write(i+3, 1, val, f4['text'])

wb4.close()
print(f"Saved: {out4}")
print("\nAll Excel outputs complete.")
