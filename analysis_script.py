import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.ticker import FuncFormatter
import warnings, os
warnings.filterwarnings('ignore')

# ── Paths ────────────────────────────────────────────────────────────────
BASE   = r'C:\Users\YOGA SLIM 7I\my-project'
CHARTS = os.path.join(BASE, 'charts')
os.makedirs(CHARTS, exist_ok=True)

# ── Load & enrich data ───────────────────────────────────────────────────
path = os.path.join(BASE, 'New Microsoft Excel Worksheet.xlsx')
df   = pd.read_excel(path)

# Derived columns
df['Revenue']      = df['Selling Price'] * df['Quantity']
df['COGS']         = df['Cost']          * df['Quantity']
df['Gross_Profit'] = df['Revenue'] - df['COGS']
df['Gross_Margin'] = df['Gross_Profit'] / df['Revenue']
df['Unit_Margin']  = df['Selling Price'] - df['Cost']

# Summary stats
total_rev   = df['Revenue'].sum()
total_cogs  = df['COGS'].sum()
total_gp    = df['Gross_Profit'].sum()
total_qty   = df['Quantity'].sum()
avg_gm      = total_gp / total_rev
unit_margin = df['Unit_Margin'].iloc[0]
sp          = df['Selling Price'].iloc[0]
cost        = df['Cost'].iloc[0]

print("=== PORTFOLIO SUMMARY ===")
print(f"Total Revenue     : {total_rev:,.0f}")
print(f"Total COGS        : {total_cogs:,.0f}")
print(f"Total Gross Profit: {total_gp:,.0f}")
print(f"Total Quantity    : {total_qty:,}")
print(f"Gross Margin %    : {avg_gm:.4%}")
print(f"Unit Margin       : {unit_margin}")
print(f"Selling Price     : {sp}")
print(f"Unit Cost         : {cost}")

# Quartile analysis
q_labels = ['Q1 (Low Vol)', 'Q2', 'Q3', 'Q4 (High Vol)']
df['Quartile'] = pd.qcut(df['Quantity'], q=4, labels=q_labels)
quartile_summary = df.groupby('Quartile', observed=True).agg(
    SKUs=('Label','count'),
    Total_Qty=('Quantity','sum'),
    Total_Revenue=('Revenue','sum'),
    Total_GP=('Gross_Profit','sum'),
    Avg_Qty=('Quantity','mean'),
    Min_Qty=('Quantity','min'),
    Max_Qty=('Quantity','max'),
).reset_index()
print("\n=== QUARTILE ANALYSIS ===")
print(quartile_summary.to_string())

# Top / Bottom performers
df_sorted = df.sort_values('Gross_Profit', ascending=False).reset_index(drop=True)
top5    = df_sorted.head(5)[['Label','Quantity','Revenue','COGS','Gross_Profit']]
bottom5 = df_sorted.tail(5)[['Label','Quantity','Revenue','COGS','Gross_Profit']]
print("\n=== TOP 5 PROFIT CONTRIBUTORS ===")
print(top5.to_string(index=False))
print("\n=== BOTTOM 5 PROFIT CONTRIBUTORS ===")
print(bottom5.to_string(index=False))

# Pareto concentration
df_sorted['Cum_GP'] = df_sorted['Gross_Profit'].cumsum()
df_sorted['Cum_GP_Pct'] = df_sorted['Cum_GP'] / total_gp
top5_pct  = df_sorted.head(5)['Gross_Profit'].sum() / total_gp
top10_pct = df_sorted.head(10)['Gross_Profit'].sum() / total_gp
print(f"\nConcentration: Top 5 SKUs = {top5_pct:.1%} of total GP, Top 10 = {top10_pct:.1%}")

# Descriptive stats on quantity
print("\n=== QUANTITY STATS ===")
print(f"Mean   : {df['Quantity'].mean():.1f}")
print(f"Median : {df['Quantity'].median():.1f}")
print(f"Std Dev: {df['Quantity'].std():.1f}")
print(f"Min    : {df['Quantity'].min()}")
print(f"Max    : {df['Quantity'].max()}")
print(f"CV     : {df['Quantity'].std()/df['Quantity'].mean():.2%}")

# ── CHART 1: Revenue by SKU ──────────────────────────────────────────────
fig, ax = plt.subplots(figsize=(14,6))
colors = ['#1565C0' if q in ['Q3','Q4 (High Vol)'] else '#90CAF9'
          for q in df_sorted['Quartile'].astype(str)]
ax.bar(df_sorted['Label'], df_sorted['Revenue'], color=colors, edgecolor='white', linewidth=0.5)
ax.set_title('Revenue by SKU (Sorted by Gross Profit, Descending)', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('SKU Label', fontsize=11)
ax.set_ylabel('Revenue', fontsize=11)
ax.set_xticklabels(df_sorted['Label'], rotation=45, ha='right', fontsize=8)
ax.yaxis.set_major_formatter(FuncFormatter(lambda x,_: f'{x:,.0f}'))
patch_hi = mpatches.Patch(color='#1565C0', label='High-volume (Q3+Q4)')
patch_lo = mpatches.Patch(color='#90CAF9', label='Low-volume (Q1+Q2)')
ax.legend(handles=[patch_hi, patch_lo])
ax.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'revenue_by_sku.png'), dpi=150)
plt.close()
print("Chart 1 saved.")

# ── CHART 2: Gross Profit by SKU ─────────────────────────────────────────
fig, ax = plt.subplots(figsize=(14,6))
ax.bar(df_sorted['Label'], df_sorted['Gross_Profit'], color='#388E3C', edgecolor='white', linewidth=0.5)
ax.set_title('Gross Profit by SKU (Descending)', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('SKU Label', fontsize=11)
ax.set_ylabel('Gross Profit', fontsize=11)
ax.set_xticklabels(df_sorted['Label'], rotation=45, ha='right', fontsize=8)
ax.yaxis.set_major_formatter(FuncFormatter(lambda x,_: f'{x:,.0f}'))
ax.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'gross_profit_by_sku.png'), dpi=150)
plt.close()
print("Chart 2 saved.")

# ── CHART 3: Quantity Distribution ───────────────────────────────────────
fig, ax = plt.subplots(figsize=(10,5))
ax.hist(df['Quantity'], bins=10, color='#F57C00', edgecolor='white', linewidth=0.7)
ax.axvline(df['Quantity'].mean(),   color='red',  linestyle='--', linewidth=1.5, label=f"Mean = {df['Quantity'].mean():.1f}")
ax.axvline(df['Quantity'].median(), color='navy', linestyle='--', linewidth=1.5, label=f"Median = {df['Quantity'].median():.1f}")
ax.set_title('Quantity Distribution Across SKUs', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Units Sold', fontsize=11)
ax.set_ylabel('Number of SKUs', fontsize=11)
ax.legend()
ax.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'quantity_distribution.png'), dpi=150)
plt.close()
print("Chart 3 saved.")

# ── CHART 4: Pareto ───────────────────────────────────────────────────────
fig, ax1 = plt.subplots(figsize=(14,6))
ax2 = ax1.twinx()
ax1.bar(range(len(df_sorted)), df_sorted['Gross_Profit'], color='#5C6BC0', edgecolor='white', label='GP per SKU')
ax2.plot(range(len(df_sorted)), df_sorted['Cum_GP_Pct']*100,
         color='red', linewidth=2, marker='o', markersize=4, label='Cumulative GP %')
ax2.axhline(80, color='orange', linestyle='--', linewidth=1.2, label='80% threshold')
ax1.set_title('Pareto Analysis: Gross Profit Concentration', fontsize=14, fontweight='bold', pad=15)
ax1.set_xlabel('SKU Rank (1 = Highest GP)', fontsize=11)
ax1.set_ylabel('Gross Profit per SKU', fontsize=11)
ax2.set_ylabel('Cumulative GP %', fontsize=11)
ax1.set_xticks(range(len(df_sorted)))
ax1.set_xticklabels([f"#{i+1} {l}" for i,l in enumerate(df_sorted['Label'])], fontsize=7, rotation=45, ha='right')
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1+lines2, labels1+labels2, loc='center right')
ax1.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'pareto_gp_concentration.png'), dpi=150)
plt.close()
print("Chart 4 saved.")

# ── CHART 5: Stacked Revenue = COGS + GP (top 10) ────────────────────────
df_plot = df_sorted.head(10).reset_index(drop=True)
fig, ax = plt.subplots(figsize=(14,6))
x = np.arange(len(df_plot))
w = 0.55
ax.bar(x, df_plot['COGS'],         width=w, label='COGS',         color='#EF5350')
ax.bar(x, df_plot['Gross_Profit'], width=w, label='Gross Profit', color='#66BB6A', bottom=df_plot['COGS'])
ax.set_title('Revenue = COGS + Gross Profit (Top 10 SKUs by GP)', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('SKU Label', fontsize=11)
ax.set_ylabel('Value', fontsize=11)
ax.set_xticks(x)
ax.set_xticklabels(df_plot['Label'], rotation=45, ha='right', fontsize=9)
ax.yaxis.set_major_formatter(FuncFormatter(lambda v,_: f'{v:,.0f}'))
ax.legend()
ax.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'revenue_cogs_gp_stacked.png'), dpi=150)
plt.close()
print("Chart 5 saved.")

# ── CHART 6: Quantity vs Gross Profit scatter ────────────────────────────
fig, ax = plt.subplots(figsize=(10,6))
ax.scatter(df['Quantity'], df['Gross_Profit'], color='#26C6DA', s=80, edgecolors='#00838F', linewidth=0.8, zorder=3)
m, b = np.polyfit(df['Quantity'], df['Gross_Profit'], 1)
xline = np.linspace(df['Quantity'].min(), df['Quantity'].max(), 100)
ax.plot(xline, m*xline+b, color='red', linewidth=1.5, linestyle='--',
        label=f'Trend: GP = {m:.1f} x Qty + {b:.0f}')
for _, row in df.iterrows():
    ax.annotate(row['Label'], (row['Quantity'], row['Gross_Profit']),
                textcoords='offset points', xytext=(4,4), fontsize=6.5, color='#37474F')
ax.set_title('Quantity vs Gross Profit (R2 = 1.00 — Perfect Linear Driver)', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Units Sold (Quantity)', fontsize=11)
ax.set_ylabel('Gross Profit', fontsize=11)
ax.legend()
ax.grid(alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'quantity_vs_profit_scatter.png'), dpi=150)
plt.close()
print("Chart 6 saved.")

# ── CHART 7: Scenario Analysis ───────────────────────────────────────────
scenarios = {
    'Downside\n(-20% Vol)': 0.80,
    'Base\n(Current)':      1.00,
    'Upside\n(+20% Vol)':   1.20,
    'Stretch\n(+40% Vol)':  1.40,
}
scenario_names = list(scenarios.keys())
scenario_qty   = [total_qty * f for f in scenarios.values()]
scenario_rev   = [total_rev * f for f in scenarios.values()]
scenario_gp    = [total_gp  * f for f in scenarios.values()]
scenario_gm    = [avg_gm] * 4

x  = np.arange(len(scenario_names))
w  = 0.3
fig, ax1 = plt.subplots(figsize=(12,6))
ax2 = ax1.twinx()
bars_rev = ax1.bar(x - w/2, scenario_rev, width=w, label='Revenue',      color='#42A5F5', alpha=0.85)
bars_gp  = ax1.bar(x + w/2, scenario_gp,  width=w, label='Gross Profit', color='#66BB6A', alpha=0.85)
ax2.plot(x, [g*100 for g in scenario_gm], color='red', linewidth=2, marker='D',
         markersize=7, label='Gross Margin % (constant)', zorder=5)
ax1.set_title('Scenario Analysis: Volume Sensitivity', fontsize=14, fontweight='bold', pad=15)
ax1.set_xlabel('Scenario', fontsize=11)
ax1.set_ylabel('Value', fontsize=11)
ax2.set_ylabel('Gross Margin %', fontsize=11)
ax2.set_ylim(0, 30)
ax1.set_xticks(x)
ax1.set_xticklabels(scenario_names, fontsize=10)
ax1.yaxis.set_major_formatter(FuncFormatter(lambda v,_: f'{v:,.0f}'))
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1+lines2, labels1+labels2)
ax1.grid(axis='y', alpha=0.3)
for bar in bars_rev:
    ax1.text(bar.get_x()+bar.get_width()/2., bar.get_height()+200,
             f'{bar.get_height():,.0f}', ha='center', va='bottom', fontsize=8, rotation=0)
for bar in bars_gp:
    ax1.text(bar.get_x()+bar.get_width()/2., bar.get_height()+200,
             f'{bar.get_height():,.0f}', ha='center', va='bottom', fontsize=8, rotation=0)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'scenario_analysis.png'), dpi=150)
plt.close()
print("Chart 7 saved.")

# ── CHART 8: Forecast — GP under volume growth assumptions ───────────────
periods  = ['Current', 'M+3', 'M+6', 'M+9', 'M+12']
growth_r = 0.05  # 5% volume growth per quarter assumed
base_gp  = total_gp
forecast_base = [base_gp * (1+growth_r)**i for i in range(5)]
forecast_up   = [base_gp * (1+0.10)**i      for i in range(5)]
forecast_dn   = [base_gp * (1+0.01)**i      for i in range(5)]

fig, ax = plt.subplots(figsize=(10,6))
ax.plot(periods, forecast_base, marker='o', linewidth=2, color='#1565C0', label='Base (+5% vol/qtr)')
ax.plot(periods, forecast_up,   marker='s', linewidth=2, color='#388E3C', linestyle='--', label='Upside (+10% vol/qtr)')
ax.plot(periods, forecast_dn,   marker='^', linewidth=2, color='#C62828', linestyle='--', label='Downside (+1% vol/qtr)')
ax.fill_between(periods, forecast_dn, forecast_up, alpha=0.12, color='blue', label='Confidence Band')
ax.set_title('12-Month Gross Profit Forecast (Volume Growth Scenarios)', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Period', fontsize=11)
ax.set_ylabel('Gross Profit', fontsize=11)
ax.yaxis.set_major_formatter(FuncFormatter(lambda v,_: f'{v:,.0f}'))
ax.legend()
ax.grid(alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, 'forecast_12m.png'), dpi=150)
plt.close()
print("Chart 8 saved.")

print("\nAll charts saved to:", CHARTS)

# ── Print scenario table ──────────────────────────────────────────────────
print("\n=== SCENARIO TABLE ===")
print(f"{'Scenario':<25} {'Volume Factor':>14} {'Total Qty':>12} {'Revenue':>12} {'Gross Profit':>14} {'GM%':>8}")
print("-"*87)
for name, factor in [('Downside (-20%)', 0.80), ('Base (Current)', 1.00),
                     ('Upside (+20%)', 1.20), ('Stretch (+40%)', 1.40)]:
    print(f"{name:<25} {factor:>14.0%} {int(total_qty*factor):>12,} {int(total_rev*factor):>12,} {int(total_gp*factor):>14,} {avg_gm:>8.2%}")
