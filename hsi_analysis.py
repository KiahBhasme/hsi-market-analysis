"""
HSI Market Analysis — 2024
Author: Kiah Bhasme | HKUST Year 2 | BBA Marketing
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.patches as mpatches
from datetime import datetime
import os
import yfinance as yf

plt.rcParams.update({
    'font.family': 'DejaVu Sans',
    'axes.spines.top': False,
    'axes.spines.right': False,
    'axes.grid': True,
    'grid.alpha': 0.3,
    'grid.linestyle': '--',
    'figure.facecolor': 'white',
    'axes.facecolor': '#FAFAFA',
})

OUTPUT_DIR = "outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

print("=" * 60)
print("  HSI MARKET ANALYSIS 2024")
print("  Author: Kiah Bhasme | HKUST BBA Year 2")
print("=" * 60)

print("\nDownloading live data from Yahoo Finance...")
hsi_raw   = yf.download("^HSI",  start="2024-01-01", end="2024-12-31", auto_adjust=True)
sp500_raw = yf.download("^GSPC", start="2024-01-01", end="2024-12-31", auto_adjust=True)

hsi_close   = hsi_raw['Close'].squeeze().dropna()
sp500_close = sp500_raw['Close'].squeeze().dropna()

# Align both to same trading days
common_dates = hsi_close.index.intersection(sp500_close.index)
hsi_close   = hsi_close.loc[common_dates]
sp500_close = sp500_close.loc[common_dates]

print(f"\nHSI records:     {len(hsi_close)} trading days")
print(f"S&P 500 records: {len(sp500_close)} trading days")
print(f"\nHSI    — Start: {hsi_close.iloc[0]:,.0f}  |  End: {hsi_close.iloc[-1]:,.0f}")
print(f"S&P500 — Start: {sp500_close.iloc[0]:,.0f}  |  End: {sp500_close.iloc[-1]:,.0f}")

# Save cleaned data
df = pd.DataFrame({
    "Date":            common_dates,
    "HSI_Close":       hsi_close.values.round(2),
    "SP500_Close":     sp500_close.values.round(2),
})
df["HSI_Daily_Return_%"]   = (df["HSI_Close"].pct_change() * 100).round(4)
df["SP500_Daily_Return_%"] = (df["SP500_Close"].pct_change() * 100).round(4)
df.to_excel(f"{OUTPUT_DIR}/hsi_sp500_data_cleaned.xlsx", index=False)
print(f"\nCleaned dataset saved → {OUTPUT_DIR}/hsi_sp500_data_cleaned.xlsx")

# Normalise
hsi_norm   = (hsi_close / hsi_close.iloc[0]) * 100
sp500_norm = (sp500_close / sp500_close.iloc[0]) * 100

divergence   = sp500_norm.iloc[-1] - hsi_norm.iloc[-1]
hsi_return   = hsi_norm.iloc[-1] - 100
sp500_return = sp500_norm.iloc[-1] - 100

print(f"\nNORMALISED PERFORMANCE (Base = 100 at Jan 2 2024)")
print(f"  HSI year-end:    {hsi_norm.iloc[-1]:.1f}  ({hsi_return:+.1f}%)")
print(f"  S&P 500 year-end:{sp500_norm.iloc[-1]:.1f}  ({sp500_return:+.1f}%)")
print(f"  Divergence:      {divergence:.1f} percentage points in favour of S&P 500")

# ── CHART 1: Normalised Comparison ──────────────────────────────────────────
print("\nBuilding Chart 1: Normalised comparison...")
fig, ax = plt.subplots(figsize=(14, 7))
ax.plot(hsi_norm.index,   hsi_norm.values,   color='#C41E3A', linewidth=2.5, label='Hang Seng Index (HSI)')
ax.plot(sp500_norm.index, sp500_norm.values, color='#1A1A8C', linewidth=2.5, label='S&P 500')
ax.axhline(y=100, color='gray', linestyle='--', linewidth=1, alpha=0.6)
ax.fill_between(hsi_norm.index, hsi_norm.values, sp500_norm.values, alpha=0.08, color='purple', label='Performance gap')
ax.annotate(f"HSI: {hsi_norm.iloc[-1]:.1f}", xy=(hsi_norm.index[-1], hsi_norm.iloc[-1]),
            xytext=(10, 0), textcoords='offset points', fontsize=10, color='#C41E3A', fontweight='bold', va='center')
ax.annotate(f"S&P: {sp500_norm.iloc[-1]:.1f}", xy=(sp500_norm.index[-1], sp500_norm.iloc[-1]),
            xytext=(10, 0), textcoords='offset points', fontsize=10, color='#1A1A8C', fontweight='bold', va='center')
ax.set_title('Hang Seng Index vs S&P 500 — Normalised Performance 2024\n(Both indexed to 100 at 2 January 2024)',
             fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Date', fontsize=12)
ax.set_ylabel('Normalised Value (Base = 100)', fontsize=12)
ax.legend(fontsize=11, loc='upper left')
ax.xaxis.set_major_formatter(mdates.DateFormatter('%b %Y'))
ax.xaxis.set_major_locator(mdates.MonthLocator())
plt.xticks(rotation=45, ha='right')
plt.tight_layout()
plt.savefig(f"{OUTPUT_DIR}/chart1_hsi_vs_sp500.png", dpi=150, bbox_inches='tight')
plt.close()
print(f"  Saved → {OUTPUT_DIR}/chart1_hsi_vs_sp500.png")

# ── CHART 2: Three Trend Phases ──────────────────────────────────────────────
print("Building Chart 2: Three trend phases...")
fig, ax = plt.subplots(figsize=(14, 7))
ax.axvspan(datetime(2024, 1,  2), datetime(2024, 4, 30), alpha=0.10, color='#C41E3A', label='Phase 1: Decline (Jan–Apr)')
ax.axvspan(datetime(2024, 5,  1), datetime(2024, 8, 31), alpha=0.10, color='#E8A020', label='Phase 2: Partial Recovery (May–Aug)')
ax.axvspan(datetime(2024, 9,  1), datetime(2024, 12, 31), alpha=0.10, color='#1A7A3A', label='Phase 3: Stimulus Rally (Sep–Dec)')
ax.plot(hsi_norm.index, hsi_norm.values, color='#C41E3A', linewidth=2.5, zorder=3, label='HSI Normalised')
ax.axhline(y=100, color='gray', linestyle='--', linewidth=1, alpha=0.5)

phase_annotations = [
    (datetime(2024, 2, 20), "Phase 1\nEvergrande liquidation\nFed higher-for-longer", '#C41E3A'),
    (datetime(2024, 6, 15), "Phase 2\nPBOC RRR cut\nChina stimulus", '#B87A10'),
    (datetime(2024, 10, 10), "Phase 3\nChina mega-stimulus\nSep 2024 package", '#1A7A3A'),
]
y_mid = hsi_norm.mean()
for (x, label, color) in phase_annotations:
    ax.annotate(label, xy=(x, y_mid),
                fontsize=8.5, ha='center', color=color,
                bbox=dict(boxstyle='round,pad=0.4', facecolor='white', edgecolor=color, alpha=0.85, linewidth=1.2))

ax.set_title('Hang Seng Index 2024 — Three Macro-Driven Trend Phases', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Date', fontsize=12)
ax.set_ylabel('Normalised Value (Base = 100)', fontsize=12)
ax.legend(fontsize=10, loc='upper left')
ax.xaxis.set_major_formatter(mdates.DateFormatter('%b %Y'))
ax.xaxis.set_major_locator(mdates.MonthLocator())
plt.xticks(rotation=45, ha='right')
plt.tight_layout()
plt.savefig(f"{OUTPUT_DIR}/chart2_hsi_trend_phases.png", dpi=150, bbox_inches='tight')
plt.close()
print(f"  Saved → {OUTPUT_DIR}/chart2_hsi_trend_phases.png")

# ── CHART 3: Monthly Returns ──────────────────────────────────────────────────
print("Building Chart 3: Monthly returns...")
hsi_monthly   = hsi_close.resample('ME').last().pct_change().dropna() * 100
sp500_monthly = sp500_close.resample('ME').last().pct_change().dropna() * 100
months = [d.strftime('%b') for d in hsi_monthly.index]
x = np.arange(len(months))
width = 0.38
fig, ax = plt.subplots(figsize=(14, 6))
bars1 = ax.bar(x - width/2, hsi_monthly.values,   width, label='HSI',
               color=['#C41E3A' if v >= 0 else '#FF8080' for v in hsi_monthly.values], edgecolor='white', linewidth=0.5)
bars2 = ax.bar(x + width/2, sp500_monthly.values, width, label='S&P 500',
               color=['#1A1A8C' if v >= 0 else '#8080CC' for v in sp500_monthly.values], edgecolor='white', linewidth=0.5)
ax.axhline(y=0, color='black', linewidth=0.8)
ax.set_title('HSI vs S&P 500 — Monthly Returns 2024 (%)', fontsize=14, fontweight='bold', pad=15)
ax.set_xlabel('Month', fontsize=12)
ax.set_ylabel('Monthly Return (%)', fontsize=12)
ax.set_xticks(x)
ax.set_xticklabels(months)
ax.legend(fontsize=11)
for bar in bars1:
    h = bar.get_height()
    ax.text(bar.get_x() + bar.get_width()/2, h + (0.2 if h >= 0 else -0.5),
            f'{h:.1f}%', ha='center', va='bottom' if h >= 0 else 'top', fontsize=7.5, color='#C41E3A')
for bar in bars2:
    h = bar.get_height()
    ax.text(bar.get_x() + bar.get_width()/2, h + (0.2 if h >= 0 else -0.5),
            f'{h:.1f}%', ha='center', va='bottom' if h >= 0 else 'top', fontsize=7.5, color='#1A1A8C')
plt.tight_layout()
plt.savefig(f"{OUTPUT_DIR}/chart3_monthly_returns.png", dpi=150, bbox_inches='tight')
plt.close()
print(f"  Saved → {OUTPUT_DIR}/chart3_monthly_returns.png")

# ── SUMMARY ───────────────────────────────────────────────────────────────────
hsi_vol      = (hsi_close.pct_change().std() * np.sqrt(252) * 100)
sp500_vol    = (sp500_close.pct_change().std() * np.sqrt(252) * 100)
hsi_max_dd   = ((hsi_close / hsi_close.cummax()) - 1).min() * 100
sp500_max_dd = ((sp500_close / sp500_close.cummax()) - 1).min() * 100

print("\n" + "=" * 60)
print("  SUMMARY STATISTICS")
print("=" * 60)
print(f"  {'Metric':<30} {'HSI':>10} {'S&P 500':>10}")
print(f"  {'-'*50}")
print(f"  {'Full Year Return':<30} {hsi_return:>+9.1f}% {sp500_return:>+9.1f}%")
print(f"  {'Annualised Volatility':<30} {hsi_vol:>9.1f}% {sp500_vol:>9.1f}%")
print(f"  {'Max Drawdown':<30} {hsi_max_dd:>9.1f}% {sp500_max_dd:>9.1f}%")
print(f"  {'Performance Divergence':<30} {divergence:>9.1f} pts (S&P outperformed)")
print("=" * 60)
print("\nAll charts and data saved to /outputs folder.")
print("Project complete. Ready for GitHub upload.")
