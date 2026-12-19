import sys
import numpy as np, pandas as pd, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as md
entrada, saida = sys.argv[1], sys.argv[2]
d = pd.read_excel(entrada, sheet_name="DADOS_TRATADOS")[["Data","Volume_hm3","Volume_pct"]].dropna()
d["Data"] = pd.to_datetime(d["Data"]); d = d.sort_values("Data").reset_index(drop=True)
REF = 29.83
gap = d["Data"].diff().dt.days.fillna(1) > 7          # lacunas longas: linha interrompida, sem interpolar
seg = gap.cumsum()
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False, "axes.grid": True, "grid.alpha": .25})
fig, ax = plt.subplots(2, 1, figsize=(10, 8.2), dpi=200)
def serie(a, df):
    for _, g in df.groupby(seg.loc[df.index]):
        a.plot(g["Data"], g["Volume_hm3"], color="#0072B2", lw=1.4)
    a.axhline(REF, color="#555", ls="--", lw=.9)
    a.set_ylabel("Volume útil (hm³)")
serie(ax[0], d)
ax[0].text(pd.Timestamp("2022-01-01"), REF+.6, "Capacidade útil de referência: 29,83 hm³", fontsize=8.5, color="#444")
acima = d[d["Volume_hm3"] > REF]
ax[0].scatter(acima["Data"], acima["Volume_hm3"], s=8, color="#D55E00", zorder=3, label="Acima da referência (sinalizado, não corrigido)")
def marca(data, txt, dx, y):
    k = d.index[d.Data == pd.Timestamp(data)][0]
    ax[0].scatter([d.Data[k]], [d.Volume_hm3[k]], s=18, color="#D55E00", zorder=4)
    ax[0].annotate(txt, (d.Data[k], d.Volume_hm3[k]), xytext=(d.Data[k] + pd.Timedelta(days=dx), y), fontsize=8.5, arrowprops=dict(arrowstyle="-", color="#555"))
marca("2019-06-05", "05/06/2019: 8,41 hm³", 60, 2.0)
marca("2022-04-28", "28/04/2022: 9,18 hm³", -60, 3)
marca("2026-12-06", "06/12/2026: 4,89 hm³ (mínimo da série)", -330, 1.5)
ax[0].set_ylim(0, 37); ax[0].legend(loc="upper left", bbox_to_anchor=(0.0, 1.0), fontsize=8.5, frameon=False)
ax[0].xaxis.set_major_locator(md.YearLocator()); ax[0].xaxis.set_major_formatter(md.DateFormatter("%Y"))
ax[0].set_title("(a) Série diária, 2019 a 2026 (lacunas superiores a 7 dias não são ligadas)", loc="left", fontsize=10)
r = d[d.Data >= "2025-01-01"]
serie(ax[1], r); ax[1].axhline(REF, color="none")
dec = pd.Timestamp("2026-11-01"); v = d.loc[d.Data == dec, "Volume_hm3"].iloc[0]
ax[1].scatter([dec], [v], color="#D55E00", zorder=3)
ax[1].annotate("1º/11/2026 (Decreto nº 1.599):\n7,24 hm³ (24,3%)", (dec, v), xytext=(pd.Timestamp("2026-04-20"), 21), fontsize=8.5, arrowprops=dict(arrowstyle="-", color="#555"))
ax[1].set_ylim(0, 30); ax[1].xaxis.set_major_locator(md.MonthLocator(interval=3)); ax[1].xaxis.set_major_formatter(md.DateFormatter("%m/%Y"))
ax[1].set_title("(b) Detalhe, janeiro de 2025 a dezembro de 2026", loc="left", fontsize=10); ax[1].set_xlabel("Data")
fig.tight_layout(); fig.savefig(saida, dpi=200)
