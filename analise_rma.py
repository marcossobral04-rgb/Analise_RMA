#!/usr/bin/env python3
"""Auditoria do SNIS na Região Metropolitana de Aracaju, validação de modelos e figuras.

Uso:
    python analise_rma.py --entrada Diagnostico_Preliminar_SNIS_RMA_1995_2022.xlsx --saida saida/

Gera em --saida:
    Fig1_producao_consumo.png, Fig2_per_capita.png, Fig3_perdas.png, Fig4_validacao.png
    Auditoria_SNIS_RMA.xlsx  (série regional com fórmulas, IN049, auditoria, validação)

Convenções: AG006, AG010, AG018, AG019 e AG024 em 1.000 m3/ano (glossário SNIS);
m3/dia = valor x 1.000 / 365. Nenhum valor ausente é imputado.
"""
import argparse
import os

import matplotlib
import numpy as np
import pandas as pd

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

INI, FIM = 2007, 2022
MUNS = ["Aracaju", "Barra dos Coqueiros", "Nossa Senhora do Socorro", "São Cristóvão"]
COR = {"Aracaju": "#0072B2", "Barra dos Coqueiros": "#E69F00",
       "Nossa Senhora do Socorro": "#009E73", "São Cristóvão": "#D55E00"}
MODELOS = ["Linear", "Exponencial", "Último valor", "Média 3 anos", "Média do treino", "Deriva"]

plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.grid": True, "grid.alpha": 0.25, "figure.dpi": 100})


# ------------------------------------------------------------------ dados
def carregar(caminho):
    d = pd.read_excel(caminho, sheet_name="Base municipal tratada")
    d.columns = [c.split(" - ")[0].strip() for c in d.columns]
    d = d.rename(columns={"Ano de Referência": "ano", "Município": "mun"})
    d["mun"] = d["mun"].str.replace(r"\s*\(.*", "", regex=True).str.strip()
    d = d.sort_values(["mun", "ano"]).reset_index(drop=True)
    d["AG001_ant"] = d.groupby("mun").AG001.shift(1)
    return d


def serie_regional(d):
    x = d[d.ano.between(INI, FIM)]
    cont = x.groupby("ano").AG010.count()
    assert (cont == len(MUNS)).all(), "há município sem AG010 em algum ano"
    g = x.groupby("ano").agg(AG001=("AG001", "sum"), AG001_ant=("AG001_ant", "sum"),
                             AG006=("AG006", "sum"), AG010=("AG010", "sum"))
    g["prod_d"] = g.AG006 * 1000 / 365
    g["cons_d"] = g.AG010 * 1000 / 365
    g["pc_simples"] = g.AG010 * 1e6 / 365 / g.AG001
    g["pc_oficial"] = g.AG010 * 1e6 / 365 / ((g.AG001 + g.AG001_ant) / 2)
    g["perda_agr"] = (g.AG006 - g.AG010) / g.AG006 * 100
    s = x[x.mun != "São Cristóvão"].groupby("ano")[["AG010", "AG001"]].sum()
    g["pc_sem_sc"] = s.AG010 * 1e6 / 365 / s.AG001
    return g


# ------------------------------------------------------------------ auditoria
def auditoria(d):
    x = d[d.ano.between(INI, FIM)].copy()
    ev = []

    def add(mun, ano, var, achado, ant=None, val=None, var_pct=None, trat=""):
        ev.append(dict(Município=mun, Ano=ano, Variável=var, Achado=achado,
                       **{"Valor anterior": ant, "Valor": val, "Variação (%)": var_pct,
                          "Tratamento sugerido": trat}))

    for v in ["AG018", "AG019"]:
        n, n0 = int(x[v].notna().sum()), int((x[v] == 0).sum())
        add("Todos", f"{INI}-{FIM}", v, f"{n0} de {n} observações são zero; nenhum valor positivo",
            trat="Transferências não declaradas: dupla contagem de AG006/AG010 não quantificável. "
                 "Declarar limitação e solicitar dados por sistema produtor à DESO")
    for m, g in x.groupby("mun"):
        zeros = g[(g.AG024 == 0) | (g.AG024 / g.AG006 < 0.01)].ano.tolist()
        nan = g[g.AG024.isna()].ano.tolist()
        pos = g[g.AG024 / g.AG006 >= 0.01].ano.tolist()
        add(m, f"{INI}-{FIM}", "AG024",
            f"AG024 ausente em {nan or 'nenhum ano'}; zero ou residual (<1% de AG006) em {len(zeros)} anos; "
            f"primeiro ano com AG024 >= 1% de AG006: {pos[0] if pos else 'nenhum'}",
            trat="Não tratar ausência como zero; IN049 anterior ao primeiro ano com AG024 não é comparável ao posterior")
    for m, g in x.groupby("mun"):
        g = g.set_index("ano")
        for a in range(INI + 1, FIM + 1):
            rep = [v for v in ["AG001", "AG006", "AG008", "AG010", "AG011"]
                   if pd.notna(g.loc[a, v]) and g.loc[a, v] != 0 and g.loc[a, v] == g.loc[a - 1, v]]
            if rep:
                add(m, a, ", ".join(rep), "Valor idêntico ao do ano anterior (possível repetição de declaração)",
                    trat="Sinalizar; testar a sensibilidade excluindo o ano")
    for m, g in x.groupby("mun"):
        g = g.set_index("ano")
        for v in ["AG001", "AG006", "AG010"]:
            for a in range(INI + 1, FIM + 1):
                p, q = g.loc[a - 1, v], g.loc[a, v]
                if pd.notna(p) and pd.notna(q) and p > 0 and abs(q / p - 1) > 0.25:
                    add(m, a, v, "Variação anual absoluta acima de 25%", p, q, round((q / p - 1) * 100, 1),
                        "Sinalizar; confirmar com a série do prestador e testar a sensibilidade")
    reg = x.groupby("ano")[["AG001", "AG006", "AG010"]].sum()
    for v, lim in (("AG001", 0.05), ("AG006", 0.20), ("AG010", 0.15)):
        for a in range(INI + 1, FIM + 1):
            p, q = reg.loc[a - 1, v], reg.loc[a, v]
            if abs(q / p - 1) > lim:
                add("Regional (soma)", a, v, f"Variação anual agregada acima de {lim:.0%}", p, q,
                    round((q / p - 1) * 100, 1), "Sinalizar; identificar o município responsável antes de interpretar")
    r = x.set_index(["mun", "ano"])
    pa, pc = r.AG006 + r.AG018.fillna(0), r.AG010
    calc = (pa - pc - r.AG024.fillna(0)) / (pa - r.AG024.fillna(0)) * 100
    dif = (calc - r.IN049_AE).abs().max()
    add("Todos", f"{INI}-{FIM}", "IN049_AE", f"Diferença máxima entre IN049 reportado e fórmula SNIS: {dif:.2f} p.p.",
        trat="Fórmula reproduzida; usar a recomputação")
    med = (x.AG001 + x.AG001_ant) / 2
    dif2 = ((x.AG010 * 1e6 / 365 / med) / x.IN022_AE - 1).abs().max() * 100
    add("Todos", f"{INI}-{FIM}", "IN022_AE",
        f"IN022 = AG010 / média(AG001 do ano e do anterior); desvio máximo {dif2:.2f}%",
        trat="Usar esta definição no per capita regional")
    deso = x.Prestadores.str.contains("DESO", na=False).mean() * 100
    add("Todos", f"{INI}-{FIM}", "Prestadores", f"DESO consta como prestadora em {deso:.0f}% dos registros",
        trat="AG006 municipal pode ser alocação administrativa de sistema integrado; confirmar com a DESO")
    return pd.DataFrame(ev)


# ------------------------------------------------------------------ validação
def prever(m, t, y, alvo):
    t, y, alvo = (np.asarray(v, float) for v in (t, y, alvo))
    if m == "Linear":
        b, a = np.polyfit(t, y, 1)
        return a + b * alvo
    if m == "Exponencial":
        b, a = np.polyfit(t, np.log(y), 1)
        return np.exp(a + b * alvo)
    if m == "Último valor":
        return np.full_like(alvo, y[-1])
    if m == "Média 3 anos":
        return np.full_like(alvo, y[-3:].mean())
    if m == "Média do treino":
        return np.full_like(alvo, y.mean())
    if m == "Deriva":
        return y[-1] + (y[-1] - y[0]) / (len(y) - 1) * (alvo - t[-1])
    raise ValueError(m)


def metricas(obs, prev):
    e = np.asarray(obs) - np.asarray(prev)
    return dict(MAE=np.mean(np.abs(e)), RMSE=np.sqrt(np.mean(e ** 2)), MAPE=np.mean(np.abs(e / np.asarray(obs))) * 100)


def validar(cons):
    tr, te = cons.loc[INI:2018], cons.loc[2019:FIM]
    fixo = pd.DataFrame([{"Modelo": m, **metricas(te.values, prever(m, tr.index, tr.values, te.index))}
                         for m in MODELOS]).sort_values("MAPE")
    linhas = []
    for T in range(2012, FIM):
        tr = cons.loc[INI:T]
        for h in (1, 2, 3):
            if T + h > FIM:
                continue
            for m in MODELOS:
                p = prever(m, tr.index, tr.values, [T + h])[0]
                o = cons.loc[T + h]
                linhas.append(dict(Modelo=m, Origem=T, h=h, Alvo=T + h, obs=o, prev=p,
                                   ape=abs(o - p) / o * 100))
    r = pd.DataFrame(linhas)
    r["Regime do alvo"] = np.where(r.Alvo <= 2018, "alvo até 2018", "alvo 2019-2022")
    por_h = r.pivot_table(index="Modelo", columns="h", values="ape", aggfunc="mean")
    por_h.columns = [f"MAPE h={c} (%)" for c in por_h.columns]
    por_reg = r.pivot_table(index="Modelo", columns="Regime do alvo", values="ape", aggfunc="mean")
    por_reg.columns = [f"MAPE {c} (%)" for c in por_reg.columns]
    tab = pd.concat([por_h, por_reg], axis=1)
    tab["MAPE geral (%)"] = r.groupby("Modelo").ape.mean()
    return fixo, tab.sort_values("MAPE geral (%)").reset_index(), r


# ------------------------------------------------------------------ figuras
def marcar_regimes(ax, texto=True):
    ax.axvspan(2018.5, FIM + 0.4, color="#999999", alpha=0.12, lw=0)
    for a in (2013, 2015):
        ax.axvline(a, color="#555555", ls=":", lw=1)
    if texto:
        ymax = ax.get_ylim()[1]
        ax.text(2013, ymax, " 2013", va="top", fontsize=8, color="#555555")
        ax.text(2015, ymax, " 2015", va="top", fontsize=8, color="#555555")
        ax.text(2018.6, ymax, " 2019+: AG024 declarado", va="top", fontsize=8, color="#555555")


def fig1(g, saida):
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.plot(g.index, g.prod_d / 1e3, "o-", color="#0072B2", label="Produção declarada (AG006)")
    ax.plot(g.index, g.cons_d / 1e3, "s-", color="#D55E00", label="Consumo declarado (AG010)")
    ax.set_ylim(0, 340)
    marcar_regimes(ax)
    ax.set_xlabel("Ano")
    ax.set_ylabel("Mil m³/dia (soma dos quatro municípios)")
    ax.set_title("Figura 1. Produção e consumo declarados ao SNIS, RMA, 2007 a 2022")
    ax.legend(loc="lower right", frameon=False)
    ax.set_xticks(range(INI, FIM + 1, 1))
    ax.tick_params(axis="x", labelrotation=45)
    fig.text(0.01, 0.01, "Fonte: SNIS, base municipal. Soma de declarações, sem balanço reconciliado.",
             fontsize=8, color="#555555")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(os.path.join(saida, "Fig1_producao_consumo.png"), dpi=200)
    plt.close(fig)


def fig2(g, saida):
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.plot(g.index, g.pc_simples, "o--", color="#56B4E9", label="AG010 / AG001 do ano")
    ax.plot(g.index, g.pc_oficial, "s-", color="#0072B2", lw=2, label="Definição do IN022 (população média do ano e do anterior)")
    ax.plot(g.index, g.pc_sem_sc, "^:", color="#555555", label="Definição simples, sem São Cristóvão")
    ax.set_ylim(100, 175)
    marcar_regimes(ax)
    ax.set_xlabel("Ano")
    ax.set_ylabel("L/hab.dia")
    ax.set_title("Figura 2. Consumo per capita regional, 2007 a 2022")
    ax.legend(loc="lower left", frameon=False, fontsize=9)
    ax.set_xticks(range(INI, FIM + 1, 1))
    ax.tick_params(axis="x", labelrotation=45)
    fig.text(0.01, 0.01, "Fonte: SNIS. Razão entre somas, ponderada pela população atendida (AG001).",
             fontsize=8, color="#555555")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(os.path.join(saida, "Fig2_per_capita.png"), dpi=200)
    plt.close(fig)


def fig3(d, g, saida):
    fig, ax = plt.subplots(figsize=(9, 5))
    x = d[d.ano.between(INI, FIM)]
    for m in MUNS:
        s = x[x.mun == m].set_index("ano").IN049_AE
        ax.plot(s.index, s.values, "o-", ms=3.5, color=COR[m], label=m)
    ax.plot(g.index, g.perda_agr, "--", color="black", lw=2, label="Regional: (ΣAG006 − ΣAG010) / ΣAG006")
    ax.set_ylim(0, 85)
    marcar_regimes(ax)
    ax.set_xlabel("Ano")
    ax.set_ylabel("Índice de perdas na distribuição (%)")
    ax.set_title("Figura 3. IN049 por município e razão regional agregada")
    ax.legend(loc="lower left", frameon=False, fontsize=8, ncol=2)
    ax.set_xticks(range(INI, FIM + 1, 1))
    ax.tick_params(axis="x", labelrotation=45)
    fig.text(0.01, 0.01, "Fonte: SNIS. A curva regional ignora AG018 e AG024; índices não são perdas físicas.",
             fontsize=8, color="#555555")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(os.path.join(saida, "Fig3_perdas.png"), dpi=200)
    plt.close(fig)


def fig4(cons, tab, saida):
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(12, 5), gridspec_kw={"width_ratios": [1.15, 1]})
    tr = cons.loc[INI:2018]
    a1.plot(cons.index, cons.values / 1e3, "ko-", ms=4, label="Observado (AG010)")
    cores = {"Linear": "#0072B2", "Exponencial": "#CC79A7", "Último valor": "#009E73", "Média 3 anos": "#E69F00"}
    alvo = np.arange(2018, FIM + 1)
    for m, c in cores.items():
        a1.plot(alvo, prever(m, tr.index, tr.values, alvo) / 1e3, "--", color=c, lw=1.8, label=m)
    a1.axvline(2018.5, color="#555555", ls=":")
    a1.text(2018.6, 148, "teste", fontsize=8, color="#555555")
    a1.set_ylim(95, 155)
    a1.set_xlabel("Ano")
    a1.set_ylabel("Mil m³/dia")
    a1.set_title("(a) Ajuste em 2007-2018 e previsão de 2019-2022")
    a1.legend(frameon=False, fontsize=8, loc="upper left")
    a1.set_xticks(range(INI, FIM + 1, 2))
    t = tab.set_index("Modelo")
    col = ["MAPE alvo até 2018 (%)", "MAPE alvo 2019-2022 (%)"]
    ordem = t.sort_values("MAPE geral (%)").index.tolist()
    w, xs = 0.38, np.arange(len(ordem))
    a2.bar(xs - w / 2, t.loc[ordem, col[0]], w, color="#56B4E9", label="alvo até 2018")
    a2.bar(xs + w / 2, t.loc[ordem, col[1]], w, color="#D55E00", label="alvo 2019-2022")
    a2.set_xticks(xs)
    a2.set_xticklabels(ordem, rotation=30, ha="right")
    a2.set_ylabel("MAPE médio (%)")
    a2.set_title("(b) Origem deslizante, horizontes de 1 a 3 anos")
    a2.legend(frameon=False, fontsize=8)
    fig.suptitle("Figura 4. Validação temporal do consumo regional", y=0.98)
    fig.text(0.01, 0.01, "Fonte: SNIS; cálculo próprio. Origens 2012 a 2021, treino expandido desde 2007.",
             fontsize=8, color="#555555")
    fig.tight_layout(rect=(0, 0.03, 1, 0.95))
    fig.savefig(os.path.join(saida, "Fig4_validacao.png"), dpi=200)
    plt.close(fig)


# ------------------------------------------------------------------ planilha
F = "Arial"


def cab(ws, linha, titulos):
    for j, t in enumerate(titulos, 1):
        c = ws.cell(row=linha, column=j, value=t)
        c.font = Font(name=F, bold=True, size=10)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
        c.alignment = Alignment(wrap_text=True, vertical="center")


def larguras(ws, ls):
    for j, w in enumerate(ls, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def planilha(g, d, aud, fixo, tab, saida):
    wb = Workbook()
    ws = wb.active
    ws.title = "Leia-me"
    linhas = [
        "Auditoria do SNIS na Região Metropolitana de Aracaju (Aracaju, Barra dos Coqueiros, Nossa Senhora do Socorro, São Cristóvão)",
        "Fonte dos dados: Diagnostico_Preliminar_SNIS_RMA_1995_2022.xlsx, aba 'Base municipal tratada' (informada pelo usuário).",
        "Unidades: AG006 e AG010 em 1.000 m³/ano; AG001 em habitantes. m³/dia = valor x 1.000 / 365 (365 dias em todos os anos).",
        "Serie_regional: colunas B a E são entradas (azul, somas municipais); F a J são fórmulas.",
        "Per capita 'oficial': AG010 / média(AG001 do ano e do anterior), definição que reproduz o IN022 (ver Auditoria).",
        "Perdas agregadas: (AG006 − AG010) / AG006; ignora AG018 e AG024; indicativo, não substitui o IN049.",
        "Validacao: valores calculados por analise_rma.py (rodar o script para atualizar).",
        "Nenhum valor ausente foi imputado.",
    ]
    for i, t in enumerate(linhas, 1):
        ws.cell(row=i, column=1, value=t).font = Font(name=F, size=10, bold=(i == 1))
    ws.column_dimensions["A"].width = 130

    ws = wb.create_sheet("Serie_regional")
    cab(ws, 1, ["Ano", "AG001 (hab)", "AG001 do ano anterior (hab)", "AG006 (mil m³/ano)", "AG010 (mil m³/ano)",
                "Produção (m³/dia)", "Consumo (m³/dia)", "Per capita simples (L/hab.dia)",
                "Per capita definição IN022 (L/hab.dia)", "Perdas agregadas (%)"])
    for i, (ano, r) in enumerate(g.iterrows(), 2):
        ws.cell(row=i, column=1, value=str(ano))
        for j, v in enumerate([r.AG001, r.AG001_ant, r.AG006, r.AG010], 2):
            c = ws.cell(row=i, column=j, value=float(v))
            c.font = Font(name=F, size=10, color="0000FF")
            c.number_format = "#,##0.0" if j >= 4 else "#,##0"
        fm = [f"=D{i}*1000/365", f"=E{i}*1000/365", f"=E{i}*1000000/365/B{i}",
              f"=E{i}*1000000/365/((B{i}+C{i})/2)", f"=(D{i}-E{i})/D{i}"]
        nf = ["#,##0", "#,##0", "0.0", "0.0", "0.0%"]
        for j, (f, n) in enumerate(zip(fm, nf), 6):
            c = ws.cell(row=i, column=j, value=f)
            c.number_format = n
            c.font = Font(name=F, size=10)
        ws.cell(row=i, column=1).font = Font(name=F, size=10)
    larguras(ws, [8, 14, 18, 16, 16, 16, 16, 18, 20, 16])
    ws.freeze_panes = "B2"

    ws = wb.create_sheet("IN049_municipal")
    cab(ws, 1, ["Ano"] + MUNS)
    x = d[d.ano.between(INI, FIM)].pivot(index="ano", columns="mun", values="IN049_AE")
    for i, (ano, r) in enumerate(x.iterrows(), 2):
        ws.cell(row=i, column=1, value=str(ano)).font = Font(name=F, size=10)
        for j, m in enumerate(MUNS, 2):
            c = ws.cell(row=i, column=j, value=float(r[m]))
            c.font = Font(name=F, size=10, color="0000FF")
            c.number_format = "0.0"
    ws.cell(row=len(x) + 3, column=1, value="Valores de IN049_AE reportados ao SNIS (%), entradas da base.").font = Font(name=F, size=9, italic=True)
    larguras(ws, [8, 14, 22, 28, 16])

    ws = wb.create_sheet("Auditoria")
    cols = list(aud.columns)
    cab(ws, 1, cols)
    for i, r in enumerate(aud.itertuples(index=False), 2):
        for j, v in enumerate(r, 1):
            if isinstance(v, float) and np.isnan(v):
                v = None
            if isinstance(v, (np.integer, np.floating)):
                v = float(v)
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name=F, size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if cols[j - 1] in ("Valor anterior", "Valor"):
                c.number_format = "#,##0.0"
    larguras(ws, [24, 11, 14, 60, 14, 14, 12, 60])
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Validacao")
    ws.cell(row=1, column=1, value="A. Divisão fixa: ajuste 2007-2018, teste 2019-2022 (consumo regional, m³/dia)").font = Font(name=F, bold=True, size=10)
    cab(ws, 2, ["Modelo", "MAE (m³/dia)", "RMSE (m³/dia)", "MAPE (%)"])
    for i, r in enumerate(fixo.itertuples(index=False), 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=i, column=j, value=v if j == 1 else float(v))
            c.font = Font(name=F, size=10)
            if j > 1:
                c.number_format = "#,##0" if j < 4 else "0.00"
    r0 = len(fixo) + 5
    ws.cell(row=r0, column=1, value="B. Origem deslizante: origens 2012 a 2021, horizontes 1 a 3 anos, treino expandido desde 2007").font = Font(name=F, bold=True, size=10)
    cab(ws, r0 + 1, list(tab.columns))
    for i, r in enumerate(tab.itertuples(index=False), r0 + 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=i, column=j, value=v if j == 1 else float(v))
            c.font = Font(name=F, size=10)
            if j > 1:
                c.number_format = "0.00"
    larguras(ws, [18, 14, 14, 14, 16, 16, 16, 16])
    wb.save(os.path.join(saida, "Auditoria_SNIS_RMA.xlsx"))


# ------------------------------------------------------------------ principal
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--entrada", default="Diagnostico_Preliminar_SNIS_RMA_1995_2022.xlsx")
    ap.add_argument("--saida", default="saida")
    a = ap.parse_args()
    os.makedirs(a.saida, exist_ok=True)
    d = carregar(a.entrada)
    g = serie_regional(d)
    aud = auditoria(d)
    fixo, tab, _ = validar(g.cons_d)
    fig1(g, a.saida)
    fig2(g, a.saida)
    fig3(d, g, a.saida)
    fig4(g.cons_d, tab, a.saida)
    planilha(g, d, aud, fixo, tab, a.saida)
    pd.set_option("display.width", 200)
    print(fixo.round(2).to_string(index=False))
    print(tab.round(2).to_string(index=False))
    print(f"{len(aud)} ocorrências de auditoria")


if __name__ == "__main__":
    main()
