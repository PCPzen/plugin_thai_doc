#!/usr/bin/env python3
"""
analyze_data.py - careful, reproducible first-pass analysis of a CSV/XLSX dataset for a report.

Usage:
  python analyze_data.py data.csv --outdir analysis [--group col] [--target col] [--sheet name] [--alpha 0.05]

Produces in --outdir:
  analysis.md    descriptive + inferential results as pipe tables with "Table:" captions (paste into report)
  findings.json  every number, unrounded, so the writer can cite exact values
  charts/*.png   200 dpi charts with a Thai-capable font
  log.md         data-quality problems, assumptions checked, caveats the report MUST mention

This script does NOT decide what the results mean. Read analysis.md and log.md, then write the interpretation.
"""
import argparse
import json
import math
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

THAI_FONTS = ["TH Sarabun New", "TH SarabunPSK", "Sarabun", "Noto Sans Thai", "Noto Serif Thai", "Leelawadee UI",
              "Tahoma", "Loma", "Garuda", "Norasi", "FreeSerif", "Unifont"]


def pick_font(user=None):
    have = {f.name for f in font_manager.fontManager.ttflist}
    for f in ([user] if user else []) + THAI_FONTS:
        if f in have:
            return f
    return None


def fp(p):
    if p is None or (isinstance(p, float) and math.isnan(p)):
        return "–"
    return "< .001" if p < 0.001 else f"{p:.3f}".lstrip("0")


def fnum(x, d=2):
    if x is None or (isinstance(x, float) and (math.isnan(x) or math.isinf(x))):
        return "–"
    return f"{x:.{d}f}"


def md_table(header, rows, aligns=None):
    aligns = aligns or ["left"] + ["right"] * (len(header) - 1)
    sep = {"left": ":--", "right": "--:", "center": ":-:"}
    out = ["| " + " | ".join(header) + " |", "|" + "|".join(sep[a] for a in aligns) + "|"]
    for r in rows:
        out.append("| " + " | ".join(str(c) for c in r) + " |")
    return "\n".join(out)


def load(path, sheet):
    p = Path(path)
    if p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
        return pd.read_excel(p, sheet_name=sheet or 0)
    for enc in ("utf-8-sig", "utf-8", "cp874", "tis-620"):
        try:
            return pd.read_csv(p, encoding=enc)
        except UnicodeDecodeError:
            continue
    sys.exit("อ่านไฟล์ไม่ได้: ลองบันทึกเป็น UTF-8")


def cohen_d(a, b):
    na, nb = len(a), len(b)
    sp = math.sqrt(((na - 1) * np.var(a, ddof=1) + (nb - 1) * np.var(b, ddof=1)) / (na + nb - 2))
    return (np.mean(a) - np.mean(b)) / sp if sp else float("nan")


def ols(df, y, xs):
    d = df[[y] + xs].dropna()
    n, k = len(d), len(xs)
    if n <= k + 2:
        return None
    X = np.column_stack([np.ones(n)] + [d[x].values for x in xs])
    Y = d[y].values
    beta, *_ = np.linalg.lstsq(X, Y, rcond=None)
    res = Y - X @ beta
    sse, sst = float(res @ res), float(((Y - Y.mean()) ** 2).sum())
    dfe = n - k - 1
    mse = sse / dfe
    try:
        cov = mse * np.linalg.inv(X.T @ X)
    except np.linalg.LinAlgError:
        cov = mse * np.linalg.pinv(X.T @ X)
    diag_cov = np.maximum(np.diag(cov), 0.0)
    se = np.sqrt(diag_cov)
    with np.errstate(divide="ignore", invalid="ignore"):
        t = np.where(se > 0, beta / se, np.nan)
    p = 2 * (1 - stats.t.cdf(np.abs(t), dfe))
    r2 = 1 - sse / sst if sst > 0 else float("nan")
    adj = 1 - (1 - r2) * (n - 1) / dfe if not math.isnan(r2) else float("nan")
    F = (r2 / k) / ((1 - r2) / dfe) if (not math.isnan(r2) and r2 < 1.0) else float("nan")
    pF = 1 - stats.f.cdf(F, k, dfe) if not math.isnan(F) else float("nan")
    return dict(n=n, r2=r2, adj_r2=adj, F=F, df1=k, df2=dfe, pF=pF,
                coefs=[dict(name=nm, b=float(b), se=float(s), t=float(tt), p=float(pp))
                       for nm, b, s, tt, pp in zip(["(Intercept)"] + xs, beta, se, t, p)])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("data")
    ap.add_argument("--outdir", default="analysis")
    ap.add_argument("--group")
    ap.add_argument("--target")
    ap.add_argument("--sheet")
    ap.add_argument("--alpha", type=float, default=0.05)
    ap.add_argument("--font")
    a = ap.parse_args()

    out = Path(a.outdir)
    (out / "charts").mkdir(parents=True, exist_ok=True)
    df = load(a.data, a.sheet)
    font = pick_font(a.font)
    if font:
        plt.rcParams["font.family"] = font
    plt.rcParams["axes.unicode_minus"] = False
    log, F, md = [], {}, []
    if not font:
        log.append("ไม่พบฟอนต์ไทยสำหรับกราฟ: ตัวอักษรไทยในกราฟอาจเป็นกล่องว่าง ให้ติดตั้ง TH Sarabun New / Noto Sans Thai หรือระบุ --font")

    n = len(df)
    num = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and df[c].nunique() > 1]
    cat = [c for c in df.columns if c not in num and df[c].nunique() <= 15]
    if a.group and a.group not in df.columns:
        sys.exit(f"ไม่พบคอลัมน์ group: {a.group}")
    if a.group in num:  # group column coded as number: treat as categorical
        num.remove(a.group)
        df[a.group] = df[a.group].astype("category")
    F["overview"] = dict(rows=n, columns=list(map(str, df.columns)), numeric=num, categorical=cat)

    # ---- data quality
    miss = df.isna().sum()
    dup = int(df.duplicated().sum())
    F["quality"] = dict(missing={str(k): int(v) for k, v in miss.items() if v}, duplicates=dup)
    if n < 30:
        log.append(f"กลุ่มตัวอย่างเล็ก (n = {n}): ผลทางสถิติไม่เสถียร ต้องระบุเป็นข้อจำกัด")
    for c, v in miss.items():
        if v:
            log.append(f"คอลัมน์ '{c}' ข้อมูลหาย {v} แถว ({v / n:.1%}): ระบุวิธีจัดการ (ตัดออกทีละคู่ / แทนค่า)")
    if dup:
        log.append(f"พบแถวซ้ำ {dup} แถว: ตรวจว่าซ้ำจริงหรือไม่ก่อนลบ")

    md.append("# ผลการวิเคราะห์เบื้องต้น\n")
    md.append(f"ข้อมูล {n} แถว {len(df.columns)} คอลัมน์ (ตัวแปรเชิงปริมาณ {len(num)} ตัว, เชิงกลุ่ม {len(cat)} ตัว)\n")

    # ---- descriptives
    desc = {}
    rows = []
    for c in num:
        s = df[c].dropna()
        q1, med, q3 = s.quantile([.25, .5, .75])
        iqr = q3 - q1
        out_n = int(((s < q1 - 1.5 * iqr) | (s > q3 + 1.5 * iqr)).sum())
        sk = float(stats.skew(s)) if len(s) > 2 else float("nan")
        sh_p = float(stats.shapiro(s)[1]) if 3 <= len(s) <= 5000 else None
        desc[c] = dict(n=int(len(s)), mean=float(s.mean()), sd=float(s.std(ddof=1)), min=float(s.min()), q1=float(q1),
                       median=float(med), q3=float(q3), max=float(s.max()), skew=sk, outliers_iqr=out_n, shapiro_p=sh_p)
        if sh_p is not None and sh_p < a.alpha:
            log.append(f"'{c}' ไม่เป็นปกติ (Shapiro-Wilk p {fp(sh_p)}): พิจารณาสถิติไม่อิงพารามิเตอร์ หรือยืนยันด้วยกราฟและ n ที่ใหญ่พอ")
        if out_n:
            log.append(f"'{c}' มีค่าผิดปกติตามเกณฑ์ IQR {out_n} ค่า: ตรวจว่าเป็นข้อมูลผิดพลาดหรือค่าจริง อย่าลบโดยไม่บอกเหตุผล")
        rows.append([c, int(len(s)), fnum(s.mean()), fnum(s.std(ddof=1)), fnum(s.min()), fnum(med), fnum(s.max()), fnum(sk)])
    F["descriptives"] = desc
    if rows:
        md.append("Table: สถิติเชิงพรรณนาของตัวแปรเชิงปริมาณ\n")
        md.append(md_table(["ตัวแปร", "*n*", "*M*", "*SD*", "ต่ำสุด", "มัธยฐาน", "สูงสุด", "ความเบ้"], rows) + "\n")

    freq = {}
    for c in cat:
        vc = df[c].value_counts(dropna=False)
        freq[c] = {str(k): int(v) for k, v in vc.items()}
        md.append(f"Table: ความถี่และร้อยละของ {c}\n")
        md.append(md_table([c, "ความถี่", "ร้อยละ"], [[k, v, f"{v / n * 100:.1f}"] for k, v in vc.items()]) + "\n")
    F["frequencies"] = freq

    # ---- correlations
    if len(num) >= 2:
        cols = num[:12]
        pairs = []
        for i in range(len(cols)):
            for j in range(i + 1, len(cols)):
                d = df[[cols[i], cols[j]]].dropna()
                if len(d) < 4:
                    continue
                r, p = stats.pearsonr(d.iloc[:, 0], d.iloc[:, 1])
                rs, ps = stats.spearmanr(d.iloc[:, 0], d.iloc[:, 1])
                pairs.append(dict(x=cols[i], y=cols[j], n=int(len(d)), r=float(r), p=float(p), rho=float(rs), p_rho=float(ps)))
        F["correlations"] = pairs
        shown = sorted(pairs, key=lambda d: -abs(d["r"]))[:15]
        md.append("Table: สหสัมพันธ์ของเพียร์สัน (*r*) และสเปียร์แมน (*ρ*) ของคู่ตัวแปร\n")
        md.append(md_table(["ตัวแปรคู่", "*n*", "*r*", "*p*", "*ρ*", "*p*"],
                           [[f'{d["x"]} × {d["y"]}', d["n"], fnum(d["r"]), fp(d["p"]), fnum(d["rho"]), fp(d["p_rho"])] for d in shown]) + "\n")
        if len(pairs) > 1:
            log.append(f"ทดสอบสหสัมพันธ์ {len(pairs)} คู่: ควรปรับระดับนัยสำคัญ (เช่น Bonferroni α = {a.alpha / len(pairs):.4f}) หรือระบุว่าเป็นการสำรวจ")
        mat = df[cols].corr()
        fig, ax = plt.subplots(figsize=(1.0 + 0.7 * len(cols), 0.8 + 0.6 * len(cols)))
        im = ax.imshow(mat.values, vmin=-1, vmax=1, cmap="RdBu_r")
        ax.set_xticks(range(len(cols)), cols, rotation=45, ha="right")
        ax.set_yticks(range(len(cols)), cols)
        for i in range(len(cols)):
            for j in range(len(cols)):
                ax.text(j, i, f"{mat.values[i, j]:.2f}", ha="center", va="center", fontsize=8)
        fig.colorbar(im, ax=ax, shrink=0.8)
        fig.tight_layout()
        fig.savefig(out / "charts" / "correlation_heatmap.png", dpi=200)
        plt.close(fig)

    # ---- histograms
    if num:
        k = min(len(num), 6)
        cols_n = min(k, 3)
        rows_n = math.ceil(k / cols_n)
        fig, axes = plt.subplots(rows_n, cols_n, figsize=(4 * cols_n, 3 * rows_n), squeeze=False)
        for ax, c in zip(axes.ravel(), num[:k]):
            ax.hist(df[c].dropna(), bins="auto", color="#4C78A8", edgecolor="white")
            ax.set_title(c, fontsize=10)
            ax.set_ylabel("ความถี่")
        for ax in axes.ravel()[k:]:
            ax.axis("off")
        fig.tight_layout()
        fig.savefig(out / "charts" / "histograms.png", dpi=200)
        plt.close(fig)

    # ---- group comparison
    if a.group:
        g = df[a.group]
        levels = [x for x in g.dropna().unique()]
        res = {}
        rows = []
        for c in num:
            groups = [df.loc[g == lv, c].dropna().values for lv in levels]
            if any(len(x) < 2 for x in groups):
                continue
            desc_g = {str(lv): dict(n=int(len(x)), mean=float(x.mean()), sd=float(x.std(ddof=1))) for lv, x in zip(levels, groups)}
            lev_p = float(stats.levene(*groups)[1])
            if len(levels) == 2:
                t, p = stats.ttest_ind(groups[0], groups[1], equal_var=False)
                u, pu = stats.mannwhitneyu(groups[0], groups[1])
                d = cohen_d(groups[0], groups[1])
                res[c] = dict(test="Welch t", stat=float(t), p=float(p), effect_d=float(d), mannwhitney_p=float(pu), levene_p=lev_p, groups=desc_g)
                rows.append([c, "Welch *t*", fnum(t), fp(p), f"*d* = {fnum(d)}", fp(pu)])
            else:
                Fv, p = stats.f_oneway(*groups)
                H, pk = stats.kruskal(*groups)
                allv = np.concatenate(groups)
                ssb = sum(len(x) * (x.mean() - allv.mean()) ** 2 for x in groups)
                eta = ssb / ((allv - allv.mean()) ** 2).sum()
                res[c] = dict(test="One-way ANOVA", stat=float(Fv), p=float(p), effect_eta2=float(eta), kruskal_p=float(pk), levene_p=lev_p, groups=desc_g)
                if hasattr(stats, "tukey_hsd") and p < a.alpha:
                    th = stats.tukey_hsd(*groups)
                    res[c]["tukey_p"] = {f"{levels[i]} vs {levels[j]}": float(th.pvalue[i, j])
                                          for i in range(len(levels)) for j in range(i + 1, len(levels))}
                rows.append([c, "ANOVA *F*", fnum(Fv), fp(p), f"η² = {fnum(eta, 3)}", fp(pk)])
            if lev_p < a.alpha:
                log.append(f"'{c}' ความแปรปรวนระหว่างกลุ่มไม่เท่ากัน (Levene p {fp(lev_p)}): ใช้ Welch / Kruskal-Wallis เป็นหลัก")
            if min(len(x) for x in groups) < 15:
                log.append(f"'{c}' มีกลุ่มที่ n < 15: ผลเปรียบเทียบกลุ่มไม่เสถียร")
        F["group_comparison"] = {"group": a.group, "results": res}
        if rows:
            md.append(f"Table: การเปรียบเทียบตัวแปรจำแนกตาม {a.group}\n")
            md.append(md_table(["ตัวแปร", "การทดสอบ", "ค่าสถิติ", "*p*", "ขนาดอิทธิพล", "*p* (ไม่อิงพารามิเตอร์)"], rows) + "\n")
            for c in res:
                gd = res[c]["groups"]
                md.append(f"Table: ค่าเฉลี่ยของ {c} จำแนกตาม {a.group}\n")
                md.append(md_table([a.group, "*n*", "*M*", "*SD*"], [[k, v["n"], fnum(v["mean"]), fnum(v["sd"])] for k, v in gd.items()]) + "\n")
        for c in list(res)[:4]:
            fig, ax = plt.subplots(figsize=(5, 3.6))
            box_data = [df.loc[g == lv, c].dropna() for lv in levels]
            box_labels = [str(l) for l in levels]
            try:
                ax.boxplot(box_data, tick_labels=box_labels)
            except TypeError:
                ax.boxplot(box_data, labels=box_labels)
            ax.set_xlabel(a.group)
            ax.set_ylabel(c)
            fig.tight_layout()
            fig.savefig(out / "charts" / f"box_{c}_by_{a.group}.png", dpi=200)
            plt.close(fig)

    # ---- regression
    if a.target:
        if a.target not in num:
            log.append(f"--target '{a.target}' ไม่ใช่ตัวแปรเชิงปริมาณ: ข้ามการถดถอย")
        else:
            xs = [c for c in num if c != a.target]
            fit = ols(df, a.target, xs)
            if fit:
                F["regression"] = dict(target=a.target, **fit)
                md.append(f"Table: ผลการวิเคราะห์การถดถอยพหุคูณ (ตัวแปรตาม: {a.target}, *n* = {fit['n']}, *R*² = {fnum(fit['r2'], 3)}, *F*({fit['df1']}, {fit['df2']}) = {fnum(fit['F'])}, *p* {fp(fit['pF'])})\n")
                md.append(md_table(["ตัวแปรทำนาย", "*B*", "*SE*", "*t*", "*p*"],
                                   [[c["name"], fnum(c["b"], 3), fnum(c["se"], 3), fnum(c["t"]), fp(c["p"])] for c in fit["coefs"]]) + "\n")
                log.append("การถดถอยนี้เป็นการประมาณเบื้องต้น: ต้องตรวจเรซิดวล ความเป็นเส้นตรง และ multicollinearity ก่อนตีความ และห้ามสรุปเป็นความสัมพันธ์เชิงเหตุผลจากข้อมูลสังเกต")
                best = max(pairs, key=lambda d: abs(d["r"]) if a.target in (d["x"], d["y"]) else -1) if (len(num) >= 2 and pairs) else None
                if best and a.target in (best["x"], best["y"]):
                    xn = best["x"] if best["y"] == a.target else best["y"]
                    d = df[[xn, a.target]].dropna()
                    fig, ax = plt.subplots(figsize=(5.2, 3.8))
                    ax.scatter(d[xn], d[a.target], s=14, alpha=.6, color="#4C78A8")
                    m_, b_ = np.polyfit(d[xn], d[a.target], 1)
                    xx = np.linspace(d[xn].min(), d[xn].max(), 50)
                    ax.plot(xx, m_ * xx + b_, color="#E45756")
                    ax.set_xlabel(xn)
                    ax.set_ylabel(a.target)
                    fig.tight_layout()
                    fig.savefig(out / "charts" / f"scatter_{a.target}_vs_{xn}.png", dpi=200)
                    plt.close(fig)

    log.append("ผลทางสถิติแสดงความสัมพันธ์/ความต่าง ไม่ใช่เหตุและผล และ p-value ต้องรายงานคู่กับขนาดอิทธิพล")
    (out / "analysis.md").write_text("\n".join(md), encoding="utf-8")
    (out / "findings.json").write_text(json.dumps(F, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "log.md").write_text("# บันทึกคุณภาพข้อมูลและข้อควรระวัง\n\n" + "\n".join(f"- {x}" for x in log) + "\n", encoding="utf-8")
    print(f"OK -> {out}/ (analysis.md, findings.json, log.md, charts/)")
    print(f"ข้อควรระวัง {len(log)} ข้อ: อ่าน {out}/log.md ก่อนเขียนผล")


if __name__ == "__main__":
    main()
