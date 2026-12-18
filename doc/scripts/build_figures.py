#!/usr/bin/env python3
"""build_figures.py — สร้างกราฟ 8 รูปจาก doc/data/master_audit_matrix_v2.csv (รันด้วย Python ใน env data-ai)"""
from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib import font_manager

ROOT = Path(__file__).resolve().parents[2]
FIG = ROOT / "doc/figures"
FIG.mkdir(parents=True, exist_ok=True)

for p in [Path.home() / "Library/Fonts/THSarabunNew.ttf", Path.home() / "Library/Fonts/THSarabunNew Bold.ttf"]:
    if p.exists():
        font_manager.fontManager.addfont(str(p))
plt.rcParams.update({
    "font.family": "TH Sarabun New", "font.size": 17, "axes.titlesize": 19, "axes.labelsize": 17,
    "axes.spines.top": False, "axes.spines.right": False, "figure.dpi": 120, "axes.unicode_minus": False,
})

df = pd.read_csv(ROOT / "doc/data/master_audit_matrix_v2.csv", encoding="utf-8-sig", dtype=str)
num = ["Total Severity (0-200)", "CBA Error Score (0-100)", "IP Misalignment Score (0-100)",
       "Rep Ex-Ante BCR", "L1 Ex-Ante BCR", "L2B Ex-Ante BCR", "Rep Ex-Post NPV", "L1 Ex-Post NPV", "L2B Ex-Post NPV",
       "Rep Ex-Ante NPV", "L1 Ex-Ante NPV", "L2B Ex-Ante NPV", "จำนวนข้อ IP ที่ผิด (จาก 11)", "จำนวนข้อ CBA ที่ผิด"]
for c in num:
    df[c] = pd.to_numeric(df[c], errors="coerce")
TIER = "Risk Tier"
PG = "Program Group"
PG_ORDER = ["Apptech-68", "UpScale-68", "Export-68"]
TIERS = ["Critical", "High", "Moderate", "Low", "Incomplete-Data"]
TIER_TH = {"Critical": "วิกฤต (Critical)", "High": "สูง (High)", "Moderate": "ปานกลาง (Moderate)",
           "Low": "ต่ำ (Low)", "Incomplete-Data": "ข้อมูลไม่ครบ"}
COL = {"Critical": "#C0392B", "High": "#E67E22", "Moderate": "#F1C40F", "Low": "#27AE60", "Incomplete-Data": "#95A5A6"}
comp = df[df["สถานะข้อมูล CBA"] == "Complete"].copy()
N, NC = len(df), len(comp)
yes = lambda s: s == "ใช่"


def save(fig, name):
    fig.tight_layout()
    fig.savefig(FIG / f"{name}.png", dpi=220)
    fig.savefig(FIG / f"{name}.pdf")
    plt.close(fig)
    print("saved", name)


# 1) Tier by program group
fig, ax = plt.subplots(figsize=(9, 5))
bottom = np.zeros(len(PG_ORDER))
for t in TIERS:
    vals = np.array([((df[PG] == g) & (df[TIER] == t)).sum() for g in PG_ORDER])
    ax.bar(PG_ORDER, vals, bottom=bottom, color=COL[t], label=TIER_TH[t], edgecolor="white")
    for i, v in enumerate(vals):
        if v > 0:
            ax.text(i, bottom[i] + v / 2, str(v), ha="center", va="center", color="white" if t in ("Critical", "Low", "Incomplete-Data") else "black")
    bottom += vals
for i, g in enumerate(PG_ORDER):
    ax.text(i, bottom[i] + 0.8, f"รวม {int(bottom[i])}", ha="center")
ax.set_ylabel("จำนวนโครงการ")
ax.set_title(f"การกระจายระดับความเสี่ยงแยกตามชุดทุน (n={N})")
ax.legend(frameon=False, bbox_to_anchor=(1.01, 1), loc="upper left")
save(fig, "fig1_tier_by_program")

# 2) heatmap CBA criteria + cross-check
crit = [
    ("ข้อ 1 ปีฐาน/อัตราคิดลด", lambda d: d["CBA ข้อ1 (ปีฐาน)"] == "❌"),
    ("ข้อ 5 ปีเริ่มผลประโยชน์/หน่วย", lambda d: d["CBA ข้อ5 (ปีเริ่ม/หน่วย)"] == "❌"),
    ("ข้อ 6 Adoption Growth", lambda d: d["CBA ข้อ6 (Adoption)"] == "❌"),
    ("ข้อ 7 Contribution ≥ 1", lambda d: d["CBA ข้อ7 (Contrib)"] == "❌"),
    ("ข้อ 8 ไม่มีคู่เทียบ Without", lambda d: d["CBA ข้อ8 (Without)"] == "❌"),
    ("ข้อ 9 NPV/BCR ขัดแย้ง", lambda d: d["CBA ข้อ9 (NPV/BCR)"] == "❌"),
    ("ข้อ 10 เกินเพดาน BCR/IRR", lambda d: d["CBA ข้อ10 (เพดาน)"] == "❌"),
    ("เตือนหน่วยเดือน/ปี", lambda d: d["เตือนหน่วยเดือน/ปี"].map(yes)),
    ("Ex-Post NPV พลิกเป็นลบ (L2B)", lambda d: d["Ex-Post Sign Flip (+→-)"].map(yes)),
]
cols = PG_ORDER + ["รวม"]
M = np.zeros((len(crit), 4))
for i, (_, fn) in enumerate(crit):
    for j, g in enumerate(PG_ORDER):
        d = comp[comp[PG] == g]
        M[i, j] = fn(d).mean() * 100 if len(d) else np.nan
    M[i, 3] = fn(comp).mean() * 100
fig, ax = plt.subplots(figsize=(9, 5.6))
im = ax.imshow(M, cmap="YlOrRd", vmin=0, vmax=100, aspect="auto")
ax.set_xticks(range(4)); ax.set_xticklabels([f"{c}\n(n={(comp[PG] == c).sum() if c != 'รวม' else NC})" for c in cols])
ax.set_yticks(range(len(crit))); ax.set_yticklabels([c[0] for c in crit])
for i in range(M.shape[0]):
    for j in range(M.shape[1]):
        ax.text(j, i, f"{M[i, j]:.0f}%", ha="center", va="center", color="white" if M[i, j] > 60 else "black")
ax.set_title(f"สัดส่วนโครงการที่ไม่ผ่านเกณฑ์ CBA (เฉพาะข้อมูลครบ n={NC})")
ax.spines[:].set_visible(False)
save(fig, "fig2_cba_heatmap")

# 3) IP item failure frequency (all projects)
labels = ["1.1 งบประมาณ", "1.2 ระยะเวลา", "1.3 นักวิจัย/สถาบัน", "1.4 หน่วยงานภาคี", "1.5 องค์ความรู้เดิม",
          "2.1 เรียงลำดับ Output", "2.2 ความจับต้องได้ Output", "3.1 กลุ่ม Users", "3.2 Changes (With vs Without)", "4 Impact", "5 Timeline"]
cnt = {l: df["รายการหัวข้อ IP ที่ผิด"].fillna("").apply(lambda s, l=l: l in [x.strip() for x in s.split(",")]).sum() for l in labels}
order = sorted(labels, key=lambda l: cnt[l])
fig, ax = plt.subplots(figsize=(9, 5.5))
bars = ax.barh(order, [cnt[l] / N * 100 for l in order], color="#2E86C1")
for b, l in zip(bars, order):
    ax.text(b.get_width() + 1, b.get_y() + b.get_height() / 2, f"{cnt[l]} ({cnt[l] / N * 100:.0f}%)", va="center")
ax.set_xlim(0, 100); ax.set_xlabel("ร้อยละของโครงการที่ผิดในหัวข้อนั้น")
ax.set_title(f"หัวข้อ Impact Pathway ที่ถูกประเมินว่าผิดบ่อยที่สุด (n={N})")
save(fig, "fig3_ip_items")

# 4) scatter CBA vs IP
fig, ax = plt.subplots(figsize=(8, 6.2))
for t in TIERS:
    d = df[df[TIER] == t]
    ax.scatter(d["CBA Error Score (0-100)"], d["IP Misalignment Score (0-100)"], s=70 if t != "Incomplete-Data" else 60,
               c=COL[t], marker="o" if t != "Incomplete-Data" else "^", alpha=.85, label=f"{TIER_TH[t]} ({len(d)})", edgecolor="white")
ax.axvline(65, color="grey", ls="--", lw=1); ax.axhline(50, color="grey", ls="--", lw=1)
ax.text(66, 99, "วิกฤตสองด้าน", color="#C0392B", va="top"); ax.text(1, 99, "ปัญหาหนักด้าน IP", va="top", color="grey")
ax.text(66, 3, "ปัญหาหนักด้าน CBA", color="grey")
ax.set_xlabel("CBA Error Score (0–100)"); ax.set_ylabel("IP Misalignment Score (0–100)")
ax.set_title("ตำแหน่งโครงการตามคะแนนปัญหา 2 แกน"); ax.legend(frameon=False, fontsize=14, loc="lower left")
save(fig, "fig4_scatter_cba_ip")

# 5) dumbbell Ex-Ante BCR (Top 15 complete, exclude outliers)
top = comp[~comp["BCR สุดโต่ง (>100)"].map(yes)].sort_values("Total Severity (0-200)", ascending=False).head(15).iloc[::-1]
fig, ax = plt.subplots(figsize=(9.5, 7))
for i, (_, r) in enumerate(top.iterrows()):
    pts = [(r["Rep Ex-Ante BCR"], "#7F8C8D", "Reported"), (r["L1 Ex-Ante BCR"], "#2E86C1", "Level 1"), (r["L2B Ex-Ante BCR"], "#C0392B", "Level 2B")]
    vals = [max(v, 0.05) for v, _, _ in pts if pd.notna(v) and v >= 0.05]
    if vals:
        ax.hlines(i, min(vals), max(vals), color="#BDC3C7", lw=2, zorder=1)
    for v, c, lb in pts:
        if pd.notna(v) and v >= 0.05:
            ax.scatter(v, i, c=c, s=60, zorder=3, label=lb if i == len(top) - 1 else None)
    ceil = {"AppTech": 15, "Upscale": 30, "ศูนย์ถ่ายทอดเทคโนโลยี": 4}.get(r["กลุ่มโครงการ"], 15)
    ax.plot([ceil, ceil], [i - .35, i + .35], color="black", lw=1.5, zorder=2)
ax.set_xscale("log"); ax.set_yticks(range(len(top)))
ax.set_yticklabels([f"{r['โฟลเดอร์โครงการ'][:26]}…" for _, r in top.iterrows()], fontsize=13)
ax.set_xlabel("Ex-Ante BCR (สเกลลอการิทึม) — เส้นดำ = เพดานของกลุ่มโครงการ")
ax.set_title("Top 15 ความรุนแรงสูงสุด: BCR ตามที่รายงาน → Level 1 → Level 2B")
ax.legend(frameon=False, loc="lower right")
save(fig, "fig5_dumbbell_bcr")

# 6) negative NPV counts
fig, ax = plt.subplots(figsize=(8, 4.8))
x = np.arange(3); w = .36
ep = [(comp[c] < 0).sum() for c in ("Rep Ex-Post NPV", "L1 Ex-Post NPV", "L2B Ex-Post NPV")]
ea = [(comp[c] < 0).sum() for c in ("Rep Ex-Ante NPV", "L1 Ex-Ante NPV", "L2B Ex-Ante NPV")]
b1 = ax.bar(x - w / 2, ep, w, color="#C0392B", label="Ex-Post (ถึงปี 2569)")
b2 = ax.bar(x + w / 2, ea, w, color="#E67E22", label="Ex-Ante (ถึงปี 2573)")
for b in list(b1) + list(b2):
    ax.text(b.get_x() + b.get_width() / 2, b.get_height() + .5, int(b.get_height()), ha="center")
ax.set_xticks(x); ax.set_xticklabels(["ตามที่รายงาน", "Level 1\n(ปีฐาน 2568)", "Level 2B\n(เกณฑ์เข้ม)"])
ax.set_ylabel("จำนวนโครงการที่ NPV < 0"); ax.set_title(f"โครงการที่ไม่คุ้มทุนเพิ่มขึ้นเมื่อปรับตามเกณฑ์ (n={NC})"); ax.legend(frameon=False)
save(fig, "fig6_negative_npv")

# 7) cross-check conflicts
ph = df["ชื่อโครงการ"].fillna("").str.contains("ระบุชื่อ") | df["ชื่อโครงการ"].isna()
items = [
    ("CC2 กรอบเวลา Excel ไม่ตรงปีงบ/IP", df["CC2 กรอบเวลาขัดแย้ง"].map(yes)),
    ("CC3 ต้นทุน Excel ไม่ครบ/ไม่ตรง IP", df["CC3 ต้นทุนขัดแย้ง"].map(yes)),
    ("CC4 Users ใน IP ≠ รายการผลประโยชน์", df["CC4 Users/ผลประโยชน์ขัดแย้ง"].map(yes)),
    ("งบ/กลุ่ม–ผลลัพธ์ไม่สมดุล", df["งบ/กลุ่ม-ผลลัพธ์ไม่สมดุล"].map(yes)),
    ("กลุ่มใน IP ไม่ตรงชุดทุน", df["กลุ่ม IP ไม่ตรงชุดทุน"].map(yes)),
    ("ไม่กรอกชื่อโครงการใน Excel", ph),
]
items.sort(key=lambda t: t[1].sum())
fig, ax = plt.subplots(figsize=(9, 4.8))
bars = ax.barh([i[0] for i in items], [i[1].mean() * 100 for i in items], color="#8E44AD")
for b, i in zip(bars, items):
    ax.text(b.get_width() + 1, b.get_y() + b.get_height() / 2, f"{int(i[1].sum())} ({i[1].mean() * 100:.0f}%)", va="center")
ax.set_xlim(0, 105); ax.set_xlabel("ร้อยละของโครงการ"); ax.set_title(f"ความไม่สอดคล้องระหว่าง IP และ CBA (n={N})")
save(fig, "fig7_crosscheck")

# 8) severity histogram
fig, ax = plt.subplots(figsize=(8, 4.8))
d = comp["Total Severity (0-200)"]
bins = np.arange(40, 181, 10)
for t in ["Low", "Moderate", "High", "Critical"]:
    ax.hist(comp[comp[TIER] == t]["Total Severity (0-200)"], bins=bins, color=COL[t], label=TIER_TH[t], edgecolor="white", alpha=.95)
ax.axvline(d.median(), color="black", ls="--"); ax.text(d.median() + 1, ax.get_ylim()[1] * .92, f"มัธยฐาน {d.median():.0f}")
ax.set_xlabel("Total Severity (CBA + IP, เต็ม 200)"); ax.set_ylabel("จำนวนโครงการ")
ax.set_title(f"การกระจายคะแนนความรุนแรงรวม (n={NC}, เฉพาะข้อมูลครบ)"); ax.legend(frameon=False)
save(fig, "fig8_severity_hist")
