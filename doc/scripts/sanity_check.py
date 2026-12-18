#!/usr/bin/env python3
"""
sanity_check.py — ตรวจคุณภาพ master_audit_matrix.csv ก่อนนำไปสรุป
อ่านอย่างเดียวจาก data/processed/reports/master_audit_matrix.csv
เขียน doc/data/sanity_check_report.md และคัดลอกเมทริกซ์เป็น doc/data/master_audit_matrix_v2.csv
ใช้ Python มาตรฐานเท่านั้น
"""
from __future__ import annotations

import csv
import shutil
from collections import Counter
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
SRC = ROOT / "data/processed/reports/master_audit_matrix.csv"
BATCH = ROOT / "data/processed/batch_status.csv"
OUT_DIR = ROOT / "doc/data"
OUT_DIR.mkdir(parents=True, exist_ok=True)

rows = list(csv.DictReader(SRC.open(encoding="utf-8-sig")))
batch = list(csv.DictReader(BATCH.open(encoding="utf-8-sig")))


def f(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def yes(v):
    return v == "ใช่"


NUM_COLS = [
    "Rep Ex-Post NPV", "Rep Ex-Post BCR", "Rep Ex-Ante NPV", "Rep Ex-Ante BCR",
    "L1 Ex-Post NPV", "L1 Ex-Post BCR", "L1 Ex-Post IRR (%)", "L1 Ex-Ante NPV", "L1 Ex-Ante BCR",
    "L1 Ex-Ante IRR (%)", "L2B Ex-Post NPV", "L2B Ex-Post BCR", "L2B Ex-Ante NPV", "L2B Ex-Ante BCR",
    "Ex-Ante BCR Drop (%)", "ปีเริ่มผลประโยชน์", "ปีฐาน Excel", "Max Contribution",
]

L = []
add = L.append
n = len(rows)
complete = [r for r in rows if r["สถานะข้อมูล CBA"] == "Complete"]
incomplete = [r for r in rows if r["สถานะข้อมูล CBA"] != "Complete"]
short = lambda r, k=48: r["โฟลเดอร์โครงการ"][:k]

add("# รายงานตรวจคุณภาพข้อมูล (Sanity Check) — master_audit_matrix")
add("")
add(f"- สร้างเมื่อ: {datetime.now():%Y-%m-%d %H:%M:%S}")
add(f"- แหล่งข้อมูล: `{SRC.relative_to(ROOT)}` ({n} แถว) เทียบกับ `batch_status.csv` ({len(batch)} แถว)")
add("")

# 1) coverage
st = Counter(b["run_status"] for b in batch)
add("## 1. ความครอบคลุมของพอร์ต")
add("")
add("| รายการ | จำนวน |")
add("| :--- | :---: |")
add(f"| โครงการทั้งหมดใน batch_status.csv | {len(batch)} |")
for k, v in st.items():
    add(f"| run_status = {k} | {v} |")
add(f"| ตัดโครงการซ้ำออก (นับเป็น 1 ตามที่ตกลง) | {len(batch) - st.get('PENDING', 0) - n} |")
add(f"| แถวในเมทริกซ์ (โครงการไม่ซ้ำที่มีรายงาน) | {n} |")
add(f"| ข้อมูล CBA ครบ (`Complete`) | {len(complete)} |")
add(f"| ข้อมูล CBA ไม่ครบ (`Incomplete`) → Tier `Incomplete-Data` | {len(incomplete)} |")
add("")
add("**โครงการที่ไม่ได้อยู่ในเมทริกซ์:** รอตรวจ (`PENDING`) และโครงการซ้ำ")
seen = {r["โฟลเดอร์โครงการ"].strip() for r in rows}
for b in batch:
    if b["project_folder"].strip() not in seen:
        add(f"- `{b['program_group']}` / {b['project_folder']} — สถานะ `{b['run_status']}` NRIIS `{b['nriis_code']}`")
add("")

# 2) incomplete
add("## 2. โครงการข้อมูล CBA ไม่ครบ (แยกออกจากการจัด Tier)")
add("")
add("| อันดับ | Program Group | โครงการ | เหตุผล | คะแนนเดิม (CBA/IP) |")
add("| :-: | :--- | :--- | :--- | :---: |")
for r in incomplete:
    add(f"| {r['อันดับ']} | {r['Program Group']} | {short(r)} | {r['เหตุผลข้อมูลไม่ครบ']} | {r['CBA Error Score (0-100)']}/{r['IP Misalignment Score (0-100)']} |")
add("")

# 3) missing numeric
add("## 3. ค่าตัวเลขที่ว่างในโครงการที่ข้อมูลครบ (Complete)")
add("")
add("| คอลัมน์ | ว่าง | อันดับที่ว่าง |")
add("| :--- | :---: | :--- |")
for c in NUM_COLS:
    miss = [r["อันดับ"] for r in complete if r.get(c, "") == ""]
    if miss:
        add(f"| {c} | {len(miss)} | {', '.join(miss[:15])} |")
add("")
add("> `L1 Ex-Ante IRR` ว่างเป็นเรื่องปกติเมื่อกระแสเงินสดไม่เปลี่ยนเครื่องหมาย (คำนวณ IRR ไม่ได้) ไม่ใช่ข้อผิดพลาดของ parser")
add("")

# 4) flags
add("## 4. ธงความผิดปกติของตัวเลข")
add("")
out = [r for r in rows if yes(r["BCR สุดโต่ง (>100)"])]
add(f"### 4.1 BCR สุดโต่ง (> 100): {len(out)} โครงการ — ต้องเปิด Excel ต้นฉบับยืนยัน (ดู spot_check_report.md)")
for r in out:
    add(f"- อันดับ {r['อันดับ']} {short(r)} | Rep Ex-Ante BCR {r['Rep Ex-Ante BCR']} | L1 {r['L1 Ex-Ante BCR']} | L2B {r['L2B Ex-Ante BCR']}")
add("")
cm = [r for r in rows if yes(r["Excel ไม่มีค่า cache"])]
add(f"### 4.2 Excel ไม่มีค่า cache (Reported = 0 แต่ Re-calc > 0): {len(cm)} โครงการ — ไม่นับเป็นความผิดของนักวิจัย")
for r in cm:
    add(f"- อันดับ {r['อันดับ']} {short(r)} | Rep Ex-Post/Ex-Ante BCR {r['Rep Ex-Post BCR']}/{r['Rep Ex-Ante BCR']} | L1 {r['L1 Ex-Post BCR']}/{r['L1 Ex-Ante BCR']}")
add("")
raw_out = [r for r in rows if f(r["Ex-Ante BCR Drop ค่าดิบ (%)"]) is not None and abs(f(r["Ex-Ante BCR Drop ค่าดิบ (%)"])) > 100]
add(f"### 4.3 Drop% ค่าดิบเกิน ±100%: {len(raw_out)} โครงการ (ค่าใช้งานถูกตัดที่ ±100)")
for r in raw_out:
    add(f"- อันดับ {r['อันดับ']} {short(r)} | ดิบ {r['Ex-Ante BCR Drop ค่าดิบ (%)']}% → ใช้ {r['Ex-Ante BCR Drop (%)']}%")
add("")

# NPV/BCR sign consistency on reported & L1
bad_sign = []
for r in complete:
    for p in ("Rep", "L1", "L2B"):
        for fr in ("Ex-Post", "Ex-Ante"):
            npv, bcr = f(r.get(f"{p} {fr} NPV")), f(r.get(f"{p} {fr} BCR"))
            if npv is None or bcr is None:
                continue
            if p == "Rep" and bcr < 0.05:
                continue
            if (npv > 0 and bcr < 1) or (npv < 0 and bcr > 1):
                bad_sign.append((r["อันดับ"], p, fr, npv, bcr))
add(f"### 4.4 NPV/BCR เครื่องหมายขัดกัน (NPV>0 แต่ BCR<1 หรือกลับกัน): {len(bad_sign)} รายการ")
for x in bad_sign[:20]:
    add(f"- อันดับ {x[0]} {x[1]} {x[2]}: NPV={x[3]:,.0f}, BCR={x[4]:.2f}")
add("")
inv = [r for r in complete if f(r["L2B Ex-Ante BCR"]) is not None and f(r["L1 Ex-Ante BCR"]) is not None
       and f(r["L2B Ex-Ante BCR"]) > f(r["L1 Ex-Ante BCR"]) + 1e-6]
add(f"### 4.5 L2B Ex-Ante BCR สูงกว่า L1 (ไม่ควรเกิด เพราะ L2B เข้มกว่า): {len(inv)} โครงการ")
for r in inv:
    add(f"- อันดับ {r['อันดับ']} {short(r)} | L1 {r['L1 Ex-Ante BCR']} < L2B {r['L2B Ex-Ante BCR']}")
add("")

# 5) base year
by = Counter(r["ปีฐาน Excel"] or "ว่าง" for r in rows)
add("## 5. ปีฐานที่อ่านได้จาก Excel (เกณฑ์ที่ถูกต้อง = 2568)")
add("")
add("| ปีฐาน | จำนวน |")
add("| :-: | :-: |")
for k in sorted(by):
    add(f"| {k} | {by[k]} |")
odd = [r for r in rows if r["ปีฐาน Excel"] and not (2566 <= int(float(r["ปีฐาน Excel"])) <= 2570)]
add("")
add(f"ปีฐานนอกช่วง 2566–2570 (น่าสงสัยว่ากรอกผิดหรืออ่านผิด): {len(odd)} โครงการ → " + ", ".join(f"อันดับ {r['อันดับ']} ({r['ปีฐาน Excel']})" for r in odd))
add("")

# 6) metadata
ph_t = [r for r in rows if "ระบุชื่อ" in r["ชื่อโครงการ"] or not r["ชื่อโครงการ"]]
ph_c = [r for r in rows if "ระบุ" in r["รหัส NRIIS"] or not r["รหัส NRIIS"] or r["รหัส NRIIS"] in ("-",)]
add("## 6. Metadata ที่เป็น placeholder")
add("")
add(f"- ชื่อโครงการเป็น placeholder/ว่าง: **{len(ph_t)}** แถว → ในรายงานใช้ชื่อโฟลเดอร์ (ชื่อนักวิจัย/สถาบัน) เป็นตัวระบุหลัก")
add(f"- รหัส NRIIS เป็น placeholder/ว่าง: **{len(ph_c)}** แถว")
add("")

# 7) internal consistency
mis = []
for r in rows:
    cnt = sum(1 for i in range(1, 11) if r.get(f"CBA ข้อ{i}") and "❌" in r.get(f"CBA ข้อ{i}", ""))
    keys = [k for k in r if k.startswith("CBA ข้อ")]
    cnt = sum(1 for k in keys if r[k] == "❌")
    if cnt != int(r["จำนวนข้อ CBA ที่ผิด"]):
        mis.append((r["อันดับ"], cnt, r["จำนวนข้อ CBA ที่ผิด"]))
sc_bad = [r for r in rows if not (0 <= f(r["CBA Error Score (0-100)"]) <= 100 and 0 <= f(r["IP Misalignment Score (0-100)"]) <= 100)]
tot_bad = [r for r in rows if abs(f(r["Total Severity (0-200)"]) - f(r["CBA Error Score (0-100)"]) - f(r["IP Misalignment Score (0-100)"])) > 0.11]
add("## 7. ความสอดคล้องภายในของเมทริกซ์")
add("")
add(f"- `จำนวนข้อ CBA ที่ผิด` ตรงกับจำนวน ❌ ใน CBA ข้อ 1–10: {'ผ่านทุกแถว' if not mis else 'ไม่ตรง ' + str(mis)}")
add(f"- คะแนนอยู่ในช่วง 0–100 ต่อมิติ: {'ผ่านทุกแถว' if not sc_bad else str(len(sc_bad)) + ' แถวเกินช่วง'}")
add(f"- Total = CBA + IP: {'ผ่านทุกแถว' if not tot_bad else str(len(tot_bad)) + ' แถวไม่ตรง'}")
add("")

# 8) IP
ipc = Counter(int(r["จำนวนข้อ IP ที่ผิด (จาก 11)"]) for r in rows)
add("## 8. คุณภาพข้อมูลแกน IP (ประเมินโดย LLM)")
add("")
add("| จำนวนข้อที่ผิด | จำนวนโครงการ |")
add("| :-: | :-: |")
for k in sorted(ipc):
    add(f"| {k} | {ipc[k]} |")
add("")
ip11 = [r for r in rows if r["จำนวนข้อ IP ที่ผิด (จาก 11)"] == "11"]
ip0 = [r for r in rows if r["จำนวนข้อ IP ที่ผิด (จาก 11)"] == "0"]
add(f"- ผิด 11/11 ข้อ (สงสัยข้อความเทมเพลตค้างหรือ LLM ตีความผิด): {', '.join('อันดับ ' + r['อันดับ'] for r in ip11) or '-'}")
add(f"- ผิด 0/11 ข้อ: {len(ip0)} โครงการ (อาจเป็นโครงการที่ดีจริง หรือ LLM ตอบ 'ถูก' หมดโดยไม่ตรวจละเอียด)")
empty_rf = sum(1 for r in rows if r["Top 3 Red Flags (ส่วนที่ 3)"] in ("", "-"))
add(f"- Top 3 Red Flags ที่ดึงจากส่วนที่ 3 ได้: {n - empty_rf}/{n} → **ส่วนที่ 3 ของรายงานเดิมไม่สม่ำเสมอ จึงไม่ใช้เป็นหลักฐานหลักในรายงานผู้บริหาร**")
add("")

# 9) tier
tc = Counter(r["Risk Tier"] for r in rows)
add("## 9. การกระจาย Risk Tier หลังแก้ไข")
add("")
add("| Tier | จำนวน | ร้อยละ |")
add("| :--- | :-: | :-: |")
for t in ("Critical", "High", "Moderate", "Low", "Incomplete-Data"):
    add(f"| {t} | {tc.get(t, 0)} | {tc.get(t, 0) / n * 100:.1f}% |")
add("")
add("## 10. ข้อสรุปต่อการใช้ข้อมูล")
add("")
add("1. แกน CBA (คำนวณด้วย Python) ใช้เป็นหลักฐานหลักได้ ยกเว้นโครงการ `Incomplete-Data` และโครงการที่ติดธง BCR สุดโต่ง ซึ่งต้องยืนยันกับ Excel ต้นฉบับ")
add("2. แกน IP (LLM) ใช้ได้ในระดับ **ความถี่รายหัวข้อ** แต่ไม่ควรใช้ตัดสินรายโครงการโดยไม่ตรวจซ้ำ — ผลสุ่มตรวจเทียบ PPTX ดูใน `spot_check_report.md`")
add("3. สถิติ Drop% ใช้ค่าที่ตัดช่วง ±100% และคำนวณเฉพาะเมื่อฐาน BCR ≥ 0.05")

(OUT_DIR / "sanity_check_report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
shutil.copyfile(SRC, OUT_DIR / "master_audit_matrix_v2.csv")
print("\n".join(L[:60]))
print("... wrote", OUT_DIR / "sanity_check_report.md")
