#!/usr/bin/env python3
"""
spot_check.py — สุ่มตรวจเทียบกับไฟล์ต้นฉบับ (ต้องรันด้วย Python ใน env data-ai เพราะใช้ openpyxl/python-pptx/numpy)

ส่วน A (Excel/CBA): คำนวณซ้ำจาก .xlsx ต้นฉบับด้วย cba_engine เดิม แล้วเทียบกับค่าในเมทริกซ์
                    ครอบคลุมโครงการที่ติดธง BCR สุดโต่งทุกโครงการ + สุ่มเพิ่ม 6 โครงการ
ส่วน B (IP/PPTX):  สุ่มแบบแบ่งชั้นตาม Risk Tier 10 โครงการ ตรวจ
                    (1) ตัวเลขที่ LLM ถอดความมีอยู่จริงใน PPTX/เอกสารเสริมหรือไม่ (groundedness)
                    (2) แถวที่ LLM บอก "ไม่ปรากฏ" แต่ต้นฉบับมีคำสำคัญหรือไม่ (possible false-absent)
                    (3) กฎช่อง Impact (ห้ามตัวเลขรายได้ครัวเรือน) เทียบกับคำตัดสินของ LLM
ผลลัพธ์: doc/data/spot_check_report.md และ doc/data/spot_check_details.json
"""
from __future__ import annotations

import csv
import json
import os
import random
import re
import sys
import warnings
from pathlib import Path

warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parents[2]
os.chdir(ROOT)
sys.path.insert(0, str(ROOT))

import openpyxl  # noqa: E402

import cba_engine as ce  # noqa: E402
import summarize_portfolio as sp  # noqa: E402
from extractors import load_project_folder, iter_project_files  # noqa: E402

SEED = 42
rnd = random.Random(SEED)
OUT = ROOT / "doc/data"
rows = list(csv.DictReader((OUT / "master_audit_matrix_v2.csv").open(encoding="utf-8-sig")))


def f(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def raw_folder(row) -> Path | None:
    base = ROOT / "data/raw" / row["Program Group"]
    target = row["โฟลเดอร์โครงการ"].strip()
    if not base.exists():
        return None
    for d in base.iterdir():
        if d.is_dir() and d.name.strip() == target:
            return d
    return None


def close(a, b, tol=0.011):
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    return abs(a - b) <= tol + 1e-4 * max(abs(a), abs(b))


# ---------------------------------------------------------------- A: Excel
outliers = [r for r in rows if r["BCR สุดโต่ง (>100)"] == "ใช่"]
pool = [r for r in rows if r["สถานะข้อมูล CBA"] == "Complete" and r not in outliers]
sample_a = outliers + rnd.sample(pool, 6)
excel_results = []
for r in sample_a:
    folder = raw_folder(r)
    res = {"rank": r["อันดับ"], "folder": r["โฟลเดอร์โครงการ"], "outlier": r in outliers, "status": "ok", "diffs": [], "raw_bcr_cells": []}
    if folder is None:
        res["status"] = "ไม่พบโฟลเดอร์ต้นฉบับ"
        excel_results.append(res)
        continue
    xlsx = [p for p in iter_project_files(folder) if p.suffix.lower() == ".xlsx"]
    if not xlsx:
        res["status"] = "ไม่พบ .xlsx"
        excel_results.append(res)
        continue
    best = max(xlsx, key=lambda p: ce.score_cba_file(p))
    res["xlsx"] = best.name
    try:
        an = ce.analyze_cba(best, group=r["กลุ่มโครงการ"] if r["กลุ่มโครงการ"] in ce.BENCHMARKS else "AppTech")
    except Exception as e:  # noqa: BLE001
        res["status"] = f"analyze_cba error: {type(e).__name__}: {e}"
        excel_results.append(res)
        continue
    p, rep, l1 = an["parsed"], an["parsed"]["reported"], an["level1"]
    checks = [
        ("ปีฐาน", p["excel_base_year"], f(r["ปีฐาน Excel"]), 0.5),
        ("Rep Ex-Post BCR", rep["ex_post_bcr"], f(r["Rep Ex-Post BCR"]), 0.011),
        ("Rep Ex-Ante BCR", rep["ex_ante_bcr"], f(r["Rep Ex-Ante BCR"]), 0.011),
        ("Rep Ex-Post NPV", rep["ex_post_npv"], f(r["Rep Ex-Post NPV"]), 1.0),
        ("L1 Ex-Post BCR", l1["Ex-Post"]["BCR"], f(r["L1 Ex-Post BCR"]), 0.011),
        ("L1 Ex-Ante BCR", l1["Ex-Ante"]["BCR"], f(r["L1 Ex-Ante BCR"]), 0.011),
        ("L1 Ex-Post NPV", l1["Ex-Post"]["NPV"], f(r["L1 Ex-Post NPV"]), 1.0),
        ("L1 Ex-Ante NPV", l1["Ex-Ante"]["NPV"], f(r["L1 Ex-Ante NPV"]), 1.0),
        ("จำนวนรายการต้นทุน", len(p["costs_items"]), f(r["จำนวนรายการต้นทุน"]), 0.5),
        ("จำนวนรายการผลประโยชน์", len(p["benefits_items"]), f(r["จำนวนรายการผลประโยชน์"]), 0.5),
    ]
    for name, eng, mat, tol in checks:
        e = float(eng) if eng is not None else None
        ok = (e is None and mat is None) or (e is not None and mat is not None and abs(e - mat) <= tol + 1e-4 * max(abs(e), abs(mat)))
        res["diffs"].append({"item": name, "engine_recalc": e, "matrix": mat, "match": bool(ok)})
    # raw cells for BCR rows (data_only) — ใช้ยืนยันค่าสุดโต่งจากต้นฉบับโดยตรง
    if r in outliers:
        wb = openpyxl.load_workbook(best, data_only=True, read_only=True)
        ws = wb[p["sheet_name"]]
        for ri, row in enumerate(ws.iter_rows(max_row=150, max_col=30, values_only=True), start=1):
            label = " ".join(str(c) for c in row[:5] if c is not None)
            if re.search(r"Benefit-Cost Ratio|\bBCR\b|Total Cost|Total Benefit|Net Present Value|\bNPV\b", label) and "Total Benefit - Total Cost" not in label:
                nums = [round(c, 2) for c in row[5:] if isinstance(c, (int, float)) and not isinstance(c, bool)]
                res["raw_bcr_cells"].append({"row": ri, "label": label[:70], "values": nums[:12]})
        wb.close()
    excel_results.append(res)

# ---------------------------------------------------------------- B: IP vs PPTX
by_tier: dict[str, list] = {}
for r in rows:
    if r["สถานะข้อมูล CBA"] == "Complete":
        by_tier.setdefault(r["Risk Tier"], []).append(r)
quota = {"Critical": 3, "High": 3, "Moderate": 3, "Low": 1}
sample_b = []
for t, k in quota.items():
    sample_b += rnd.sample(by_tier.get(t, []), min(k, len(by_tier.get(t, []))))

ABSENT = re.compile(r"ไม่ปรากฏ|ไม่มีระบุ|ไม่ระบุ|ไม่พบ")
KEYS = {
    "1.1": r"งบประมาณ|บาท",
    "1.2": r"ระยะเวลา|25\d\d\s*[-–]\s*25\d\d",
    "1.3": r"นักวิจัย|คณะผู้วิจัย|หัวหน้าโครงการ",
    "1.4": r"ภาคี|เครือข่าย",
    "1.5": r"องค์ความรู้|โครงการก่อนหน้า|ต่อยอด",
}
HOUSEHOLD = re.compile(r"\d[\d,\.]*\s*บาท\s*(/|ต่อ)?\s*(ครัวเรือน|เดือน|ปี|คน|ราย)|รายได้(สุทธิ)?[^\n]{0,40}\d[\d,\.]*\s*บาท")


def norm(s: str) -> str:
    return re.sub(r"[\s,]", "", s)


ip_results = []
for r in sample_b:
    folder = raw_folder(r)
    rep_path = ROOT / r["ไฟล์รายงาน"]
    res = {"rank": r["อันดับ"], "folder": r["โฟลเดอร์โครงการ"], "tier": r["Risk Tier"], "rows": [], "status": "ok"}
    if folder is None or not rep_path.exists():
        res["status"] = "ไม่พบไฟล์ต้นฉบับ/รายงาน"
        ip_results.append(res)
        continue
    data = load_project_folder(folder, include_xlsx=False)
    pptx_txt, extra_txt = data["pptx"], data["extra"]
    corpus = norm(pptx_txt + extra_txt)
    res["pptx_chars"], res["extra_chars"] = len(pptx_txt), len(extra_txt)
    text = rep_path.read_text(encoding="utf-8")
    m1 = re.search(r"##\s*ส่วนที่\s*1:[^\n]*\n(.*?)(?=\n---\s*\n##\s*ส่วนที่\s*2:|\n##\s*ส่วนที่\s*2:)", text, re.S)
    trows = sp.parse_markdown_table_rows(m1.group(1) if m1 else "")
    n_num = n_num_ok = n_absent = n_absent_miss = 0
    impact_rule = impact_llm = None
    for cols in trows:
        key = sp.map_ip_key(cols[0])
        if key in (None, "GROUP"):
            continue
        extracted = cols[1] if len(cols) > 1 else ""
        failed = sp.is_ip_row_failed(cols)
        nums = [n for n in re.findall(r"\d[\d,]*(?:\.\d+)?", extracted) if len(n.replace(",", "").replace(".", "")) >= 3]
        ok_nums = [n for n in nums if norm(n) in corpus]
        n_num += len(nums)
        n_num_ok += len(ok_nums)
        absent = bool(ABSENT.search(extracted))
        miss = False
        if absent and key in KEYS and re.search(KEYS[key], pptx_txt + extra_txt):
            miss = True
        n_absent += int(absent)
        n_absent_miss += int(miss)
        if key == "4":
            i = pptx_txt.find("Impact")
            window = pptx_txt[i : i + 1200] if i >= 0 else pptx_txt
            impact_rule = bool(HOUSEHOLD.search(window))
            impact_llm = failed
        res["rows"].append({"key": key, "llm_failed": failed, "numbers": len(nums), "numbers_grounded": len(ok_nums),
                            "absent_claim": absent, "possible_false_absent": miss, "extracted": extracted[:160]})
    res.update({"n_numbers": n_num, "n_numbers_grounded": n_num_ok, "n_absent_claims": n_absent,
                "n_possible_false_absent": n_absent_miss, "impact_rule_household_income": impact_rule,
                "impact_llm_failed": impact_llm, "pptx_excerpt": pptx_txt[:2500]})
    ip_results.append(res)

# ---------------------------------------------------------------- report
L = []
add = L.append
add("# รายงานสุ่มตรวจเทียบไฟล์ต้นฉบับ (Spot Check)")
add("")
add(f"- seed การสุ่ม: `{SEED}` (รันซ้ำได้ผลเดิม)")
add("- ส่วน A ตรวจแกน CBA เทียบ Excel ต้นฉบับ / ส่วน B ตรวจแกน IP เทียบ PPTX และเอกสารเสริมต้นฉบับ")
add("")
add("## A. ตรวจ CBA: คำนวณซ้ำจาก Excel ต้นฉบับเทียบกับเมทริกซ์")
add("")
tot = sum(len(x["diffs"]) for x in excel_results)
okc = sum(1 for x in excel_results for d in x["diffs"] if d["match"])
add(f"- โครงการที่ตรวจ: **{len(excel_results)}** (ติดธง BCR สุดโต่ง {len(outliers)} + สุ่ม 6)")
add(f"- ค่าที่เทียบทั้งหมด **{tot}** รายการ ตรงกัน **{okc}** ({(okc / tot * 100 if tot else 0):.1f}%)")
add("")
add("| อันดับ | โครงการ | สถานะ | ไม่ตรง |")
add("| :-: | :--- | :--- | :--- |")
for x in excel_results:
    bad = [f"{d['item']} (ต้นฉบับ={d['engine_recalc']}, เมทริกซ์={d['matrix']})" for d in x["diffs"] if not d["match"]]
    add(f"| {x['rank']} | {x['folder'][:46]}{' ⚑' if x['outlier'] else ''} | {x['status']} | {'; '.join(bad) or '—'} |")
add("")
add("⚑ = ติดธง BCR สุดโต่ง")
add("")
for x in excel_results:
    if x["raw_bcr_cells"]:
        add(f"### ค่าดิบจาก Excel (data_only) — อันดับ {x['rank']} {x['folder'][:50]}")
        add("")
        for c in x["raw_bcr_cells"][:8]:
            add(f"- แถว {c['row']}: {c['label']} → {c['values']}")
        add("")

add("## B. ตรวจ IP: เทียบข้อความที่ LLM ถอดความกับ PPTX/เอกสารเสริมต้นฉบับ")
add("")
add("| อันดับ | Tier | โครงการ | ตัวเลขที่ถอด | พบในต้นฉบับ | อ้าง 'ไม่ปรากฏ' | ต้นฉบับมีคำสำคัญ (อาจพลาด) | Impact: กฎ vs LLM |")
add("| :-: | :-: | :--- | :-: | :-: | :-: | :-: | :--- |")
G = [0, 0, 0, 0, 0, 0]
for x in ip_results:
    if x["status"] != "ok":
        add(f"| {x['rank']} | {x['tier']} | {x['folder'][:40]} | — | — | — | — | {x['status']} |")
        continue
    ag = "ตรงกัน" if x["impact_rule_household_income"] == x["impact_llm_failed"] else "ขัดแย้ง"
    ir = "พบรายได้ครัวเรือน" if x["impact_rule_household_income"] else "ไม่พบ"
    il = "ผิด" if x["impact_llm_failed"] else "ถูก"
    add(f"| {x['rank']} | {x['tier']} | {x['folder'][:40]} | {x['n_numbers']} | {x['n_numbers_grounded']} | {x['n_absent_claims']} | {x['n_possible_false_absent']} | กฎ={ir}, LLM={il} → {ag} |")
    G[0] += x["n_numbers"]; G[1] += x["n_numbers_grounded"]; G[2] += x["n_absent_claims"]; G[3] += x["n_possible_false_absent"]
    G[4] += int(ag == "ตรงกัน"); G[5] += 1
add("")
add("**สรุปรวม:**")
add("")
add(f"- ตัวเลขที่ LLM ถอดความและพบในต้นฉบับ: **{G[1]}/{G[0]}** ({(G[1] / G[0] * 100 if G[0] else 0):.1f}%) — ที่ไม่พบอาจเป็นการปัดเศษ/รวมยอด/ข้อความใน PPTX ที่เป็นรูปภาพ")
add(f"- แถวที่ LLM อ้างว่า 'ไม่ปรากฏ' แต่ต้นฉบับมีคำสำคัญของหัวข้อนั้น: **{G[3]}/{G[2]}** ({(G[3] / G[2] * 100 if G[2] else 0):.1f}%) → ต้องตรวจด้วยมืออ่านต่อ (คำสำคัญอาจอยู่ในบริบทอื่น)")
add(f"- ช่อง Impact: คำตัดสิน LLM ตรงกับกฎตัวเลขรายได้ครัวเรือน **{G[4]}/{G[5]}** โครงการ")
add("")
add("> ข้อจำกัด: การตรวจนี้เป็นกฎเชิงข้อความ (rule-based) ไม่ใช่การประเมินเชิงความหมายเต็มรูปแบบ ผลการอ่าน PPTX ด้วยมือเพิ่มเติมจะบันทึกต่อท้ายส่วนด้านล่าง")

(OUT / "spot_check_report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
(OUT / "spot_check_details.json").write_text(json.dumps({"excel": excel_results, "ip": ip_results}, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
print("\n".join(L))
