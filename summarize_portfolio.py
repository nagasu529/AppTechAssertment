#!/usr/bin/env python3
"""
summarize_portfolio.py
======================
รวบรวมและคัดกรองโครงการที่มีปัญหารุนแรงจากผลการตรวจสอบ Impact Pathway และ CBA
อ่านรายการจาก data/processed/batch_status.csv และพาร์สไฟล์ *_audit_report.md
ด้วย Regex/Python ล้วน (ไม่ใช้ LLM เดาตัวเลข)

ส่งออกผลลัพธ์ 4 ไฟล์ (3 ชุดรายงาน) ไว้ใน data/processed/reports/:
  1. master_audit_matrix.xlsx (3 ชีต: All_Projects, Critical_Cases, Error_Frequency_Summary)
     และ master_audit_matrix.csv (utf-8-sig)
  2. critical_projects_dossier.md (รายละเอียดเชิงลึกโครงการระดับ Critical หรือ Top 20)
  3. portfolio_stats_summary.md (สถิติภาพรวม ความถี่ปัญหา แยกตาม program_group และกลุ่มโครงการ)
"""

from __future__ import annotations

import csv
import html
import math
import re
import statistics
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

# =============================================================================
# Configuration & Benchmarks
# =============================================================================

BASE_DIR = Path(__file__).resolve().parent
BATCH_CSV = BASE_DIR / "data/processed/batch_status.csv"
OUT_DIR = BASE_DIR / "data/processed/reports"

BENCHMARKS = {
    "AppTech": {"ex_post_bcr": 3.0, "ex_ante_bcr": 15.0, "irr": 10.0},
    "Upscale": {"ex_post_bcr": 5.0, "ex_ante_bcr": 30.0, "irr": 100.0},
    "ศูนย์ถ่ายทอดเทคโนโลยี": {"ex_post_bcr": 1.5, "ex_ante_bcr": 4.0, "irr": 10.0},
}

IP_ITEMS = [
    ("1.1", "1.1 งบประมาณ"),
    ("1.2", "1.2 ระยะเวลา"),
    ("1.3", "1.3 นักวิจัย/สถาบัน"),
    ("1.4", "1.4 หน่วยงานภาคี"),
    ("1.5", "1.5 องค์ความรู้เดิม"),
    ("2.1", "2.1 เรียงลำดับ Output"),
    ("2.2", "2.2 ความจับต้องได้ Output"),
    ("3.1", "3.1 กลุ่ม Users"),
    ("3.2", "3.2 Changes (With vs Without)"),
    ("4", "4 Impact"),
    ("5", "5 Timeline"),
]
IP_LABELS = dict(IP_ITEMS)

CBA_CRITERIA_NAMES = {
    1: "ปีฐานและอัตราคิดลด",
    2: "กรอบระยะเวลาประเมิน",
    3: "ความครบถ้วนของต้นทุน",
    4: "จำนวนผู้ใช้ประโยชน์",
    5: "ปีเริ่มผลประโยชน์ & หน่วย",
    6: "Adoption Growth Rate",
    7: "Contribution (< 1)",
    8: "คู่เทียบ Counterfactual",
    9: "ความสอดคล้อง NPV & BCR",
    10: "เพดาน BCR & IRR ตามกลุ่ม",
}

RISK_TIER_ORDER = ["Critical", "High", "Moderate", "Low", "Incomplete-Data"]


# =============================================================================
# Helper Functions
# =============================================================================


def parse_number(text: str | None) -> float | None:
    """แปลงตัวเลขจากตาราง Markdown เป็น float อย่างปลอดภัย"""
    if not text:
        return None
    s = text.strip().replace(",", "").replace("%", "").replace("บาท", "").strip()
    if not s or s == "-" or "ไม่ระบุ" in s or "คำนวณไม่ได้" in s or "None" in s:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        return float(m.group(0))
    except ValueError:
        return None


def fmt_num(val: float | None, decimals: int = 2, suffix: str = "") -> str:
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return "-"
    return f"{val:,.{decimals}f}{suffix}"


def fmt_baht(val: float | None) -> str:
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return "-"
    return f"{val:,.0f}"


def clean_inline(text: str) -> str:
    """ลบขึ้นบรรทัดใหม่และช่องว่างซ้ำซ้อนเพื่อให้แสดงในตาราง/CSV ได้สวยงาม"""
    return re.sub(r"\s+", " ", (text or "").replace("\r", " ").replace("\n", " ")).strip()


def normalize_group(group_raw: str) -> str:
    g = (group_raw or "").strip()
    if "Upscale" in g or "upscale" in g.lower():
        return "Upscale"
    if "ศูนย์ถ่ายทอด" in g:
        return "ศูนย์ถ่ายทอดเทคโนโลยี"
    if "AppTech" in g or "apptech" in g.lower():
        return "AppTech"
    return g or "ไม่ระบุ"


def extract_status_emoji(status_text: str) -> str:
    if "❌" in status_text:
        return "❌"
    if "⚠️" in status_text or "⚠" in status_text:
        return "⚠️"
    if "✅" in status_text:
        return "✅"
    return "-"


# =============================================================================
# Section 1 Parser: Impact Pathway (11 Sub-items)
# =============================================================================


def map_ip_key(label: str) -> str | None:
    lb = clean_inline(label).replace("*", "")
    if not lb:
        return None
    if lb.startswith("รวม") or lb == "รวม":
        return None
    if "กลุ่มโครงการ" in lb:
        return "GROUP"
    # ใช้คำสำคัญภาษาไทยเป็นหลักเพื่อรองรับกรณี LLM รันเลขข้อย่อยเพี้ยน
    if "ระยะเวลา" in lb:
        return "1.2"
    if "งบประมาณ" in lb:
        return "1.1"
    if "นักวิจัย" in lb or "คณะผู้วิจัย" in lb:
        return "1.3"
    if "ภาคี" in lb:
        return "1.4"
    if "องค์ความรู้เดิม" in lb:
        return "1.5"
    if "เรียงลำดับ" in lb or "จัดเรียงลำดับ" in lb:
        return "2.1"
    if "จับต้องได้" in lb:
        return "2.2"
    if "Users" in lb or "ผู้ใช้ประโยชน์" in lb or "กลุ่มผู้ใช้" in lb:
        return "3.1"
    if "Changes" in lb or "เปลี่ยนแปลง" in lb or "With vs" in lb:
        return "3.2"
    if "Impact" in lb or "ผลกระทบ" in lb or "ด้านสังคม" in lb or "ด้านสิ่งแวดล้อม" in lb or "ด้านเศรษฐกิจ" in lb:
        return "4"
    if "Timeline" in lb or "เส้นเวลา" in lb:
        return "5"
    m = re.match(r"^(\d+(?:\.\d+)?)", lb)
    if m:
        code = m.group(1)
        if code in IP_LABELS:
            return code
        if code.startswith("4."):
            return "4"
    return None


def parse_markdown_table_rows(section_text: str) -> list[list[str]]:
    """พาร์สแถวตาราง Markdown โดยรวมแถวที่ถูกตัดขึ้นบรรทัดใหม่ภายในเซลล์"""
    lines = section_text.splitlines()
    raw_rows: list[str] = []
    in_table = False

    for ln in lines:
        s = ln.strip()
        if s.startswith("|"):
            in_table = True
            raw_rows.append(s)
        elif in_table:
            if not s or s.startswith("**หมายเหตุ") or s.startswith("#") or s.startswith("---"):
                in_table = False
            else:
                # แถวต่อเนื่องภายในเซลล์
                raw_rows[-1] = raw_rows[-1] + " " + s

    # รวมแถวที่แตกกลางทาง (จำนวน pipe น้อยกว่า 5 และไม่ได้ขึ้นต้นด้วยรหัสหัวข้อใหม่)
    merged: list[str] = []
    for row in raw_rows:
        if re.match(r"^\|\s*[-: ]+\|", row):
            merged.append(row)
            continue
        is_new_row_start = bool(
            re.match(r"^\|\s*(\*\*)?(หัวข้อ|กลุ่มโครงการ|\d+(\.\d+)?\b)", row)
        )
        if (
            merged
            and not re.match(r"^\|\s*[-: ]+\|", merged[-1])
            and merged[-1].count("|") < 5
            and not is_new_row_start
        ):
            merged[-1] = merged[-1] + " " + row
        else:
            merged.append(row)

    parsed: list[list[str]] = []
    for ml in merged:
        if re.match(r"^\|\s*[-: ]+\|", ml):
            continue
        if "หัวข้อ" in ml and ("เกณฑ์มาตรฐาน" in ml or "ผลการประเมิน" in ml):
            continue
        cols = [clean_inline(c) for c in ml.strip("|").split("|")]
        if cols:
            parsed.append(cols)
    return parsed


def is_ip_row_failed(cols: list[str]) -> bool:
    """ตรวจสอบว่าแถว Impact Pathway ถูกประเมินว่าผิด/ไม่เห็นด้วยหรือไม่ (รองรับการสลับคอลัมน์ของ LLM)"""
    col1 = cols[1] if len(cols) > 1 else ""
    col2 = cols[2] if len(cols) > 2 else ""
    col3 = cols[3] if len(cols) > 3 else ""
    col4 = cols[4] if len(cols) > 4 else ""

    fail_tokens = [
        "ไม่เห็นด้วย",
        "ไม่ถูกต้อง",
        "ผิด",
        "ไม่สามารถประเมินได้",
        "ขาดไฟล์",
        "ไม่ครบ",
        "นำตัวเลขรายได้ระดับรายบุคคล",
    ]
    if any(tok in col3 for tok in fail_tokens):
        return True
    if col2 in {"ผิด", "ไม่ถูกต้อง", "ไม่ถูกต้อง/ไม่เห็นด้วย", "ขาด", "ไม่ครบ"}:
        return True
    if any(tok in col2 for tok in ["ไม่ถูกต้อง", "ไม่เห็นด้วย"]) and not any(
        ok in col3 for ok in ["ถูก", "เห็นด้วย", "ใช่", "ตรงตามเกณฑ์"]
    ):
        return True
    if "ไม่สามารถประเมินได้" in col1 or "ขาดไฟล์ PPTX" in col1:
        return True
    if col3 == "-" and any(tok in col4 for tok in ["ควรระบุ", "ไม่ควรนำตัวเลขรายได้"]):
        return True
    return False


def parse_section1_ip(section_text: str, run_status: str, has_pptx: str = "มี") -> dict[str, Any]:
    rows = parse_markdown_table_rows(section_text)
    item_status: dict[str, bool] = {}  # True = Failed, False = Passed
    item_extracted: dict[str, str] = {}
    item_reasons: dict[str, str] = {}
    group_row_failed = False

    for cols in rows:
        key = map_ip_key(cols[0])
        if key is None:
            continue
        extracted = cols[1] if len(cols) > 1 else ""
        reason = cols[4] if len(cols) > 4 else ""
        failed = is_ip_row_failed(cols)

        if key == "GROUP":
            group_row_failed = failed
            continue

        # หากมีแถวย่อยซ้ำ (เช่น 4.2/4.3) ถ้าอันใดอันหนึ่งผิดให้ถือว่าข้อย่อยนั้นมีปัญหา
        prev_fail = item_status.get(key, False)
        item_status[key] = prev_fail or failed
        if extracted:
            prev_ext = item_extracted.get(key, "")
            item_extracted[key] = (prev_ext + " ; " + extracted).strip(" ;") if prev_ext else extracted
        if failed and reason and reason != "-":
            prev_r = item_reasons.get(key, "")
            if reason not in prev_r:
                item_reasons[key] = (prev_r + " ; " + reason).strip(" ;") if prev_r else reason

    failed_keys = [k for k, _ in IP_ITEMS if item_status.get(k, False)]
    failed_labels = [IP_LABELS[k] for k in failed_keys]

    missing_pptx = (has_pptx.strip() == "ขาด") or (run_status == "PARTIAL")

    return {
        "ip_parsed_rows": len(item_status),
        "ip_group_row_failed": group_row_failed,
        "ip_missing_pptx": missing_pptx,
        "ip_fail_count": len(failed_keys),
        "ip_failed_keys": failed_keys,
        "ip_failed_items": ", ".join(failed_labels) if failed_labels else "-",
        "ip_item_status": item_status,
        "ip_item_extracted": item_extracted,
        "ip_item_reasons": item_reasons,
    }


# =============================================================================
# Section 2 Parser: Python CBA Extraction, Comparison Table & Criteria 1-10
# =============================================================================


def parse_section2_cba(section_text: str, group: str) -> dict[str, Any]:
    res: dict[str, Any] = {
        "excel_base_year": None,
        "n_cost_items": 0,
        "cost_years": [],
        "total_cost_baht": 0.0,
        "has_prior_year_cost": False,
        "has_partner_cost": False,
        "cost_summary": "",
        "n_benefit_items": 0,
        "benefit_titles": [],
        "contributions": [],
        "max_contribution": None,
        "max_adoption_growth_pct": None,
        "is_adoption_constant": False,
        "n_missing_without": 0,
        "unit_month_year_item_count": 0,
        "unit_month_year_flag": False,
        "benefit_start_year": None,
        # Comparison table
        "rep_ex_post_period": "",
        "rep_ex_post_npv": None,
        "rep_ex_post_bcr": None,
        "rep_ex_post_irr": None,
        "rep_ex_ante_period": "",
        "rep_ex_ante_npv": None,
        "rep_ex_ante_bcr": None,
        "rep_ex_ante_irr": None,
        "l1_ex_post_period": "",
        "l1_ex_post_npv": None,
        "l1_ex_post_bcr": None,
        "l1_ex_post_irr": None,
        "l1_ex_ante_period": "",
        "l1_ex_ante_npv": None,
        "l1_ex_ante_bcr": None,
        "l1_ex_ante_irr": None,
        "l2a_ex_post_npv": None,
        "l2a_ex_post_bcr": None,
        "l2a_ex_ante_npv": None,
        "l2a_ex_ante_bcr": None,
        "l2b_ex_post_period": "",
        "l2b_ex_post_npv": None,
        "l2b_ex_post_bcr": None,
        "l2b_ex_post_irr": None,
        "l2b_ex_ante_period": "",
        "l2b_ex_ante_npv": None,
        "l2b_ex_ante_bcr": None,
        "l2b_ex_ante_irr": None,
        # Derived metrics
        "ex_ante_bcr_drop_pct": None,
        "l1_to_l2b_ex_ante_bcr_drop_pct": None,
        "ex_post_bcr_drop_pct": None,
        "ex_post_sign_flip": False,
        "ex_ante_sign_flip": False,
        "rep_vs_l1_mismatch": False,
        "rep_vs_l1_mismatch_note": "",
        # Level 2 adjustments
        "level2_adjustments": [],
        # Criteria 1-10
        "cba_criteria": {},
        "cba_criteria_emoji": {},
        "cba_criteria_detected": {},
        "cba_fail_count": 0,
        "cba_failed_nums": [],
        "cba_failed_items": "-",
        # Q2 period check details
        "q2_req_ex_post": "",
        "q2_req_ex_ante": "",
        "q2_file_ex_post": "",
        "q2_file_ex_ante": "",
        "q2_period_mismatch": False,
        # Q10 ceiling details
        "q10_exceeds_bcr_ceiling": False,
        "q10_exceeds_irr_ceiling": False,
        "q10_irr_uncomputable": False,
        "q10_bcr_overclaim_ratio": None,
    }

    # 1) Cost items block
    m_cost_cnt = re.search(r"รายการต้นทุนที่มีค่าจริง\s*\((\d+)\s*รายการ\)", section_text)
    if m_cost_cnt:
        res["n_cost_items"] = int(m_cost_cnt.group(1))

    m_cost_block = re.search(
        r"รายการต้นทุนที่มีค่าจริง[^\n]*\n(.*?)(?=\n-\s*\*\*รายการผลประโยชน์ที่มีค่าจริง|\n###)",
        section_text,
        re.S,
    )
    cost_years_set: set[int] = set()
    total_cost = 0.0
    cost_lines_clean: list[str] = []
    if m_cost_block:
        for ln in m_cost_block.group(1).splitlines():
            s = ln.strip()
            if not s.startswith("-") or "ไม่พบรายการต้นทุน" in s:
                continue
            cost_lines_clean.append(s.lstrip("- ").strip())
            if any(kw in s for kw in ["ภาคี", "สมทบ", "ร่วมจากผู้ประกอบการ", "FF", "วช.", "คูปอง", "มหาวิทยาลัย"]):
                res["has_partner_cost"] = True
            for ym in re.finditer(r"ปี\s*(25\d{2})\s*=\s*([\d,]+(?:\.\d+)?)\s*บาท", s):
                yr = int(ym.group(1))
                amt = float(ym.group(2).replace(",", ""))
                cost_years_set.add(yr)
                total_cost += amt
    res["cost_years"] = sorted(cost_years_set)
    res["total_cost_baht"] = round(total_cost, 2)
    res["has_prior_year_cost"] = any(y < 2568 for y in cost_years_set)
    res["cost_summary"] = " | ".join(cost_lines_clean[:4])

    # 2) Benefit items block
    m_ben_cnt = re.search(r"รายการผลประโยชน์ที่มีค่าจริง\s*\((\d+)\s*รายการ", section_text)
    if m_ben_cnt:
        res["n_benefit_items"] = int(m_ben_cnt.group(1))

    m_ben_block = re.search(
        r"รายการผลประโยชน์ที่มีค่าจริง[^\n]*\n(.*?)(?=\n###\s*ตารางเปรียบเทียบ)",
        section_text,
        re.S,
    )
    if m_ben_block:
        for ln in m_ben_block.group(1).splitlines():
            s = ln.strip()
            if not s.startswith("- **รายการที่"):
                continue
            tm = re.search(r"\*\*รายการที่\s*\d+:\*\*\s*(.*?)\s*\|\s*Contribution", s)
            if tm:
                res["benefit_titles"].append(tm.group(1).strip())
            cm = re.search(r"Contribution\s*=\s*`([^`]+)`", s)
            if cm:
                cv = parse_number(cm.group(1))
                if cv is not None:
                    res["contributions"].append(cv)
            if "คงที่หรือไม่: `คงที่`" in s:
                res["is_adoption_constant"] = True
            if "มีคู่เทียบ Without: `ไม่มี`" in s:
                res["n_missing_without"] += 1
            if "หน่วยระบุต่อเดือนแต่ผลสุทธิระบุต่อปี" in s:
                res["unit_month_year_item_count"] += 1
    if res["contributions"]:
        res["max_contribution"] = max(res["contributions"])

    # 3) Comparison Table (Reported, Level 1, Level 2A, Level 2B)
    m_by = re.search(r"ปีฐานในไฟล์:\s*(\d{4}|None)", section_text)
    if m_by and m_by.group(1).isdigit():
        res["excel_base_year"] = int(m_by.group(1))

    row_map = {
        "ค่าที่โครงการรายงานใน Excel": "rep",
        "ระดับ 1: Re-calc": "l1",
        "ระดับ 2A: ปรับเกณฑ์": "l2a",
        "ระดับ 2B: ปรับเกณฑ์เข้ม": "l2b",
    }
    comp_pattern = re.compile(
        r"^\|\s*\*\*(ค่าที่โครงการรายงานใน Excel|ระดับ 1: Re-calc|ระดับ 2A: ปรับเกณฑ์|ระดับ 2B: ปรับเกณฑ์เข้ม)\*\*[^|]*\|"
        r"([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)\|([^|]+)\|",
        re.M,
    )
    for m in comp_pattern.finditer(section_text):
        prefix = row_map[m.group(1)]
        if prefix in ("rep", "l1", "l2b"):
            res[f"{prefix}_ex_post_period"] = m.group(2).strip()
            res[f"{prefix}_ex_post_npv"] = parse_number(m.group(3))
            res[f"{prefix}_ex_post_bcr"] = parse_number(m.group(4))
            res[f"{prefix}_ex_post_irr"] = parse_number(m.group(5))
            res[f"{prefix}_ex_ante_period"] = m.group(6).strip()
            res[f"{prefix}_ex_ante_npv"] = parse_number(m.group(7))
            res[f"{prefix}_ex_ante_bcr"] = parse_number(m.group(8))
            res[f"{prefix}_ex_ante_irr"] = parse_number(m.group(9))
        else:
            res["l2a_ex_post_npv"] = parse_number(m.group(3))
            res["l2a_ex_post_bcr"] = parse_number(m.group(4))
            res["l2a_ex_ante_npv"] = parse_number(m.group(7))
            res["l2a_ex_ante_bcr"] = parse_number(m.group(8))

    # Derived CBA comparison metrics
    rep_ea_bcr = res["rep_ex_ante_bcr"]
    l1_ea_bcr = res["l1_ex_ante_bcr"]
    l2b_ea_bcr = res["l2b_ex_ante_bcr"]
    rep_ep_bcr = res["rep_ex_post_bcr"]
    l1_ep_bcr = res["l1_ex_post_bcr"]
    l2b_ep_bcr = res["l2b_ex_post_bcr"]

    # ค่าที่รายงานใน Excel เป็น 0/ว่าง ขณะที่ Re-calc ได้ค่า > 0 -> สูตรใน Excel ไม่มีค่า cache (ไม่ใช่ความผิดของผู้เขียน)
    res["reported_cache_missing"] = bool(
        (l1_ea_bcr is not None and l1_ea_bcr > 0.05 and (rep_ea_bcr is None or rep_ea_bcr < 0.05))
        or (l1_ep_bcr is not None and l1_ep_bcr > 0.05 and (rep_ep_bcr is None or rep_ep_bcr < 0.05))
    )
    # BCR สุดโต่ง (> 100) สงสัยหน่วยผิด/สูตรผิด
    res["bcr_outlier"] = any(
        v is not None and v > 100.0
        for v in (rep_ea_bcr, l1_ea_bcr, rep_ep_bcr, l1_ep_bcr, l2b_ea_bcr, l2b_ep_bcr)
    )

    # Drop% : ใช้ Reported เป็นฐานเมื่อ >= 0.05 มิฉะนั้นใช้ Level 1 ; เก็บค่าดิบ และตัดค่าใช้งานที่ [-100, 100]
    drop_raw = None
    if rep_ea_bcr is not None and rep_ea_bcr >= 0.05 and l2b_ea_bcr is not None:
        drop_raw = (rep_ea_bcr - l2b_ea_bcr) / rep_ea_bcr * 100.0
    elif l1_ea_bcr is not None and l1_ea_bcr >= 0.05 and l2b_ea_bcr is not None:
        drop_raw = (l1_ea_bcr - l2b_ea_bcr) / l1_ea_bcr * 100.0
    res["ex_ante_bcr_drop_raw"] = round(drop_raw, 2) if drop_raw is not None else None
    if drop_raw is not None:
        res["ex_ante_bcr_drop_pct"] = round(max(-100.0, min(100.0, drop_raw)), 2)

    if l1_ea_bcr is not None and l1_ea_bcr > 0.01 and l2b_ea_bcr is not None:
        res["l1_to_l2b_ex_ante_bcr_drop_pct"] = round((l1_ea_bcr - l2b_ea_bcr) / l1_ea_bcr * 100.0, 2)

    if rep_ep_bcr is not None and rep_ep_bcr > 0.01 and l2b_ep_bcr is not None:
        res["ex_post_bcr_drop_pct"] = round((rep_ep_bcr - l2b_ep_bcr) / rep_ep_bcr * 100.0, 2)

    # Ex-Post sign flip (+ -> -)
    rep_ep_npv = res["rep_ex_post_npv"]
    l1_ep_npv = res["l1_ex_post_npv"]
    l2b_ep_npv = res["l2b_ex_post_npv"]
    if l2b_ep_npv is not None and l2b_ep_npv < 0:
        if (rep_ep_npv is not None and rep_ep_npv > 0) or (l1_ep_npv is not None and l1_ep_npv > 0):
            res["ex_post_sign_flip"] = True

    rep_ea_npv = res["rep_ex_ante_npv"]
    l1_ea_npv = res["l1_ex_ante_npv"]
    l2b_ea_npv = res["l2b_ex_ante_npv"]
    if l2b_ea_npv is not None and l2b_ea_npv < 0:
        if (rep_ea_npv is not None and rep_ea_npv > 0) or (l1_ea_npv is not None and l1_ea_npv > 0):
            res["ex_ante_sign_flip"] = True

    # Reported vs Level 1 discrepancy check (formula / referencing error in Excel)
    mismatch_notes: list[str] = []
    if l1_ea_bcr is not None and l1_ea_bcr > 0.05:
        if rep_ea_bcr is not None and rep_ea_bcr >= 0.05:
            rel_diff = abs(rep_ea_bcr - l1_ea_bcr) / max(abs(l1_ea_bcr), 0.05)
            if rel_diff >= 0.20:
                mismatch_notes.append(
                    f"Ex-Ante BCR รายงาน {fmt_num(rep_ea_bcr)} ต่างจาก Re-calc {fmt_num(l1_ea_bcr)} ({rel_diff*100:.0f}%)"
                )
    if l1_ep_bcr is not None and l1_ep_bcr > 0.05 and rep_ep_bcr is not None and rep_ep_bcr >= 0.05:
        rel_diff_ep = abs(rep_ep_bcr - l1_ep_bcr) / max(abs(l1_ep_bcr), 0.05)
        if rel_diff_ep >= 0.25:
            mismatch_notes.append(
                f"Ex-Post BCR รายงาน {fmt_num(rep_ep_bcr)} ต่างจาก Re-calc {fmt_num(l1_ep_bcr)} ({rel_diff_ep*100:.0f}%)"
            )
    if mismatch_notes:
        res["rep_vs_l1_mismatch"] = True
        res["rep_vs_l1_mismatch_note"] = "; ".join(mismatch_notes)

    # 4) Level 2 adjustments
    m_adj = re.search(
        r"\*\*สมมติฐานที่ระบบปรับแก้ในระดับ 2:\*\*\s*\n(.*?)(?=\n###\s*ผลตรวจเกณฑ์ CBA)",
        section_text,
        re.S,
    )
    if m_adj:
        for ln in m_adj.group(1).splitlines():
            s = ln.strip()
            if s.startswith("-") and "ไม่พบสมมติฐานที่ต้องปรับแก้" not in s:
                res["level2_adjustments"].append(s.lstrip("- ").strip())

    # 5) Criteria 1-10 table
    chk_pattern = re.compile(
        r"^\|\s*(\d+)\s*\|\s*([^|]+)\|\s*([^|]+)\|\s*([^|]+)\|\s*([^|]+)\|",
        re.M,
    )
    failed_nums: list[int] = []
    for m in chk_pattern.finditer(section_text):
        idx = int(m.group(1))
        if not (1 <= idx <= 10):
            continue
        detected = m.group(3).strip()
        status_txt = m.group(5).strip()
        emoji = extract_status_emoji(status_txt)
        res["cba_criteria"][idx] = status_txt
        res["cba_criteria_emoji"][idx] = emoji
        res["cba_criteria_detected"][idx] = detected
        if emoji == "❌":
            failed_nums.append(idx)

        if idx == 2:
            pm = re.search(
                r"ควรใช้ Ex-Post `([^`]+)` / Ex-Ante `([^`]+)` \(ในไฟล์ระบุ `([^`]+)` / `([^`]+)`\)",
                detected,
            )
            if pm:
                req_ep, req_ea, file_ep, file_ea = pm.groups()
                res["q2_req_ex_post"] = req_ep
                res["q2_req_ex_ante"] = req_ea
                res["q2_file_ex_post"] = file_ep
                res["q2_file_ex_ante"] = file_ea
                f_ep_norm = file_ep.replace("พ.ศ.", "").replace(" ", "").replace("–", "-")
                f_ea_norm = file_ea.replace("พ.ศ.", "").replace(" ", "").replace("–", "-")
                if f_ep_norm != req_ep or f_ea_norm != req_ea:
                    res["q2_period_mismatch"] = True

        elif idx == 5:
            bm = re.search(r"ผลประโยชน์เริ่มปี\s*`([^`]+)`", detected)
            if bm and bm.group(1).isdigit():
                res["benefit_start_year"] = int(bm.group(1))
            if "ข้อสังเกตหน่วยเดือน/ปี: `พบ`" in detected:
                res["unit_month_year_flag"] = True

        elif idx == 6:
            gm = re.search(r"สูงสุด\s*`(-?[\d.,]+)%/ปี`", detected)
            if gm:
                res["max_adoption_growth_pct"] = parse_number(gm.group(1))
            if "คงที่: `ใช่`" in detected:
                res["is_adoption_constant"] = True

    if res["unit_month_year_item_count"] > 0:
        res["unit_month_year_flag"] = True

    res["cba_fail_count"] = len(failed_nums)
    res["cba_failed_nums"] = sorted(failed_nums)
    res["cba_failed_items"] = (
        ", ".join(f"ข้อ {n} ({CBA_CRITERIA_NAMES[n]})" for n in sorted(failed_nums))
        if failed_nums
        else "-"
    )

    # Q10 detailed ceiling check against group benchmark
    bm_key = group if group in BENCHMARKS else "AppTech"
    bm = BENCHMARKS[bm_key]
    ep_bcr = res["l1_ex_post_bcr"]
    ea_bcr = res["l1_ex_ante_bcr"]
    ea_irr = res["l1_ex_ante_irr"]
    if (ep_bcr is not None and ep_bcr >= bm["ex_post_bcr"]) or (
        ea_bcr is not None and ea_bcr >= bm["ex_ante_bcr"]
    ):
        res["q10_exceeds_bcr_ceiling"] = True
    if ea_irr is None:
        res["q10_irr_uncomputable"] = True
    elif ea_irr >= bm["irr"]:
        res["q10_exceeds_irr_ceiling"] = True

    ratios = []
    if ep_bcr is not None and ep_bcr > 0:
        ratios.append(ep_bcr / bm["ex_post_bcr"])
    if ea_bcr is not None and ea_bcr > 0:
        ratios.append(ea_bcr / bm["ex_ante_bcr"])
    if ratios:
        res["q10_bcr_overclaim_ratio"] = round(max(ratios), 2)

    return res


# =============================================================================
# Section 3 Parser: Red Flags & Cross-check Commentary
# =============================================================================


def parse_section3_review(section_text: str) -> dict[str, Any]:
    """ดึงสถานะ, Top 3 Red Flags และความเห็น Cross-check จากส่วนที่ 3"""
    badge = ""
    bm = re.search(r"([🟢🟡🔴]\s*[^\n|*]+)", section_text)
    if bm:
        badge = clean_inline(bm.group(1)).rstrip(".")

    # 1) Top 3 Red Flags
    red_flags: list[str] = []
    rf_block = re.search(
        r"(?:\*\*Top\s*3\s*Red\s*Flags?:?\*\*|\*\*Red\s*Flags?:?\*\*|###\s*สรุปสถานะและ\s*Red\s*Flags?)(.*?)(?=\n###|\n\*\*ความเห็น|\n\*\*Cross-check|\Z)",
        section_text,
        re.S | re.I,
    )
    if rf_block:
        blk = rf_block.group(1)
        for ln in blk.splitlines():
            s = ln.strip()
            if not s or s.startswith("**สถานะ") or s.startswith("1. **สถานะ"):
                continue
            if re.match(r"^(\d+\.|[-*•])\s+", s):
                # กรองรายการที่บอกว่าถูกต้อง/ไม่มี Red Flag
                if any(ok in s for ok in [": ถูก", ": ไม่มี", "ถูกต้อง"]):
                    if not any(bad in s for bad in ["ผิด", "ไม่ควร", "ควร", "ขาด", "ไม่สอดคล้อง", "ไม่ถูกต้อง", "ไม่เห็นด้วย"]):
                        continue
                item = re.sub(r"^(\d+\.|[-*•])\s+", "", s).replace("**", "").strip()
                if item and len(item) > 5:
                    red_flags.append(clean_inline(item))

    # 2) Cross-check commentary from Section 3
    cc_notes: list[str] = []
    cc_block = re.search(
        r"(?:###\s*ความเห็น(?:ตรวจชนข้ามไฟล์|Cross-check)[^\n]*\n)(.*?)(?=\n###\s*ชุดข้อความ|\n###\s*สรุป|\Z)",
        section_text,
        re.S | re.I,
    )
    if cc_block:
        blk = cc_block.group(1)
        # ดึงย่อหน้าหรือ bullet ที่มีความเห็นจริง (ข้ามหัวข้อที่บอกว่า "ไม่มี")
        for ln in blk.splitlines():
            s = clean_inline(ln).replace("**", "")
            if not s or s.startswith("|") or s.endswith("ไม่มี"):
                continue
            if any(
                kw in s
                for kw in [
                    "Cross-check",
                    "ความเห็น:",
                    "ข้อ 2",
                    "ข้อ 3",
                    "ข้อ 4",
                    "ไม่สอดคล้อง",
                    "ไม่ครบ",
                    "ขาด",
                    "ควรระบุ",
                    "ควรตรวจ",
                    "ไม่เหมาะสม",
                    "ต่างกัน",
                ]
            ):
                cc_notes.append(s)

    # หาก Section 3 ไม่มีบล็อก Red Flag/Cross-check ชัดเจน แต่มีหัวข้อ "แนวทางการปรับปรุง" หรือ "คำแนะนำ"
    if not red_flags:
        adv_block = re.search(
            r"(?:####?\s*แนวทางการปรับปรุง|###\s*คำแนะนำ|\*\*แนวทางการปรับปรุง:\*\*)(.*?)(?=\n###|\Z)",
            section_text,
            re.S,
        )
        if adv_block:
            for ln in adv_block.group(1).splitlines():
                s = ln.strip()
                if re.match(r"^(\d+\.|[-*•])\s+", s):
                    item = re.sub(r"^(\d+\.|[-*•])\s+", "", s).replace("**", "").strip()
                    if item and len(item) > 8:
                        red_flags.append(clean_inline(item))

    return {
        "s3_badge": badge,
        "s3_has_explicit_redflags": bool(rf_block and red_flags),
        "s3_has_explicit_crosscheck": bool(cc_block and cc_notes),
        "s3_top3_red_flags": " ; ".join(red_flags[:3]) if red_flags else "-",
        "s3_red_flags_list": red_flags[:3],
        "s3_crosscheck_notes": " ; ".join(cc_notes[:6]) if cc_notes else "-",
        "s3_crosscheck_list": cc_notes[:6],
    }


# =============================================================================
# Cross-check (IP vs CBA) & Imbalance Diagnostics (Deterministic)
# =============================================================================


def extract_ip_budget_info(ip_1_1_text: str) -> dict[str, Any]:
    """ถอดตัวเลขงบประมาณและปีจากช่อง 1.1 ของ Impact Pathway"""
    txt = ip_1_1_text or ""
    # จับตัวเลขที่เป็นจำนวนเงิน (>= 10,000 บาท หรือมีคำว่า บาท / ล้าน)
    amounts: list[float] = []
    for m in re.finditer(r"(\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)\s*(ล้าน)?\s*บาท", txt):
        raw_num = float(m.group(1).replace(",", ""))
        if m.group(2):
            raw_num *= 1_000_000
        if raw_num >= 1000:
            amounts.append(raw_num)

    years = sorted({int(y) for y in re.findall(r"\b(256\d)\b", txt)})
    has_prior_year = any(y < 2568 for y in years)
    mentions_partner = bool(
        re.search(r"(สมทบ|ภาคี|ร่วมทุน|In-cash|In-kind)", txt, re.I)
        and not re.search(r"งบสมทบ(?:ภาคี)?\s*:\s*(ไม่มี|ไม่ระบุ|ไม่ปรากฏ|-|0\b)", txt)
    )
    return {
        "ip_budget_amounts": amounts,
        "ip_budget_sum": round(sum(amounts), 2) if amounts else None,
        "ip_budget_years": years,
        "ip_mentions_prior_year": has_prior_year,
        "ip_mentions_partner": mentions_partner,
    }


def analyze_crosscheck_and_imbalance(
    meta: dict[str, Any],
    ip: dict[str, Any],
    cba: dict[str, Any],
    s3: dict[str, Any],
) -> dict[str, Any]:
    """วิเคราะห์ความขัดแย้ง Cross-check ข้อ 2-4 และความไม่สมดุลระหว่างงบ/กลุ่มโครงการกับผลลัพธ์"""
    conflicts: list[str] = []

    # --- Cross-check ข้อ 2: กรอบระยะเวลา (IP vs CBA) ---
    cc2_flag = False
    cc2_reasons: list[str] = []
    if cba["q2_period_mismatch"]:
        cc2_flag = True
        cc2_reasons.append(
            f"กรอบเวลาใน Excel ({cba['q2_file_ex_post']} / {cba['q2_file_ex_ante']}) "
            f"ไม่ตรงตามปีงบจริง ({cba['q2_req_ex_post']} / {cba['q2_req_ex_ante']})"
        )
    if ip["ip_item_status"].get("1.2", False) or ip["ip_item_status"].get("5", False):
        cc2_flag = True
        bad_parts = []
        if ip["ip_item_status"].get("1.2", False):
            bad_parts.append("1.2 ระยะเวลา")
        if ip["ip_item_status"].get("5", False):
            bad_parts.append("5 Timeline")
        cc2_reasons.append(f"IP ผิดหัวข้อ {', '.join(bad_parts)}")
    if cc2_flag:
        conflicts.append(f"CC2(กรอบเวลา): {'; '.join(cc2_reasons)}")

    # --- Cross-check ข้อ 3: ความครบถ้วนของต้นทุน (IP 1.1 vs CBA Excel) ---
    cc3_flag = False
    cc3_reasons: list[str] = []
    ip_b = extract_ip_budget_info(ip["ip_item_extracted"].get("1.1", ""))
    excel_cost = cba["total_cost_baht"]

    if cba["n_cost_items"] == 0 or excel_cost <= 0:
        cc3_flag = True
        cc3_reasons.append("ไม่พบรายการต้นทุนที่มีค่า > 0 ใน Excel")
    else:
        if ip_b["ip_mentions_prior_year"] and not cba["has_prior_year_cost"]:
            cc3_flag = True
            cc3_reasons.append(f"IP 1.1 ระบุงบปีก่อน 2568 ({ip_b['ip_budget_years']}) แต่ Excel ไม่มีต้นทุนก่อนปี 2568")
        if cba["has_prior_year_cost"] and not ip_b["ip_mentions_prior_year"] and not ip["ip_missing_pptx"]:
            cc3_flag = True
            cc3_reasons.append(f"Excel มีต้นทุนปีก่อน 2568 ({[y for y in cba['cost_years'] if y < 2568]}) แต่ IP 1.1 ไม่ระบุปีก่อนหน้า")
        if ip_b["ip_mentions_partner"] and not cba["has_partner_cost"] and cba["n_cost_items"] <= 1:
            cc3_flag = True
            cc3_reasons.append("IP 1.1 ระบุงบสมทบภาคี แต่ Excel มีต้นทุนเพียง 1 รายการ (ไม่มีรายการภาคี)")
        if ip_b["ip_budget_sum"] and ip_b["ip_budget_sum"] > 0:
            diff_ratio = abs(ip_b["ip_budget_sum"] - excel_cost) / max(ip_b["ip_budget_sum"], excel_cost)
            if diff_ratio >= 0.30:
                cc3_flag = True
                cc3_reasons.append(
                    f"ยอดงบใน IP 1.1 ({fmt_baht(ip_b['ip_budget_sum'])} บ.) ต่างจากต้นทุนรวมใน Excel ({fmt_baht(excel_cost)} บ.) {diff_ratio*100:.0f}%"
                )
    if ip["ip_item_status"].get("1.1", False):
        cc3_flag = True
        cc3_reasons.append("IP ข้อ 1.1 งบประมาณ ไม่ผ่านเกณฑ์")
    if cc3_flag:
        conflicts.append(f"CC3(ต้นทุน): {'; '.join(cc3_reasons)}")

    # --- Cross-check ข้อ 4: จำนวนผู้ใช้ประโยชน์ (IP 3.1/3.2 vs รายการผลประโยชน์ CBA) ---
    cc4_flag = False
    cc4_reasons: list[str] = []
    if cba["n_benefit_items"] == 0:
        cc4_flag = True
        cc4_reasons.append("ไม่พบรายการผลประโยชน์ที่มีค่าจริงใน Excel (0 รายการ)")
    if ip["ip_item_status"].get("3.1", False) or ip["ip_item_status"].get("3.2", False):
        cc4_flag = True
        bad_u = []
        if ip["ip_item_status"].get("3.1", False):
            bad_u.append("3.1 กลุ่ม Users")
        if ip["ip_item_status"].get("3.2", False):
            bad_u.append("3.2 Changes")
        cc4_reasons.append(f"IP ผิดหัวข้อ {', '.join(bad_u)}")
    # ตรวจกรณีจำนวนรายการผลประโยชน์ใน Excel สูงมากผิดสัดส่วน (เช่น แยกเป็นรายผลิตภัณฑ์ 5+ รายการ) ขณะที่ IP ระบุกลุ่ม User เดียว
    ip_users_txt = ip["ip_item_extracted"].get("3.1", "")
    if cba["n_benefit_items"] >= 4 and ip_users_txt and ip_users_txt.count(",") == 0 and "และ" not in ip_users_txt and "2" not in ip_users_txt:
        cc4_flag = True
        cc4_reasons.append(f"Excel แยกผลประโยชน์ {cba['n_benefit_items']} รายการ ขณะที่ IP 3.1 ระบุเพียง 1 กลุ่มเป้าหมาย")
    # หากในส่วนที่ 3 ระบุความขัดแย้งข้อ 4 โดยตรง
    if any("ข้อ 4" in n and any(w in n for w in ["ไม่", "ขาด", "ต่าง", "ควรตรวจ"]) for n in s3["s3_crosscheck_list"]):
        cc4_flag = True
        cc4_reasons.append("ส่วนที่ 3 ระบุข้อสังเกต Cross-check ข้อ 4")
    if cc4_flag:
        conflicts.append(f"CC4(Users/ผลประโยชน์): {'; '.join(cc4_reasons)}")

    # --- ความไม่สมดุลระหว่างงบประมาณ/กลุ่มโครงการกับผลลัพธ์ ---
    imbalance_flag = False
    imbalance_severe = False
    imbalance_reasons: list[str] = []

    pg = meta["program_group"]
    grp = meta["group"]
    group_mismatch = (pg == "UpScale-68" and grp != "Upscale") or (
        pg == "Export-68" and grp == "AppTech"
    )
    if group_mismatch:
        imbalance_flag = True
        imbalance_reasons.append(f"ชุดโครงการ {pg} แต่ระบุ/จัดกลุ่มใน IP เป็น {grp}")

    bm = BENCHMARKS.get(grp, BENCHMARKS["AppTech"])
    l1_ea_bcr = cba["l1_ex_ante_bcr"]
    l2b_ea_bcr = cba["l2b_ex_ante_bcr"]
    l2b_ea_npv = cba["l2b_ex_ante_npv"]
    l1_ea_irr = cba["l1_ex_ante_irr"]

    if l1_ea_bcr is not None and l1_ea_bcr >= bm["ex_ante_bcr"] * 2.0:
        imbalance_flag = True
        imbalance_severe = True
        imbalance_reasons.append(
            f"Ex-Ante BCR ระดับ 1 ({fmt_num(l1_ea_bcr)}) สูงเกินเพดานกลุ่ม {grp} (<{bm['ex_ante_bcr']}) มากกว่า 2 เท่า"
        )
    elif cba["q10_exceeds_bcr_ceiling"]:
        imbalance_flag = True
        imbalance_reasons.append(
            f"BCR เกินเพดานกลุ่ม {grp} (Ex-Post={fmt_num(cba['l1_ex_post_bcr'])}/<{bm['ex_post_bcr']}, Ex-Ante={fmt_num(l1_ea_bcr)}/<{bm['ex_ante_bcr']})"
        )

    if l1_ea_irr is not None and l1_ea_irr >= max(bm["irr"] * 5.0, 200.0):
        imbalance_flag = True
        imbalance_severe = True
        imbalance_reasons.append(f"IRR ระดับ 1 สูงผิดปกติ ({fmt_num(l1_ea_irr, 1, '%')})")

    if l2b_ea_npv is not None and l2b_ea_npv < 0:
        imbalance_flag = True
        imbalance_severe = True
        imbalance_reasons.append(
            f"ไม่คุ้มทุนแม้กรอบ Ex-Ante ระดับ 2B (NPV={fmt_baht(l2b_ea_npv)} บ., BCR={fmt_num(l2b_ea_bcr)})"
        )

    # ตรวจการไม่กรอก Metadata พื้นฐานใน Excel
    placeholder_meta = (
        "ระบุรหัส" in (meta["nriis_code"] or "")
        or "ระบุชื่อ" in (meta["project_title"] or "")
        or not (meta["nriis_code"] or "").strip()
    )

    if imbalance_reasons:
        conflicts.append(f"ความไม่สมดุล(งบ/กลุ่ม-ผลลัพธ์): {'; '.join(imbalance_reasons)}")

    return {
        "cc2_period_mismatch": cc2_flag,
        "cc2_detail": "; ".join(cc2_reasons) if cc2_reasons else "-",
        "cc3_cost_mismatch": cc3_flag,
        "cc3_detail": "; ".join(cc3_reasons) if cc3_reasons else "-",
        "cc4_user_benefit_mismatch": cc4_flag,
        "cc4_detail": "; ".join(cc4_reasons) if cc4_reasons else "-",
        "group_vs_program_mismatch": group_mismatch,
        "budget_outcome_imbalance": imbalance_flag,
        "budget_outcome_imbalance_severe": imbalance_severe,
        "imbalance_detail": "; ".join(imbalance_reasons) if imbalance_reasons else "-",
        "placeholder_metadata": placeholder_meta,
        "ip_budget_sum": ip_b["ip_budget_sum"],
        "crosscheck_conflict_count": int(cc2_flag) + int(cc3_flag) + int(cc4_flag) + int(imbalance_flag),
        "crosscheck_summary": " | ".join(conflicts) if conflicts else "-",
    }


# =============================================================================
# Severity Scoring & Risk Tiering
# =============================================================================


def compute_scores(ip: dict[str, Any], cba: dict[str, Any], cc: dict[str, Any]) -> dict[str, Any]:
    """
    คำนวณคะแนนความรุนแรง 2 มิติ (มิติละ 0–100 คะแนน, รวม 0–200 คะแนน):
      1) cba_error_score: ความผิดพลาด/มองไม่ขาดในการคำนวณ CBA
      2) ip_misalignment_score: ปัญหา Impact Pathway, Cross-check ข้อ 2-4 และความไม่สมดุลกับทุน/กลุ่มโครงการ
    """
    # --- 1) CBA Error Score (0-100) ---
    cba_pts = 0.0
    cba_drivers: list[str] = []

    q_emoji = cba["cba_criteria_emoji"]
    if q_emoji.get(9) == "❌":
        cba_pts += 20
        cba_drivers.append("ข้อ 9 NPV/BCR ขัดแย้ง (+20)")
    if q_emoji.get(5) == "❌":
        cba_pts += 12
        cba_drivers.append("ข้อ 5 นับผลประโยชน์ก่อนปี 2569 (+12)")
    if q_emoji.get(8) == "❌":
        cba_pts += 12
        cba_drivers.append("ข้อ 8 ไม่มีคู่เทียบ Without (+12)")
    if q_emoji.get(7) == "❌":
        cba_pts += 10
        cba_drivers.append("ข้อ 7 Contribution>=1 (+10)")
    if q_emoji.get(6) == "❌":
        cba_pts += 10
        cba_drivers.append("ข้อ 6 Adoption คงที่/โต>30% (+10)")
    if q_emoji.get(1) == "❌":
        cba_pts += 5
        cba_drivers.append("ข้อ 1 ปีฐาน/Discount ผิด (+5)")

    if q_emoji.get(10) == "❌":
        if cba["q10_exceeds_bcr_ceiling"]:
            cba_pts += 14
            cba_drivers.append("ข้อ 10 BCR เกินเพดานกลุ่ม (+14)")
        elif cba["q10_exceeds_irr_ceiling"]:
            cba_pts += 8
            cba_drivers.append("ข้อ 10 IRR เกินเพดานกลุ่ม (+8)")
        else:
            cba_pts += 4
            cba_drivers.append("ข้อ 10 ไม่รายงาน/คำนวณ IRR ไม่ได้ (+4)")

    if cba["unit_month_year_flag"]:
        cba_pts += 12
        cba_drivers.append("เตือนหน่วยเดือน/ปีสับสน (+12)")

    if cba["ex_post_sign_flip"]:
        cba_pts += 12
        cba_drivers.append("Ex-Post NPV พลิกจากบวกเป็นลบในระดับ 2B (+12)")

    # ใช้ drop_pct ที่สะท้อนความลดลงจริง
    eff_drop = cba["ex_ante_bcr_drop_pct"]
    if eff_drop is not None and eff_drop >= 50.0:
        cba_pts += 12
        cba_drivers.append(f"Ex-Ante BCR ร่วง {eff_drop:.1f}% (+12)")
    elif eff_drop is not None and eff_drop >= 25.0:
        cba_pts += 7
        cba_drivers.append(f"Ex-Ante BCR ร่วง {eff_drop:.1f}% (+7)")
    elif eff_drop is not None and eff_drop >= 10.0:
        cba_pts += 3
        cba_drivers.append(f"Ex-Ante BCR ร่วง {eff_drop:.1f}% (+3)")

    if cba["rep_vs_l1_mismatch"]:
        cba_pts += 10
        cba_drivers.append("ค่าที่รายงานใน Excel ไม่ตรง Re-calc ระดับ 1 (+10)")

    if cba["l2b_ex_ante_npv"] is not None and cba["l2b_ex_ante_npv"] < 0:
        cba_pts += 10
        cba_drivers.append("Ex-Ante NPV ระดับ 2B ติดลบ (+10)")

    if cba["n_benefit_items"] == 0 or cba["n_cost_items"] == 0:
        cba_pts += 15
        cba_drivers.append("ขาดข้อมูลต้นทุนหรือผลประโยชน์จริงใน Excel (+15)")

    cba_error_score = round(min(100.0, cba_pts), 1)

    # --- 2) IP Misalignment Score (0-100) ---
    ip_pts = 0.0
    ip_drivers: list[str] = []

    if ip["ip_fail_count"] > 0:
        pts_base = ip["ip_fail_count"] * 6.0
        ip_pts += pts_base
        ip_drivers.append(f"IP ผิด {ip['ip_fail_count']}/11 ข้อ (+{pts_base:.0f})")

    st = ip["ip_item_status"]
    if st.get("4", False):
        ip_pts += 6
        ip_drivers.append("ผิดช่อง 4 Impact (+6)")
    if st.get("3.1", False):
        ip_pts += 6
        ip_drivers.append("ผิดช่อง 3.1 Users (+6)")
    if st.get("3.2", False):
        ip_pts += 6
        ip_drivers.append("ผิดช่อง 3.2 Changes (+6)")
    if st.get("2.1", False) or st.get("2.2", False):
        cnt_o = int(st.get("2.1", False)) + int(st.get("2.2", False))
        ip_pts += cnt_o * 4
        ip_drivers.append(f"ผิดช่อง Output {cnt_o} ข้อ (+{cnt_o*4})")
    if st.get("5", False):
        ip_pts += 5
        ip_drivers.append("ผิดช่อง 5 Timeline (+5)")
    if st.get("1.1", False):
        ip_pts += 5
        ip_drivers.append("ผิดช่อง 1.1 งบประมาณ (+5)")

    if ip["ip_missing_pptx"]:
        ip_pts += 25
        ip_drivers.append("ขาดไฟล์ PPTX Impact Pathway (+25)")

    if cc["cc2_period_mismatch"]:
        ip_pts += 8
        ip_drivers.append("Cross-check ข้อ 2 กรอบเวลาขัดแย้ง (+8)")
    if cc["cc3_cost_mismatch"]:
        ip_pts += 12
        ip_drivers.append("Cross-check ข้อ 3 ต้นทุนไม่สอดคล้อง IP (+12)")
    if cc["cc4_user_benefit_mismatch"]:
        ip_pts += 10
        ip_drivers.append("Cross-check ข้อ 4 Users/ผลประโยชน์ไม่สอดคล้อง (+10)")

    if cc["budget_outcome_imbalance_severe"]:
        ip_pts += 12
        ip_drivers.append("ผลลัพธ์ไม่สมดุลรุนแรงกับงบ/กลุ่ม (+12)")
    elif cc["budget_outcome_imbalance"]:
        ip_pts += 6
        ip_drivers.append("ผลลัพธ์ไม่สมดุลกับงบ/กลุ่ม (+6)")

    if cc["group_vs_program_mismatch"]:
        ip_pts += 8
        ip_drivers.append("กลุ่มโครงการใน IP ไม่ตรงชุดทุน (+8)")

    if cc["placeholder_metadata"]:
        ip_pts += 4
        ip_drivers.append("ไม่กรอกรหัส/ชื่อโครงการใน Excel (+4)")

    ip_misalignment_score = round(min(100.0, ip_pts), 1)
    total_severity_score = round(cba_error_score + ip_misalignment_score, 1)

    # Risk Tier Classification
    if (
        total_severity_score >= 135.0
        or (cba_error_score >= 80.0 and ip_misalignment_score >= 55.0)
        or cba_error_score >= 95.0
        or ip_misalignment_score >= 85.0
    ):
        risk_tier = "Critical"
    elif total_severity_score >= 100.0 or cba_error_score >= 70.0 or ip_misalignment_score >= 60.0:
        risk_tier = "High"
    elif total_severity_score >= 65.0:
        risk_tier = "Moderate"
    else:
        risk_tier = "Low"

    # Primary Issue Diagnosis
    if cba_error_score >= 65.0 and ip_misalignment_score >= 50.0:
        primary_issue = "วิกฤตทั้ง 2 ด้าน (CBA + IP)"
    elif cba_error_score - ip_misalignment_score >= 20.0 and cba_error_score >= 50.0:
        primary_issue = "ปัญหาหนักด้าน CBA"
    elif ip_misalignment_score - cba_error_score >= 15.0 and ip_misalignment_score >= 45.0:
        primary_issue = "ปัญหาหนักด้าน IP/Cross-check"
    elif total_severity_score >= 65.0:
        primary_issue = "มีปัญหาร่วมทั้ง CBA และ IP"
    else:
        primary_issue = "ปรับแก้เล็กน้อย"

    return {
        "cba_error_score": cba_error_score,
        "ip_misalignment_score": ip_misalignment_score,
        "total_severity_score": total_severity_score,
        "risk_tier": risk_tier,
        "primary_issue_type": primary_issue,
        "cba_score_drivers": "; ".join(cba_drivers) if cba_drivers else "-",
        "ip_score_drivers": "; ".join(ip_drivers) if ip_drivers else "-",
    }


# =============================================================================
# Parse Single Report
# =============================================================================


def process_project_row(row: dict[str, str]) -> dict[str, Any] | None:
    report_rel = (row.get("report_path") or "").strip()
    if not report_rel:
        return None
    report_path = BASE_DIR / report_rel
    if not report_path.exists():
        return None

    text = report_path.read_text(encoding="utf-8")

    # Split 3 sections
    m1 = re.search(
        r"##\s*ส่วนที่\s*1:[^\n]*\n(.*?)(?=\n---\s*\n##\s*ส่วนที่\s*2:|\n##\s*ส่วนที่\s*2:)",
        text,
        re.S,
    )
    m2 = re.search(
        r"##\s*ส่วนที่\s*2:[^\n]*\n(.*?)(?=\n---\s*\n##\s*ส่วนที่\s*3:|\n##\s*ส่วนที่\s*3:)",
        text,
        re.S,
    )
    m3 = re.search(r"##\s*ส่วนที่\s*3:[^\n]*\n(.*)", text, re.S)

    s1_text = m1.group(1) if m1 else ""
    s2_text = m2.group(1) if m2 else ""
    s3_text = m3.group(1) if m3 else ""

    group_norm = normalize_group(row.get("group", ""))
    run_status = (row.get("run_status") or "").strip()

    s3 = parse_section3_review(s3_text)
    badge = (row.get("audit_badge") or "").strip() or s3["s3_badge"] or "ไม่ระบุ"

    meta = {
        "program_group": (row.get("program_group") or "").strip(),
        "project_folder": (row.get("project_folder") or "").strip(),
        "nriis_code": clean_inline(row.get("nriis_code", "")),
        "project_title": clean_inline(row.get("project_title", "")),
        "group": group_norm,
        "doc_status": (row.get("doc_status") or "").strip(),
        "run_status": run_status,
        "audit_badge": badge,
        "excel_sheet_used": (row.get("excel_sheet_used") or "").strip(),
        "excel_formula_count": (row.get("excel_formula_count") or "").strip(),
        "report_path": report_rel,
    }

    ip = parse_section1_ip(s1_text, run_status, has_pptx=row.get("has_pptx", "มี"))
    cba = parse_section2_cba(s2_text, group_norm)
    cc = analyze_crosscheck_and_imbalance(meta, ip, cba, s3)
    scores = compute_scores(ip, cba, cc)

    # สถานะความครบถ้วนของข้อมูล CBA (Excel ว่าง/ยังไม่มีผลคำนวณ -> แยกออกจากการจัด Tier)
    incomplete_reasons: list[str] = []
    if cba["n_cost_items"] == 0:
        incomplete_reasons.append("ไม่มีรายการต้นทุน")
    if cba["n_benefit_items"] == 0:
        incomplete_reasons.append("ไม่มีรายการผลประโยชน์")
    if cba["l1_ex_ante_bcr"] is None:
        incomplete_reasons.append("ไม่มีผลคำนวณระดับ 1")
    data_status = "Incomplete" if incomplete_reasons else "Complete"
    scores["risk_tier_by_score"] = scores["risk_tier"]
    if data_status == "Incomplete":
        scores["risk_tier"] = "Incomplete-Data"

    record: dict[str, Any] = {}
    record.update(meta)
    record.update(scores)
    record.update(
        {
            "data_status": data_status,
            "data_incomplete_reason": ", ".join(incomplete_reasons) if incomplete_reasons else "-",
            "bcr_outlier": cba["bcr_outlier"],
            "reported_cache_missing": cba["reported_cache_missing"],
            "ex_ante_bcr_drop_raw": cba["ex_ante_bcr_drop_raw"],
        }
    )
    # CBA core
    record.update(
        {
            "excel_base_year": cba["excel_base_year"],
            "total_cost_baht": cba["total_cost_baht"],
            "n_cost_items": cba["n_cost_items"],
            "cost_years": ", ".join(str(y) for y in cba["cost_years"]) if cba["cost_years"] else "-",
            "n_benefit_items": cba["n_benefit_items"],
            "benefit_start_year": cba["benefit_start_year"],
            "max_contribution": cba["max_contribution"],
            "max_adoption_growth_pct": cba["max_adoption_growth_pct"],
            "is_adoption_constant": cba["is_adoption_constant"],
            "n_missing_without": cba["n_missing_without"],
            # Reported
            "rep_ex_post_period": cba["rep_ex_post_period"],
            "rep_ex_post_npv": cba["rep_ex_post_npv"],
            "rep_ex_post_bcr": cba["rep_ex_post_bcr"],
            "rep_ex_post_irr": cba["rep_ex_post_irr"],
            "rep_ex_ante_period": cba["rep_ex_ante_period"],
            "rep_ex_ante_npv": cba["rep_ex_ante_npv"],
            "rep_ex_ante_bcr": cba["rep_ex_ante_bcr"],
            "rep_ex_ante_irr": cba["rep_ex_ante_irr"],
            # Level 1
            "l1_ex_post_period": cba["l1_ex_post_period"],
            "l1_ex_post_npv": cba["l1_ex_post_npv"],
            "l1_ex_post_bcr": cba["l1_ex_post_bcr"],
            "l1_ex_post_irr": cba["l1_ex_post_irr"],
            "l1_ex_ante_period": cba["l1_ex_ante_period"],
            "l1_ex_ante_npv": cba["l1_ex_ante_npv"],
            "l1_ex_ante_bcr": cba["l1_ex_ante_bcr"],
            "l1_ex_ante_irr": cba["l1_ex_ante_irr"],
            # Level 2B
            "l2b_ex_post_period": cba["l2b_ex_post_period"],
            "l2b_ex_post_npv": cba["l2b_ex_post_npv"],
            "l2b_ex_post_bcr": cba["l2b_ex_post_bcr"],
            "l2b_ex_post_irr": cba["l2b_ex_post_irr"],
            "l2b_ex_ante_period": cba["l2b_ex_ante_period"],
            "l2b_ex_ante_npv": cba["l2b_ex_ante_npv"],
            "l2b_ex_ante_bcr": cba["l2b_ex_ante_bcr"],
            "l2b_ex_ante_irr": cba["l2b_ex_ante_irr"],
            # Derived CBA
            "ex_ante_bcr_drop_pct": cba["ex_ante_bcr_drop_pct"],
            "l1_to_l2b_ex_ante_bcr_drop_pct": cba["l1_to_l2b_ex_ante_bcr_drop_pct"],
            "ex_post_bcr_drop_pct": cba["ex_post_bcr_drop_pct"],
            "ex_post_sign_flip": cba["ex_post_sign_flip"],
            "ex_ante_sign_flip": cba["ex_ante_sign_flip"],
            "rep_vs_l1_mismatch": cba["rep_vs_l1_mismatch"],
            "rep_vs_l1_mismatch_note": cba["rep_vs_l1_mismatch_note"] or "-",
            # Criteria 1-10
            **{f"cba_q{i}": cba["cba_criteria_emoji"].get(i, "-") for i in range(1, 11)},
            "cba_fail_count": cba["cba_fail_count"],
            "cba_failed_items": cba["cba_failed_items"],
            "unit_month_year_flag": cba["unit_month_year_flag"],
            "unit_month_year_item_count": cba["unit_month_year_item_count"],
            "q10_exceeds_bcr_ceiling": cba["q10_exceeds_bcr_ceiling"],
            "q10_exceeds_irr_ceiling": cba["q10_exceeds_irr_ceiling"],
            "q10_bcr_overclaim_ratio": cba["q10_bcr_overclaim_ratio"],
            "level2_adjustments": " ; ".join(cba["level2_adjustments"]) if cba["level2_adjustments"] else "-",
        }
    )
    # IP & Cross-check
    record.update(
        {
            "ip_missing_pptx": ip["ip_missing_pptx"],
            "ip_fail_count": ip["ip_fail_count"],
            "ip_failed_items": ip["ip_failed_items"],
            "cc2_period_mismatch": cc["cc2_period_mismatch"],
            "cc3_cost_mismatch": cc["cc3_cost_mismatch"],
            "cc4_user_benefit_mismatch": cc["cc4_user_benefit_mismatch"],
            "group_vs_program_mismatch": cc["group_vs_program_mismatch"],
            "budget_outcome_imbalance": cc["budget_outcome_imbalance"],
            "crosscheck_conflict_count": cc["crosscheck_conflict_count"],
            "crosscheck_summary": cc["crosscheck_summary"],
            "s3_top3_red_flags": s3["s3_top3_red_flags"],
            "s3_crosscheck_notes": s3["s3_crosscheck_notes"],
        }
    )
    # Keep rich internal objects for markdown dossier generation (not written to CSV/Excel)
    record["_internal"] = {
        "ip": ip,
        "cba": cba,
        "cc": cc,
        "s3": s3,
    }
    return record


# =============================================================================
# Column Definitions for Matrix CSV / Excel
# =============================================================================

MATRIX_COLUMNS = [
    ("rank", "อันดับ"),
    ("risk_tier", "Risk Tier"),
    ("data_status", "สถานะข้อมูล CBA"),
    ("data_incomplete_reason", "เหตุผลข้อมูลไม่ครบ"),
    ("bcr_outlier", "BCR สุดโต่ง (>100)"),
    ("reported_cache_missing", "Excel ไม่มีค่า cache"),
    ("total_severity_score", "Total Severity (0-200)"),
    ("cba_error_score", "CBA Error Score (0-100)"),
    ("ip_misalignment_score", "IP Misalignment Score (0-100)"),
    ("primary_issue_type", "ลักษณะปัญหาหลัก"),
    ("program_group", "Program Group"),
    ("project_folder", "โฟลเดอร์โครงการ"),
    ("nriis_code", "รหัส NRIIS"),
    ("project_title", "ชื่อโครงการ"),
    ("group", "กลุ่มโครงการ"),
    ("doc_status", "สถานะเอกสาร"),
    ("run_status", "สถานะตรวจ"),
    ("audit_badge", "Audit Badge"),
    # CBA Costs/Benefits
    ("excel_base_year", "ปีฐาน Excel"),
    ("total_cost_baht", "ต้นทุนรวมใน Excel (บาท)"),
    ("n_cost_items", "จำนวนรายการต้นทุน"),
    ("cost_years", "ปีที่มีต้นทุน"),
    ("n_benefit_items", "จำนวนรายการผลประโยชน์"),
    ("benefit_start_year", "ปีเริ่มผลประโยชน์"),
    ("max_contribution", "Max Contribution"),
    ("max_adoption_growth_pct", "Max Adoption Growth (%/ปี)"),
    # Reported vs L1 vs L2B
    ("rep_ex_post_npv", "Rep Ex-Post NPV"),
    ("rep_ex_post_bcr", "Rep Ex-Post BCR"),
    ("rep_ex_ante_npv", "Rep Ex-Ante NPV"),
    ("rep_ex_ante_bcr", "Rep Ex-Ante BCR"),
    ("l1_ex_post_npv", "L1 Ex-Post NPV"),
    ("l1_ex_post_bcr", "L1 Ex-Post BCR"),
    ("l1_ex_post_irr", "L1 Ex-Post IRR (%)"),
    ("l1_ex_ante_npv", "L1 Ex-Ante NPV"),
    ("l1_ex_ante_bcr", "L1 Ex-Ante BCR"),
    ("l1_ex_ante_irr", "L1 Ex-Ante IRR (%)"),
    ("l2b_ex_post_npv", "L2B Ex-Post NPV"),
    ("l2b_ex_post_bcr", "L2B Ex-Post BCR"),
    ("l2b_ex_post_irr", "L2B Ex-Post IRR (%)"),
    ("l2b_ex_ante_npv", "L2B Ex-Ante NPV"),
    ("l2b_ex_ante_bcr", "L2B Ex-Ante BCR"),
    ("l2b_ex_ante_irr", "L2B Ex-Ante IRR (%)"),
    # Derived CBA alerts
    ("ex_ante_bcr_drop_pct", "Ex-Ante BCR Drop (%)"),
    ("ex_ante_bcr_drop_raw", "Ex-Ante BCR Drop ค่าดิบ (%)"),
    ("ex_post_sign_flip", "Ex-Post Sign Flip (+→-)"),
    ("ex_ante_sign_flip", "Ex-Ante Sign Flip (+→-)"),
    ("rep_vs_l1_mismatch", "Reported≠L1 Formula Error"),
    ("unit_month_year_flag", "เตือนหน่วยเดือน/ปี"),
    # CBA Criteria 1-10
    ("cba_q1", "CBA ข้อ1 (ปีฐาน)"),
    ("cba_q2", "CBA ข้อ2 (กรอบเวลา)"),
    ("cba_q3", "CBA ข้อ3 (ต้นทุน)"),
    ("cba_q4", "CBA ข้อ4 (ผู้ใช้)"),
    ("cba_q5", "CBA ข้อ5 (ปีเริ่ม/หน่วย)"),
    ("cba_q6", "CBA ข้อ6 (Adoption)"),
    ("cba_q7", "CBA ข้อ7 (Contrib)"),
    ("cba_q8", "CBA ข้อ8 (Without)"),
    ("cba_q9", "CBA ข้อ9 (NPV/BCR)"),
    ("cba_q10", "CBA ข้อ10 (เพดาน)"),
    ("cba_fail_count", "จำนวนข้อ CBA ที่ผิด"),
    ("cba_failed_items", "รายการเกณฑ์ CBA ที่ผิด"),
    # IP & Cross-check
    ("ip_fail_count", "จำนวนข้อ IP ที่ผิด (จาก 11)"),
    ("ip_failed_items", "รายการหัวข้อ IP ที่ผิด"),
    ("cc2_period_mismatch", "CC2 กรอบเวลาขัดแย้ง"),
    ("cc3_cost_mismatch", "CC3 ต้นทุนขัดแย้ง"),
    ("cc4_user_benefit_mismatch", "CC4 Users/ผลประโยชน์ขัดแย้ง"),
    ("group_vs_program_mismatch", "กลุ่ม IP ไม่ตรงชุดทุน"),
    ("budget_outcome_imbalance", "งบ/กลุ่ม-ผลลัพธ์ไม่สมดุล"),
    ("crosscheck_summary", "สรุป Cross-check (ข้อ 2-4) และความไม่สมดุล"),
    ("s3_top3_red_flags", "Top 3 Red Flags (ส่วนที่ 3)"),
    ("s3_crosscheck_notes", "ความเห็น Cross-check (ส่วนที่ 3)"),
    ("cba_score_drivers", "สาเหตุคะแนน CBA"),
    ("ip_score_drivers", "สาเหตุคะแนน IP"),
    ("report_path", "ไฟล์รายงาน"),
]


# =============================================================================
# Frequency Summary Builder
# =============================================================================


def build_frequency_summary_rows(records: list[dict[str, Any]], pending_rows: list[dict[str, str]]) -> list[list[Any]]:
    """สร้างข้อมูลตารางสำหรับชีต Error_Frequency_Summary"""
    n = len(records)
    rows: list[list[Any]] = []

    def pct(c: int, total: int) -> float:
        return round((c / total * 100.0), 1) if total > 0 else 0.0

    rows.append(["สรุปภาพรวมพอร์ตโฟลิโอและความถี่ปัญหา (Portfolio Error Frequency Summary)", "", "", "", ""])
    rows.append(["สร้างเมื่อ", datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "โครงการทั้งหมดใน CSV", n + len(pending_rows), f"ตรวจแล้ว {n} / รอตรวจ {len(pending_rows)}"])
    rows.append([])

    # 1. Risk Tier distribution
    rows.append(["1. การกระจายระดับความเสี่ยง (Risk Tier Distribution)", "จำนวนโครงการ", "ร้อยละ (%)", "ค่าเฉลี่ย CBA Score", "ค่าเฉลี่ย IP Score"])
    for tier in RISK_TIER_ORDER:
        sub = [r for r in records if r["risk_tier"] == tier]
        avg_cba = round(statistics.mean(r["cba_error_score"] for r in sub), 1) if sub else 0.0
        avg_ip = round(statistics.mean(r["ip_misalignment_score"] for r in sub), 1) if sub else 0.0
        rows.append([tier, len(sub), pct(len(sub), n), avg_cba, avg_ip])
    rows.append([])

    # 2. Breakdown by program_group
    rows.append(["2. สรุปแยกตาม Program Group", "จำนวนทั้งหมด", "Critical", "High", "Moderate / Low (เฉลี่ย Severity)"])
    for pg in sorted({r["program_group"] for r in records}):
        sub = [r for r in records if r["program_group"] == pg]
        c_crit = sum(1 for r in sub if r["risk_tier"] == "Critical")
        c_high = sum(1 for r in sub if r["risk_tier"] == "High")
        c_ml = sum(1 for r in sub if r["risk_tier"] in ("Moderate", "Low"))
        avg_tot = round(statistics.mean(r["total_severity_score"] for r in sub), 1) if sub else 0.0
        rows.append([pg, len(sub), f"{c_crit} ({pct(c_crit, len(sub))}%)", f"{c_high} ({pct(c_high, len(sub))}%)", f"{c_ml} (Avg {avg_tot})"])
    rows.append([])

    # 3. Breakdown by group (AppTech / Upscale / ศูนย์ถ่ายทอดฯ)
    rows.append(["3. สรุปแยกตามกลุ่มโครงการ (Group)", "จำนวนทั้งหมด", "Critical", "High", "Moderate / Low (เฉลี่ย Severity)"])
    for grp in ["AppTech", "Upscale", "ศูนย์ถ่ายทอดเทคโนโลยี"]:
        sub = [r for r in records if r["group"] == grp]
        if not sub:
            continue
        c_crit = sum(1 for r in sub if r["risk_tier"] == "Critical")
        c_high = sum(1 for r in sub if r["risk_tier"] == "High")
        c_ml = sum(1 for r in sub if r["risk_tier"] in ("Moderate", "Low"))
        avg_tot = round(statistics.mean(r["total_severity_score"] for r in sub), 1) if sub else 0.0
        rows.append([grp, len(sub), f"{c_crit} ({pct(c_crit, len(sub))}%)", f"{c_high} ({pct(c_high, len(sub))}%)", f"{c_ml} (Avg {avg_tot})"])
    rows.append([])

    # 4. CBA Criteria 1-10 fail frequency
    rows.append(["4. ความถี่ปัญหาเกณฑ์ CBA ข้อ 1-10 และตัวชี้วัดวิกฤต CBA", "จำนวนที่พบ/ผิด", "ร้อยละ (%)", "Apptech-68", "UpScale-68 / Export-68"])
    for q in range(1, 11):
        label = f"CBA ข้อ {q}: {CBA_CRITERIA_NAMES[q]}"
        if q in (2, 3, 4):
            key_map = {2: "cc2_period_mismatch", 3: "cc3_cost_mismatch", 4: "cc4_user_benefit_mismatch"}
            cnt = sum(1 for r in records if r[key_map[q]])
            c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and r[key_map[q]])
            c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and r[key_map[q]])
            c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and r[key_map[q]])
            label += " (Cross-check ขัดแย้ง)"
        else:
            cnt = sum(1 for r in records if r[f"cba_q{q}"] == "❌")
            c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and r[f"cba_q{q}"] == "❌")
            c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and r[f"cba_q{q}"] == "❌")
            c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and r[f"cba_q{q}"] == "❌")
        rows.append([label, cnt, pct(cnt, n), c_app, f"UpScale: {c_up} / Export: {c_ex}"])

    extra_cba_checks = [
        ("เตือนหน่วยเดือน/ปีสับสน (Unit Flag)", lambda r: r["unit_month_year_flag"]),
        ("Ex-Post NPV พลิกจากบวกเป็นลบ (Sign Flip ในระดับ 2B)", lambda r: r["ex_post_sign_flip"]),
        ("Ex-Ante NPV ระดับ 2B ติดลบ (ไม่คุ้มทุน)", lambda r: r["l2b_ex_ante_npv"] is not None and r["l2b_ex_ante_npv"] < 0),
        ("Ex-Ante BCR ลดลง >= 50% (Reported → L2B)", lambda r: r["ex_ante_bcr_drop_pct"] is not None and r["ex_ante_bcr_drop_pct"] >= 50.0),
        ("ค่าที่รายงานใน Excel ไม่ตรง Re-calc ระดับ 1 (>=20%)", lambda r: r["rep_vs_l1_mismatch"]),
        ("BCR ระดับ 1 เกินเพดานกลุ่มจริง (ไม่นับเฉพาะขาด IRR)", lambda r: r["q10_exceeds_bcr_ceiling"]),
    ]
    for lbl, fn in extra_cba_checks:
        cnt = sum(1 for r in records if fn(r))
        c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and fn(r))
        c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and fn(r))
        c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and fn(r))
        rows.append([lbl, cnt, pct(cnt, n), c_app, f"UpScale: {c_up} / Export: {c_ex}"])
    rows.append([])

    # 5. Impact Pathway 11-item fail frequency
    rows.append(["5. ความถี่ปัญหาตาราง Impact Pathway (11 ข้อย่อย)", "จำนวนที่ผิด", "ร้อยละ (%)", "Apptech-68", "UpScale-68 / Export-68"])
    for code, lbl in IP_ITEMS:
        fn = lambda r, c=code: r["_internal"]["ip"]["ip_item_status"].get(c, False)
        cnt = sum(1 for r in records if fn(r))
        c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and fn(r))
        c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and fn(r))
        c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and fn(r))
        rows.append([lbl, cnt, pct(cnt, n), c_app, f"UpScale: {c_up} / Export: {c_ex}"])

    ip_extra = [
        ("กลุ่มโครงการใน IP ไม่ตรงชุดทุน (UpScale/Export → AppTech)", lambda r: r["group_vs_program_mismatch"]),
        ("ความไม่สมดุลระหว่างงบ/กลุ่มกับผลลัพธ์คาดการณ์", lambda r: r["budget_outcome_imbalance"]),
        ("ไม่กรอกรหัส/ชื่อโครงการใน Excel (Placeholder)", lambda r: r["_internal"]["cc"]["placeholder_metadata"]),
        ("ขาดไฟล์ PPTX Impact Pathway (PARTIAL)", lambda r: r["ip_missing_pptx"]),
    ]
    for lbl, fn in ip_extra:
        cnt = sum(1 for r in records if fn(r))
        c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and fn(r))
        c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and fn(r))
        c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and fn(r))
        rows.append([lbl, cnt, pct(cnt, n), c_app, f"UpScale: {c_up} / Export: {c_ex}"])

    return rows


# =============================================================================
# CSV & Excel Writers (openpyxl primary + zero-dependency OOXML fallback)
# =============================================================================


def format_cell_for_csv(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "ใช่" if val else "ไม่"
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        return f"{val:.2f}"
    return str(val)


def write_master_csv(records: list[dict[str, Any]], path: Path) -> None:
    keys = [k for k, _ in MATRIX_COLUMNS]
    headers = [h for _, h in MATRIX_COLUMNS]
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for rec in records:
            writer.writerow([format_cell_for_csv(rec.get(k)) for k in keys])


def _prepare_sheet_matrix(records: list[dict[str, Any]]) -> list[list[Any]]:
    keys = [k for k, _ in MATRIX_COLUMNS]
    headers = [h for _, h in MATRIX_COLUMNS]
    data: list[list[Any]] = [headers]
    for rec in records:
        row_vals = []
        for k in keys:
            v = rec.get(k)
            if isinstance(v, bool):
                v = "ใช่" if v else "ไม่"
            elif v is None:
                v = ""
            row_vals.append(v)
        data.append(row_vals)
    return data


def _write_xlsx_with_openpyxl(
    sheets: list[tuple[str, list[list[Any]]]],
    path: Path,
) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="TH Sarabun New", size=12, bold=True, color="FFFFFF")
    body_font = Font(name="TH Sarabun New", size=11)
    bold_font = Font(name="TH Sarabun New", size=11, bold=True)
    tier_fills = {
        "Critical": PatternFill("solid", fgColor="FADBD8"),
        "High": PatternFill("solid", fgColor="FDEBD0"),
        "Moderate": PatternFill("solid", fgColor="FCF3CF"),
        "Low": PatternFill("solid", fgColor="D5F5E3"),
        "Incomplete-Data": PatternFill("solid", fgColor="D9D9D9"),
    }
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for title, rows in sheets:
        ws = wb.create_sheet(title=title)
        is_summary = title == "Error_Frequency_Summary"
        for r_idx, r_vals in enumerate(rows, start=1):
            ws.append(r_vals)
            is_hdr = (r_idx == 1) or (is_summary and r_vals and isinstance(r_vals[0], str) and re.match(r"^\d+\.\s", r_vals[0]))
            tier_val = r_vals[1] if (not is_summary and r_idx > 1 and len(r_vals) > 1) else None
            row_fill = tier_fills.get(str(tier_val)) if tier_val else None

            for c_idx, val in enumerate(r_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = border
                if is_hdr:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.font = bold_font if (not is_summary and c_idx in (1, 2, 3)) else body_font
                    if row_fill and c_idx <= 6:
                        cell.fill = row_fill
                    if isinstance(val, (int, float)) and not isinstance(val, bool):
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                        if abs(val) >= 1000:
                            cell.number_format = "#,##0.00"
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        if not is_summary and rows:
            ws.freeze_panes = "E2"
            ws.auto_filter.ref = f"A1:{get_column_letter(len(rows[0]))}{len(rows)}"
        else:
            ws.freeze_panes = "A2"

        # Auto column widths (capped for readability)
        max_cols = max((len(r) for r in rows), default=0)
        for c_idx in range(1, max_cols + 1):
            max_len = 10
            for r in rows[:60]:
                if c_idx - 1 < len(r) and r[c_idx - 1] is not None:
                    s_len = len(str(r[c_idx - 1]))
                    if s_len > max_len:
                        max_len = s_len
            ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 3, 12), 48)

    wb.save(path)


def _col_letter(n: int) -> str:
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _xml_escape(s: str) -> str:
    # Remove illegal XML 1.0 control characters
    cleaned = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", s)
    return html.escape(cleaned, quote=True)


def _write_xlsx_stdlib(
    sheets: list[tuple[str, list[list[Any]]]],
    path: Path,
) -> None:
    """Zero-dependency OOXML .xlsx writer fallback (valid Excel 2007+ multi-sheet workbook with styling)."""
    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFADBD8"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDEBD0"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCF3CF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD5F5E3"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9D9D9"/></left>
      <right style="thin"><color rgb="FFD9D9D9"/></right>
      <top style="thin"><color rgb="FFD9D9D9"/></top>
      <bottom style="thin"><color rgb="FFD9D9D9"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>"""

    tier_style_map = {"Critical": 3, "High": 4, "Moderate": 5, "Low": 6, "Incomplete-Data": 7}

    sheet_entries = []
    sheet_rels = []
    content_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for s_idx, (title, rows) in enumerate(sheets, start=1):
            is_summary = title == "Error_Frequency_Summary"
            sheet_entries.append(
                f'<sheet name="{_xml_escape(title[:31])}" sheetId="{s_idx}" r:id="rId{s_idx}"/>'
            )
            sheet_rels.append(
                f'<Relationship Id="rId{s_idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{s_idx}.xml"/>'
            )
            content_overrides.append(
                f'<Override PartName="/xl/worksheets/sheet{s_idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )

            max_cols = max((len(r) for r in rows), default=1)
            # Column widths
            col_xml_parts = []
            for c_idx in range(1, max_cols + 1):
                max_len = 10
                for r in rows[:60]:
                    if c_idx - 1 < len(r) and r[c_idx - 1] is not None:
                        max_len = max(max_len, len(str(r[c_idx - 1])))
                w = min(max(max_len + 3, 12), 48)
                col_xml_parts.append(f'<col min="{c_idx}" max="{c_idx}" width="{w}" customWidth="1"/>')

            row_xml_parts = []
            for r_idx, r_vals in enumerate(rows, start=1):
                is_hdr = (r_idx == 1) or (
                    is_summary and r_vals and isinstance(r_vals[0], str) and re.match(r"^\d+\.\s", r_vals[0])
                )
                tier_val = str(r_vals[1]) if (not is_summary and r_idx > 1 and len(r_vals) > 1) else ""
                cells_xml = []
                for c_idx, val in enumerate(r_vals, start=1):
                    ref = f"{_col_letter(c_idx)}{r_idx}"
                    if is_hdr:
                        s_id = 1
                    elif not is_summary and c_idx <= 6 and tier_val in tier_style_map:
                        s_id = tier_style_map[tier_val]
                    elif isinstance(val, (int, float)) and not isinstance(val, bool) and not math.isnan(val) and not math.isinf(val):
                        s_id = 2 if abs(val) >= 1000 or isinstance(val, float) else 0
                    elif not is_summary and c_idx in (1, 2, 3):
                        s_id = 7
                    else:
                        s_id = 0

                    if val is None or val == "":
                        cells_xml.append(f'<c r="{ref}" s="{s_id}"/>')
                    elif isinstance(val, (int, float)) and not isinstance(val, bool) and not math.isnan(val) and not math.isinf(val):
                        cells_xml.append(f'<c r="{ref}" s="{s_id}"><v>{val}</v></c>')
                    else:
                        cells_xml.append(
                            f'<c r="{ref}" t="inlineStr" s="{s_id}"><is><t>{_xml_escape(str(val))}</t></is></c>'
                        )
                row_xml_parts.append(f'<row r="{r_idx}">{"".join(cells_xml)}</row>')

            freeze_xml = (
                '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
                + (
                    '<pane xSplit="4" ySplit="1" topLeftCell="E2" activePane="bottomRight" state="frozen"/>'
                    if not is_summary
                    else '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                )
                + "</sheetView></sheetViews>"
            )
            autofilter_xml = (
                f'<autoFilter ref="A1:{_col_letter(max_cols)}{max(len(rows), 1)}"/>'
                if (not is_summary and rows)
                else ""
            )

            ws_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f"{freeze_xml}"
                f"<cols>{''.join(col_xml_parts)}</cols>"
                f"<sheetData>{''.join(row_xml_parts)}</sheetData>"
                f"{autofilter_xml}"
                "</worksheet>"
            )
            zf.writestr(f"xl/worksheets/sheet{s_idx}.xml", ws_xml.encode("utf-8"))

        # Package metadata files
        content_types = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(content_overrides)
            + "</Types>"
        )
        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        )
        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{''.join(sheet_entries)}</sheets>"
            "</workbook>"
        )
        wb_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(sheet_rels)
            + f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            "</Relationships>"
        )

        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))


def write_master_xlsx(
    all_records: list[dict[str, Any]],
    critical_records: list[dict[str, Any]],
    freq_rows: list[list[Any]],
    path: Path,
) -> str:
    sheets = [
        ("All_Projects", _prepare_sheet_matrix(all_records)),
        ("Critical_Cases", _prepare_sheet_matrix(critical_records)),
        ("Error_Frequency_Summary", freq_rows),
    ]
    try:
        import openpyxl  # noqa: F401
        _write_xlsx_with_openpyxl(sheets, path)
        return "openpyxl"
    except ImportError:
        _write_xlsx_stdlib(sheets, path)
        return "stdlib-ooxml"


# =============================================================================
# Markdown Report Generators
# =============================================================================


def write_critical_dossier(records: list[dict[str, Any]], path: Path) -> int:
    """สร้างไฟล์ critical_projects_dossier.md รวมโครงการ Critical ทั้งหมด (หรืออย่างน้อย Top 20)"""
    critical_list = [r for r in records if r["risk_tier"] == "Critical"]
    selected = critical_list if len(critical_list) >= 20 else records[:20]

    lines: list[str] = [
        "# แฟ้มข้อมูลโครงการที่มีปัญหารุนแรง (Critical Projects Dossier)",
        "",
        f"- **วันที่ประมวลผล:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **จำนวนโครงการที่คัดกรองในแฟ้มนี้:** {len(selected)} โครงการ (โครงการระดับ Critical ทั้งหมด {len(critical_list)} โครงการ จากโครงการที่ตรวจแล้ว {len(records)} โครงการ)",
        "- **หลักการคัดกรอง:** ดึงค่าเชิงโครงสร้างจากรายงาน `*_audit_report.md` ด้วย Regex/Python ล้วน (ไม่ใช้ LLM เดาตัวเลข) เน้น 2 แกนหลัก คือ (1) ความผิดพลาดในการคำนวณ CBA และ (2) ความไม่สอดคล้องของ Impact Pathway, Cross-check ข้อ 2–4 และความไม่สมดุลระหว่างงบ/กลุ่มโครงการกับผลลัพธ์",
        "",
        "## สารบัญโครงการในแฟ้ม (เรียงตาม Total Severity Score)",
        "",
        "| อันดับ | Risk Tier | Severity (CBA / IP) | ชุดทุน | กลุ่ม | โครงการ | Ex-Ante BCR (Rep → L2B) | Drop % | Sign Flip | CBA ผิด | IP ผิด |",
        "| :---: | :---: | :---: | :---: | :---: | :--- | :---: | :---: | :---: | :---: | :---: |",
    ]

    for r in selected:
        bcr_flow = f"{fmt_num(r['rep_ex_ante_bcr'])} → {fmt_num(r['l2b_ex_ante_bcr'])}"
        drop_txt = fmt_num(r["ex_ante_bcr_drop_pct"], 1, "%")
        flip_txt = "🔴 พลิกติดลบ" if r["ex_post_sign_flip"] else "-"
        lines.append(
            f"| {r['rank']} | **{r['risk_tier']}** | **{r['total_severity_score']:.1f}** ({r['cba_error_score']:.0f}/{r['ip_misalignment_score']:.0f}) | "
            f"{r['program_group']} | {r['group']} | {r['project_folder']} | {bcr_flow} | {drop_txt} | {flip_txt} | "
            f"{r['cba_fail_count']}/7 | {r['ip_fail_count']}/11 |"
        )

    lines.append("")
    lines.append("---")
    lines.append("")

    for r in selected:
        internal = r["_internal"]
        ip = internal["ip"]
        cba = internal["cba"]
        cc = internal["cc"]
        s3 = internal["s3"]

        lines.extend(
            [
                f"## อันดับที่ {r['rank']}: {r['project_folder']}",
                "",
                f"- **Risk Tier:** `{r['risk_tier']}` | **Total Severity:** `{r['total_severity_score']:.1f}/200` "
                f"(CBA Error: `{r['cba_error_score']:.1f}/100` | IP Misalignment: `{r['ip_misalignment_score']:.1f}/100`)",
                f"- **ลักษณะปัญหาหลัก:** {r['primary_issue_type']}",
                f"- **Program Group:** `{r['program_group']}` | **กลุ่มโครงการใน IP:** `{r['group']}` | **รหัส NRIIS:** `{r['nriis_code'] or '-'}`",
                f"- **ชื่อโครงการ:** {r['project_title'] or '-'}",
                f"- **สถานะเอกสาร/การตรวจ:** {r['doc_status']} | `{r['run_status']}` | Badge: {r['audit_badge']}",
                f"- **ต้นทุนรวมใน Excel:** {fmt_baht(r['total_cost_baht'])} บาท ({r['n_cost_items']} รายการ, ปี `{r['cost_years']}`) | **รายการผลประโยชน์ที่มีค่าจริง:** `{r['n_benefit_items']}` รายการ (เริ่มปี `{r['benefit_start_year'] or '-'}`)",
                f"- **รายงานต้นทาง:** `{r['report_path']}`",
                "",
                "### 1) เปรียบเทียบตัวเลข CBA (Reported vs Level 1 vs Level 2B)",
                "",
                "| กรณีคำนวณ | กรอบ Ex-Post | Ex-Post NPV (บาท) | Ex-Post BCR | Ex-Post IRR | กรอบ Ex-Ante | Ex-Ante NPV (บาท) | Ex-Ante BCR | Ex-Ante IRR |",
                "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
                f"| **Reported (Excel, ปีฐาน {r['excel_base_year'] or '-'})** | {r['rep_ex_post_period'] or '-'} | {fmt_num(r['rep_ex_post_npv'])} | {fmt_num(r['rep_ex_post_bcr'])} | {fmt_num(r['rep_ex_post_irr'], 2, '%')} | {r['rep_ex_ante_period'] or '-'} | {fmt_num(r['rep_ex_ante_npv'])} | {fmt_num(r['rep_ex_ante_bcr'])} | {fmt_num(r['rep_ex_ante_irr'], 2, '%')} |",
                f"| **Level 1 (Re-calc ฐาน 2568)** | {r['l1_ex_post_period'] or '-'} | {fmt_num(r['l1_ex_post_npv'])} | {fmt_num(r['l1_ex_post_bcr'])} | {fmt_num(r['l1_ex_post_irr'], 2, '%')} | {r['l1_ex_ante_period'] or '-'} | {fmt_num(r['l1_ex_ante_npv'])} | {fmt_num(r['l1_ex_ante_bcr'])} | {fmt_num(r['l1_ex_ante_irr'], 2, '%')} |",
                f"| **Level 2B (ปรับเกณฑ์เข้ม)** | {r['l2b_ex_post_period'] or '-'} | {fmt_num(r['l2b_ex_post_npv'])} | {fmt_num(r['l2b_ex_post_bcr'])} | {fmt_num(r['l2b_ex_post_irr'], 2, '%')} | {r['l2b_ex_ante_period'] or '-'} | {fmt_num(r['l2b_ex_ante_npv'])} | {fmt_num(r['l2b_ex_ante_bcr'])} | {fmt_num(r['l2b_ex_ante_irr'], 2, '%')} |",
                "",
                f"- **สัญญาณวิกฤต CBA:** Ex-Ante BCR Drop = `{fmt_num(r['ex_ante_bcr_drop_pct'], 1, '%')}` | "
                f"Ex-Post Sign Flip (+→-) = `{'ใช่ (พลิกติดลบ)' if r['ex_post_sign_flip'] else 'ไม่'}` | "
                f"เตือนหน่วยเดือน/ปี = `{'พบ (' + str(r['unit_month_year_item_count']) + ' รายการ)' if r['unit_month_year_flag'] else 'ไม่พบ'}` | "
                f"Reported≠L1 = `{'ใช่ (' + r['rep_vs_l1_mismatch_note'] + ')' if r['rep_vs_l1_mismatch'] else 'ไม่'}`",
                f"- **เกณฑ์ CBA ที่ไม่ผ่าน ({r['cba_fail_count']} ข้อ):** {r['cba_failed_items']}",
                f"- **สมมติฐานที่ระบบต้องปรับแก้ในระดับ 2:** {r['level2_adjustments']}",
                f"- **ปัจจัยคะแนน CBA ({r['cba_error_score']:.1f}):** {r['cba_score_drivers']}",
                "",
                "### 2) ปัญหา Impact Pathway, Cross-check (ข้อ 2–4) และความไม่สมดุล",
                "",
                f"- **หัวข้อ IP ที่ผิด ({r['ip_fail_count']}/11 ข้อ):** {r['ip_failed_items']}",
            ]
        )

        # รายละเอียดเหตุผล IP ที่ผิด
        if ip["ip_item_reasons"]:
            for k in ip["ip_failed_keys"]:
                rsn = ip["ip_item_reasons"].get(k)
                if rsn:
                    lines.append(f"  - *{IP_LABELS[k]}:* {rsn}")

        lines.extend(
            [
                f"- **Cross-check ข้อ 2 (กรอบเวลา):** {'❌ ' + cc['cc2_detail'] if cc['cc2_period_mismatch'] else '✅ ไม่พบความขัดแย้ง'}",
                f"- **Cross-check ข้อ 3 (ต้นทุน IP vs Excel):** {'❌ ' + cc['cc3_detail'] if cc['cc3_cost_mismatch'] else '✅ ไม่พบความขัดแย้ง'}",
                f"- **Cross-check ข้อ 4 (Users vs ผลประโยชน์):** {'❌ ' + cc['cc4_detail'] if cc['cc4_user_benefit_mismatch'] else '✅ ไม่พบความขัดแย้ง'}",
                f"- **ความไม่สมดุล (งบ/กลุ่มโครงการ vs ผลลัพธ์):** {'❌ ' + cc['imbalance_detail'] if cc['budget_outcome_imbalance'] else '✅ ไม่พบความไม่สมดุลรุนแรง'}",
                f"- **ปัจจัยคะแนน IP ({r['ip_misalignment_score']:.1f}):** {r['ip_score_drivers']}",
                "",
                "### 3) Top 3 Red Flags และความเห็นจากส่วนที่ 3 ของรายงาน",
                "",
            ]
        )

        if s3["s3_red_flags_list"]:
            for idx_rf, rf in enumerate(s3["s3_red_flags_list"], start=1):
                lines.append(f"{idx_rf}. {rf}")
        else:
            lines.append("- *(ส่วนที่ 3 ของรายงานไม่ได้จัดหัวข้อ Top 3 Red Flags แยกไว้ — โปรดดูรายการปัญหาเชิงโครงสร้างในข้อ 1–2 ด้านบน)*")

        if s3["s3_crosscheck_list"]:
            lines.append("")
            lines.append("**ประเด็น Cross-check ที่ระบุในส่วนที่ 3:**")
            for note in s3["s3_crosscheck_list"][:4]:
                lines.append(f"- {note}")

        lines.extend(["", "---", ""])

    path.write_text("\n".join(lines), encoding="utf-8")
    return len(selected)


def write_portfolio_stats_summary(
    records: list[dict[str, Any]],
    pending_rows: list[dict[str, str]],
    path: Path,
) -> None:
    """สร้างไฟล์ portfolio_stats_summary.md ตารางสถิติภาพรวมและความถี่ปัญหา"""
    n = len(records)
    total_all = n + len(pending_rows)

    def pct_str(c: int, denom: int) -> str:
        return f"{(c / denom * 100.0):.1f}%" if denom > 0 else "0.0%"

    def med_or_dash(vals: list[float | None]) -> str:
        clean = [v for v in vals if v is not None and not math.isnan(v) and not math.isinf(v)]
        return fmt_num(statistics.median(clean)) if clean else "-"

    def mean_or_dash(vals: list[float | None]) -> str:
        clean = [v for v in vals if v is not None and not math.isnan(v) and not math.isinf(v)]
        return fmt_num(statistics.mean(clean)) if clean else "-"

    n_success = sum(1 for r in records if r["run_status"] == "SUCCESS")
    n_partial = sum(1 for r in records if r["run_status"] == "PARTIAL")

    lines: list[str] = [
        "# สรุปสถิติภาพรวมพอร์ตโฟลิโอการตรวจสอบ Impact Pathway และ CBA",
        "",
        f"- **วันที่ประมวลผล:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **จำนวนโครงการทั้งหมดใน `batch_status.csv`:** `{total_all}` โครงการ",
        f"  - ตรวจเสร็จสมบูรณ์ (`SUCCESS`): `{n_success}` โครงการ",
        f"  - ตรวจบางส่วน (`PARTIAL` — ขาดไฟล์ PPTX): `{n_partial}` โครงการ",
        f"  - รอตรวจสอบ (`PENDING` — Excel ไม่ตรงเทมเพลต ไม่มีไฟล์รายงาน): `{len(pending_rows)}` โครงการ",
        f"- **ฐานข้อมูลที่นำมาคำนวณสถิติและจัดอันดับ:** `{n}` โครงการ (ทุกโครงการที่มีไฟล์ `*_audit_report.md`)",
        "",
    ]
    if pending_rows:
        lines.append("> **หมายเหตุโครงการที่ยังไม่เข้าเกณฑ์จัดอันดับ (`PENDING`):**")
        for pr in pending_rows:
            lines.append(
                f"> - `{pr.get('program_group', '')}` / `{pr.get('project_folder', '')}` — "
                f"ชีต `{pr.get('excel_sheet_used', '')}` ({pr.get('excel_formula_count', '')}) | สถานะ: `{pr.get('selection_status', '')}`"
            )
        lines.append("")

    # 1. Scoring Rubric & Risk Tier Overview
    lines.extend(
        [
            "## 1. เกณฑ์การให้คะแนนความรุนแรงและสรุปจำนวนโครงการแต่ละ Risk Tier",
            "",
            "- **CBA Error Score (0–100):** ประเมินจากเกณฑ์ CBA ที่ไม่ผ่าน (ข้อ 1, 5, 6, 7, 8, 9, 10 โดยเฉพาะข้อ 9 NPV/BCR ขัดแย้ง และข้อ 10 ที่เกินเพดาน BCR จริง), เตือนหน่วยเดือน/ปี, การพลิกเครื่องหมาย Ex-Post NPV (+→-) ในระดับ 2B, การร่วงของ Ex-Ante BCR, ความคลาดเคลื่อนระหว่าง Reported vs Level 1, และกรณี Ex-Ante NPV ระดับ 2B ติดลบ",
            "- **IP Misalignment Score (0–100):** ประเมินจากจำนวนข้อย่อยที่ผิดในตาราง IP 11 แถว (ให้น้ำหนักเพิ่มในช่อง Impact, Users/Changes, Output, Timeline, งบประมาณ), ความขัดแย้ง Cross-check ข้อ 2–4 ระหว่าง IP กับ Excel CBA, ความไม่สมดุลระหว่างงบประมาณ/กลุ่มโครงการกับผลลัพธ์คาดการณ์, และการขาดไฟล์ PPTX",
            "- **เกณฑ์จัดกลุ่ม Risk Tier (จาก Total Severity = CBA + IP, เต็ม 200):**",
            "  - **Critical:** Total >= 135 หรือ (CBA >= 80 และ IP >= 55) หรือ CBA >= 95 หรือ IP >= 85",
            "  - **High:** Total >= 100 หรือ CBA >= 70 หรือ IP >= 60",
            "  - **Moderate:** Total >= 65",
            "  - **Low:** Total < 65",
            "",
            "| Risk Tier | จำนวนโครงการ | ร้อยละ | เฉลี่ย Total Severity | เฉลี่ย CBA Score | เฉลี่ย IP Score | ลักษณะเด่น |",
            "| :--- | :---: | :---: | :---: | :---: | :---: | :--- |",
        ]
    )
    tier_desc = {
        "Critical": "ต้องเรียกปรับแก้ใหญ่ทั้งระบบ / คำนวณ CBA ผิดฐานรากหรือ IP ขัดแย้งรุนแรง",
        "High": "มีจุดบกพร่องสำคัญหลายข้อใน CBA หรือ IP ต้องแก้ไขก่อนรับรองผล",
        "Moderate": "มีจุดผิดพลาดปานกลาง (เช่น ปีฐาน กรอบเวลา ช่อง Impact) แก้ไขเฉพาะจุดได้",
        "Low": "สอดคล้องตามเกณฑ์ส่วนใหญ่ ปรับแก้รายละเอียดเล็กน้อย",
        "Incomplete-Data": "Excel ว่าง/ไม่มีรายการต้นทุนหรือผลประโยชน์/ไม่มีผลคำนวณ — ยังประเมินเชิงลึกไม่ได้ (ไม่นับเป็น Critical)",
    }
    for tier in RISK_TIER_ORDER:
        sub = [r for r in records if r["risk_tier"] == tier]
        lines.append(
            f"| **{tier}** | {len(sub)} | {pct_str(len(sub), n)} | "
            f"{mean_or_dash([r['total_severity_score'] for r in sub])} | "
            f"{mean_or_dash([r['cba_error_score'] for r in sub])} | "
            f"{mean_or_dash([r['ip_misalignment_score'] for r in sub])} | {tier_desc[tier]} |"
        )
    lines.append("")

    # 2. Breakdown by program_group
    lines.extend(
        [
            "## 2. สถิติแยกตามชุดโครงการ (`program_group`)",
            "",
            "| Program Group | ทั้งหมด | Critical | High | Moderate | Low | เฉลี่ย Severity | เฉลี่ย CBA | เฉลี่ย IP | Ex-Post Sign Flip | หน่วยเดือน/ปี |",
            "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
        ]
    )
    for pg in sorted({r["program_group"] for r in records}):
        sub = [r for r in records if r["program_group"] == pg]
        c_crit = sum(1 for r in sub if r["risk_tier"] == "Critical")
        c_high = sum(1 for r in sub if r["risk_tier"] == "High")
        c_mod = sum(1 for r in sub if r["risk_tier"] == "Moderate")
        c_low = sum(1 for r in sub if r["risk_tier"] == "Low")
        c_flip = sum(1 for r in sub if r["ex_post_sign_flip"])
        c_unit = sum(1 for r in sub if r["unit_month_year_flag"])
        lines.append(
            f"| **{pg}** | {len(sub)} | {c_crit} ({pct_str(c_crit, len(sub))}) | {c_high} ({pct_str(c_high, len(sub))}) | "
            f"{c_mod} | {c_low} | {mean_or_dash([r['total_severity_score'] for r in sub])} | "
            f"{mean_or_dash([r['cba_error_score'] for r in sub])} | {mean_or_dash([r['ip_misalignment_score'] for r in sub])} | "
            f"{c_flip} ({pct_str(c_flip, len(sub))}) | {c_unit} |"
        )
    lines.append("")

    # 3. Breakdown by group (AppTech / Upscale / ศูนย์ถ่ายทอดเทคโนโลยี)
    lines.extend(
        [
            "## 3. สถิติแยกตามกลุ่มประเภทโครงการ บพท. (`group`)",
            "",
            "| กลุ่มโครงการ | ทั้งหมด | Critical | High | Moderate | Low | เฉลี่ย Severity | Median Rep Ex-Ante BCR | Median L2B Ex-Ante BCR | Ex-Post Sign Flip |",
            "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
        ]
    )
    for grp in ["AppTech", "Upscale", "ศูนย์ถ่ายทอดเทคโนโลยี"]:
        sub = [r for r in records if r["group"] == grp]
        if not sub:
            continue
        c_crit = sum(1 for r in sub if r["risk_tier"] == "Critical")
        c_high = sum(1 for r in sub if r["risk_tier"] == "High")
        c_mod = sum(1 for r in sub if r["risk_tier"] == "Moderate")
        c_low = sum(1 for r in sub if r["risk_tier"] == "Low")
        c_flip = sum(1 for r in sub if r["ex_post_sign_flip"])
        lines.append(
            f"| **{grp}** | {len(sub)} | {c_crit} ({pct_str(c_crit, len(sub))}) | {c_high} ({pct_str(c_high, len(sub))}) | "
            f"{c_mod} | {c_low} | {mean_or_dash([r['total_severity_score'] for r in sub])} | "
            f"{med_or_dash([r['rep_ex_ante_bcr'] for r in sub])} | {med_or_dash([r['l2b_ex_ante_bcr'] for r in sub])} | "
            f"{c_flip} ({pct_str(c_flip, len(sub))}) |"
        )
    lines.append("")

    # 4. Quantitative CBA Shift Summary
    lines.extend(
        [
            "## 4. ภาพรวมผลกระทบเชิงตัวเลข CBA (Reported vs Level 1 vs Level 2B)",
            "",
            "| ตัวชี้วัด CBA (ทุกโครงการที่ตรวจแล้ว) | Reported (Excel) | Level 1 (Re-calc 2568) | Level 2B (ปรับเกณฑ์เข้ม) |",
            "| :--- | :---: | :---: | :---: |",
            f"| Median Ex-Post BCR | {med_or_dash([r['rep_ex_post_bcr'] for r in records])} | {med_or_dash([r['l1_ex_post_bcr'] for r in records])} | {med_or_dash([r['l2b_ex_post_bcr'] for r in records])} |",
            f"| Median Ex-Ante BCR | {med_or_dash([r['rep_ex_ante_bcr'] for r in records])} | {med_or_dash([r['l1_ex_ante_bcr'] for r in records])} | {med_or_dash([r['l2b_ex_ante_bcr'] for r in records])} |",
            f"| Median Ex-Post NPV (บาท) | {med_or_dash([r['rep_ex_post_npv'] for r in records])} | {med_or_dash([r['l1_ex_post_npv'] for r in records])} | {med_or_dash([r['l2b_ex_post_npv'] for r in records])} |",
            f"| Median Ex-Ante NPV (บาท) | {med_or_dash([r['rep_ex_ante_npv'] for r in records])} | {med_or_dash([r['l1_ex_ante_npv'] for r in records])} | {med_or_dash([r['l2b_ex_ante_npv'] for r in records])} |",
            f"| จำนวนโครงการที่ Ex-Post NPV ติดลบ (< 0) | {sum(1 for r in records if (r['rep_ex_post_npv'] or 0) < 0)} | {sum(1 for r in records if (r['l1_ex_post_npv'] or 0) < 0)} | {sum(1 for r in records if (r['l2b_ex_post_npv'] or 0) < 0)} |",
            f"| จำนวนโครงการที่ Ex-Ante NPV ติดลบ (< 0) | {sum(1 for r in records if (r['rep_ex_ante_npv'] or 0) < 0)} | {sum(1 for r in records if (r['l1_ex_ante_npv'] or 0) < 0)} | {sum(1 for r in records if (r['l2b_ex_ante_npv'] or 0) < 0)} |",
            "",
        ]
    )

    # 5. CBA Criteria & Severe Indicator Frequency
    lines.extend(
        [
            "## 5. ความถี่ปัญหาด้าน CBA (ประเด็นที่ 1: มองการคำนวณ CBA ไม่ขาด/ผิดพลาด)",
            "",
            "| ประเด็นความผิดพลาด CBA | จำนวน (ฐานทั้งหมด) | ร้อยละ | Apptech-68 | UpScale-68 | Export-68 |",
            "| :--- | :---: | :---: | :---: | :---: | :---: |",
        ]
    )
    cba_stat_rows = [
        (f"ข้อ {q}: {CBA_CRITERIA_NAMES[q]} (❌)", lambda r, qq=q: r[f"cba_q{qq}"] == "❌")
        for q in (1, 5, 6, 7, 8, 9, 10)
    ] + [
        ("ข้อ 10 (เจาะลึก): BCR เกินเพดานกลุ่มจริง", lambda r: r["q10_exceeds_bcr_ceiling"]),
        ("ข้อ 10 (เจาะลึก): IRR เกินเพดานกลุ่มจริง", lambda r: r["q10_exceeds_irr_ceiling"]),
        ("เตือนหน่วยเวลา (หน่วยต่อเดือน vs ผลสุทธิต่อปี)", lambda r: r["unit_month_year_flag"]),
        ("Ex-Post NPV พลิกจากบวกเป็นลบ (Sign Flip ในระดับ 2B)", lambda r: r["ex_post_sign_flip"]),
        ("Ex-Ante BCR ลดลง >= 50% (Reported → L2B)", lambda r: r["ex_ante_bcr_drop_pct"] is not None and r["ex_ante_bcr_drop_pct"] >= 50.0),
        ("ค่าที่รายงานใน Excel ไม่ตรง Re-calc ระดับ 1 (>=20%)", lambda r: r["rep_vs_l1_mismatch"]),
    ]
    cba_stat_rows.sort(key=lambda item: sum(1 for r in records if item[1](r)), reverse=True)
    for lbl, fn in cba_stat_rows:
        c_all = sum(1 for r in records if fn(r))
        c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and fn(r))
        c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and fn(r))
        c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and fn(r))
        lines.append(f"| {lbl} | {c_all} | {pct_str(c_all, n)} | {c_app} | {c_up} | {c_ex} |")
    lines.append("")

    # 6. Impact Pathway & Cross-check Frequency
    lines.extend(
        [
            "## 6. ความถี่ปัญหาด้าน Impact Pathway และ Cross-check (ประเด็นที่ 2: เขียน IP ไม่ตรงงาน/ทุน)",
            "",
            "### 6.1 ความถี่ข้อผิดพลาดในตาราง Impact Pathway (11 ข้อย่อย)",
            "",
            "| หัวข้อ Impact Pathway | จำนวนที่ผิด (ฐานทั้งหมด) | ร้อยละ | Apptech-68 | UpScale-68 | Export-68 | AppTech | Upscale | ศูนย์ถ่ายทอดฯ |",
            "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
        ]
    )
    ip_counts = []
    for code, lbl in IP_ITEMS:
        fn = lambda r, c=code: r["_internal"]["ip"]["ip_item_status"].get(c, False)
        ip_counts.append((sum(1 for r in records if fn(r)), code, lbl, fn))
    ip_counts.sort(key=lambda x: x[0], reverse=True)
    for cnt, code, lbl, fn in ip_counts:
        c_app_pg = sum(1 for r in records if r["program_group"] == "Apptech-68" and fn(r))
        c_up_pg = sum(1 for r in records if r["program_group"] == "UpScale-68" and fn(r))
        c_ex_pg = sum(1 for r in records if r["program_group"] == "Export-68" and fn(r))
        c_g1 = sum(1 for r in records if r["group"] == "AppTech" and fn(r))
        c_g2 = sum(1 for r in records if r["group"] == "Upscale" and fn(r))
        c_g3 = sum(1 for r in records if r["group"] == "ศูนย์ถ่ายทอดเทคโนโลยี" and fn(r))
        lines.append(f"| {lbl} | {cnt} | {pct_str(cnt, n)} | {c_app_pg} | {c_up_pg} | {c_ex_pg} | {c_g1} | {c_g2} | {c_g3} |")
    lines.append("")

    lines.extend(
        [
            "### 6.2 ความขัดแย้ง Cross-check (ข้อ 2–4) และความไม่สมดุลกับงบ/กลุ่มโครงการ",
            "",
            "| ประเด็น Cross-check / ความไม่สมดุล | จำนวนที่พบ | ร้อยละ | Apptech-68 | UpScale-68 | Export-68 |",
            "| :--- | :---: | :---: | :---: | :---: | :---: |",
        ]
    )
    cc_items = [
        ("Cross-check ข้อ 2: กรอบระยะเวลาใน Excel ไม่ตรงปีงบ/IP", lambda r: r["cc2_period_mismatch"]),
        ("Cross-check ข้อ 3: ต้นทุนใน Excel ไม่สอดคล้องกับงบใน IP 1.1", lambda r: r["cc3_cost_mismatch"]),
        ("Cross-check ข้อ 4: กลุ่ม Users ใน IP ไม่สอดคล้องกับรายการผลประโยชน์", lambda r: r["cc4_user_benefit_mismatch"]),
        ("ความไม่สมดุลระหว่างงบ/กลุ่มโครงการกับผลลัพธ์คาดการณ์", lambda r: r["budget_outcome_imbalance"]),
        ("กลุ่มโครงการใน IP ไม่ตรงชุดทุน (เช่น UpScale-68/Export-68 → AppTech)", lambda r: r["group_vs_program_mismatch"]),
        ("ไม่กรอกรหัส NRIIS หรือชื่อโครงการในไฟล์ Excel (Placeholder)", lambda r: r["_internal"]["cc"]["placeholder_metadata"]),
        ("ขาดไฟล์ PPTX Impact Pathway (PARTIAL)", lambda r: r["ip_missing_pptx"]),
    ]
    for lbl, fn in cc_items:
        c_all = sum(1 for r in records if fn(r))
        c_app = sum(1 for r in records if r["program_group"] == "Apptech-68" and fn(r))
        c_up = sum(1 for r in records if r["program_group"] == "UpScale-68" and fn(r))
        c_ex = sum(1 for r in records if r["program_group"] == "Export-68" and fn(r))
        lines.append(f"| {lbl} | {c_all} | {pct_str(c_all, n)} | {c_app} | {c_up} | {c_ex} |")
    lines.append("")

    # 7. Top 15 Projects Table
    lines.extend(
        [
            "## 7. รายชื่อ Top 15 โครงการที่มีคะแนนความรุนแรงสูงสุด",
            "",
            "| อันดับ | Risk Tier | Severity (CBA / IP) | ชุดทุน | กลุ่ม | โครงการ | CBA ผิด | IP ผิด | Ex-Ante BCR (Rep → L2B) | ประเด็นวิกฤตสำคัญ |",
            "| :---: | :---: | :---: | :---: | :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for r in records[:15]:
        flags = []
        if r["cba_q9"] == "❌":
            flags.append("NPV/BCRขัดแย้ง")
        if r["unit_month_year_flag"]:
            flags.append("หน่วยเดือน/ปี")
        if r["ex_post_sign_flip"]:
            flags.append("SignFlip")
        if r["rep_vs_l1_mismatch"]:
            flags.append("Rep≠L1")
        if r["l2b_ex_ante_npv"] is not None and r["l2b_ex_ante_npv"] < 0:
            flags.append("L2Bติดลบ")
        if r["cc3_cost_mismatch"]:
            flags.append("CC3ต้นทุน")
        if r["ip_missing_pptx"]:
            flags.append("ขาดPPTX")
        lines.append(
            f"| {r['rank']} | **{r['risk_tier']}** | **{r['total_severity_score']:.1f}** ({r['cba_error_score']:.0f}/{r['ip_misalignment_score']:.0f}) | "
            f"{r['program_group']} | {r['group']} | {r['project_folder']} | {r['cba_fail_count']}/7 | {r['ip_fail_count']}/11 | "
            f"{fmt_num(r['rep_ex_ante_bcr'])} → {fmt_num(r['l2b_ex_ante_bcr'])} | {', '.join(flags) or '-'} |"
        )
    lines.append("")

    path.write_text("\n".join(lines), encoding="utf-8")


# =============================================================================
# Main Execution
# =============================================================================


def main() -> None:
    if not BATCH_CSV.exists():
        raise FileNotFoundError(f"ไม่พบไฟล์ {BATCH_CSV}")

    OUT_DIR.mkdir(parents=True, exist_ok=True)

    with BATCH_CSV.open("r", encoding="utf-8-sig", newline="") as f:
        csv_rows = list(csv.DictReader(f))

    records: list[dict[str, Any]] = []
    pending_rows: list[dict[str, str]] = []

    for row in csv_rows:
        rec = process_project_row(row)
        if rec is None:
            pending_rows.append(row)
        else:
            records.append(rec)

    # ตัดโครงการซ้ำ (NRIIS ที่ถูกต้อง + ชื่อโครงการเดียวกัน) เก็บรายการแรกตามลำดับใน CSV
    seen: dict[tuple[str, str], str] = {}
    unique_records: list[dict[str, Any]] = []
    duplicates: list[dict[str, Any]] = []
    for rec in records:
        code = rec["nriis_code"]
        valid_code = bool(code) and "ระบุ" not in code and "(" not in code
        key = (code, rec["project_title"])
        if valid_code and rec["project_title"] and "ระบุ" not in rec["project_title"]:
            if key in seen:
                rec["duplicate_of"] = seen[key]
                duplicates.append(rec)
                continue
            seen[key] = rec["project_folder"]
        unique_records.append(rec)
    records = unique_records
    if duplicates:
        print("ตัดโครงการซ้ำออก:", [(d["project_folder"], "ซ้ำกับ", d["duplicate_of"]) for d in duplicates])

    # เรียงลำดับตาม Risk Tier -> คะแนนความรุนแรงสูงสุด -> CBA score -> IP score -> ชื่อโฟลเดอร์
    tier_rank = {t: i for i, t in enumerate(RISK_TIER_ORDER)}
    records.sort(
        key=lambda r: (
            tier_rank.get(r["risk_tier"], 99),
            -r["total_severity_score"],
            -r["cba_error_score"],
            -r["ip_misalignment_score"],
            r["project_folder"],
        )
    )
    for idx, rec in enumerate(records, start=1):
        rec["rank"] = idx

    critical_records = [r for r in records if r["risk_tier"] == "Critical"]
    freq_rows = build_frequency_summary_rows(records, pending_rows)

    csv_path = OUT_DIR / "master_audit_matrix.csv"
    xlsx_path = OUT_DIR / "master_audit_matrix.xlsx"
    dossier_path = OUT_DIR / "critical_projects_dossier.md"
    stats_path = OUT_DIR / "portfolio_stats_summary.md"

    write_master_csv(records, csv_path)
    xlsx_engine = write_master_xlsx(records, critical_records, freq_rows, xlsx_path)
    dossier_cnt = write_critical_dossier(records, dossier_path)
    write_portfolio_stats_summary(records, pending_rows, stats_path)

    # Console Summary
    tier_counts = Counter(r["risk_tier"] for r in records)
    print("=" * 88)
    print(f"สรุปผลการคัดกรองพอร์ตโฟลิโอ (ตรวจแล้ว {len(records)} โครงการ / รอตรวจ {len(pending_rows)} โครงการ)")
    print("=" * 88)
    print("จำนวนโครงการแยกตาม Risk Tier:")
    for tier in RISK_TIER_ORDER:
        cnt = tier_counts.get(tier, 0)
        pct = (cnt / len(records) * 100.0) if records else 0.0
        print(f"  - {tier:<10}: {cnt:2d} โครงการ ({pct:5.1f}%)")

    print("\nTop 10 โครงการที่มีปัญหาสูงสุด:")
    print(f"{'#':>2} | {'Tier':<8} | {'Total':>5} ({'CBA':>4}/{'IP':>4}) | {'ProgGrp':<10} | {'CBAx':>4} | {'IPx':>4} | โครงการ")
    print("-" * 88)
    for r in records[:10]:
        print(
            f"{r['rank']:>2} | {r['risk_tier']:<8} | {r['total_severity_score']:>5.1f} "
            f"({r['cba_error_score']:>4.0f}/{r['ip_misalignment_score']:>4.0f}) | "
            f"{r['program_group']:<10} | {r['cba_fail_count']:>2}/7 | {r['ip_fail_count']:>2}/11 | "
            f"{r['project_folder']}"
        )

    print("\nไฟล์ที่ส่งออกเรียบร้อย:")
    print(f"  1. {xlsx_path} (engine: {xlsx_engine})")
    print(f"  2. {csv_path}")
    print(f"  3. {dossier_path} ({dossier_cnt} โครงการ)")
    print(f"  4. {stats_path}")


if __name__ == "__main__":
    main()
