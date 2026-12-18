import argparse
import csv
import gc
import re
import time
import traceback
import warnings
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from audit_crew import run_single_project, pick_best_xlsx
from cba_engine import select_cba_sheet
from extractors import iter_project_files, get_report_paths

warnings.filterwarnings("ignore")

RAW_DIR = Path("data/raw")
PROCESSED_DIR = Path("data/processed")
ERROR_LOG = PROCESSED_DIR / "audit_error.log"
SUMMARY_CSV = PROCESSED_DIR / "batch_status.csv"

CSV_FIELDS = [
    # 1. กลุ่มชุดโครงการและข้อมูลโครงการ
    "program_group",
    "project_folder",
    "nriis_code",
    "project_title",
    "group",
    # 2. Checklist ความครบถ้วนของเอกสารต้นทาง + ชีต Excel ที่เลือก
    "has_pptx",
    "has_xlsx",
    "has_extra",
    "doc_score",
    "doc_status",
    "missing_files",
    "other_files_warning",
    "excel_sheet_used",
    "excel_formula_count",
    # 3. Checklist ความครบถ้วนของงานตรวจสอบและการคัดเลือก
    "ip_audit_status",
    "cba_audit_status",
    "run_status",
    "audit_badge",
    "selection_status",
    "elapsed_sec",
    "timestamp",
    "report_path",
    "error_message",
]


def find_all_projects(raw_dir: Path) -> list[tuple[str, Path]]:
    """
    สแกนโครงสร้าง 2 ชั้น: data/raw/<program_group>/<project_folder>/
    คืนค่ารายการ (ชื่อกลุ่ม program_group, Path โฟลเดอร์โครงการ)
    """
    if not raw_dir.exists():
        raise FileNotFoundError(f"ไม่พบโฟลเดอร์ {raw_dir}")

    projects = []
    warnings_flat = []

    group_dirs = [
        d for d in sorted(raw_dir.iterdir(), key=lambda p: p.name.lower())
        if d.is_dir() and not d.name.startswith((".", "_"))
    ]

    for g_dir in group_dirs:
        # เตือนกรณีเผลอวางไฟล์ .xlsx/.pptx ไว้ชั้นที่ 1 โดยไม่ได้ซ้อนไว้ในโฟลเดอร์โครงการ
        direct_project_files = [
            f for f in g_dir.iterdir()
            if f.is_file() and f.suffix.lower() in {".xlsx", ".pptx"} and not f.name.startswith(("~$", "."))
        ]
        proj_dirs = [
            p for p in sorted(g_dir.iterdir(), key=lambda p: p.name.lower())
            if p.is_dir() and not p.name.startswith((".", "_"))
        ]

        if direct_project_files and not proj_dirs:
            warnings_flat.append(g_dir.name)
            continue

        for p_dir in proj_dirs:
            projects.append((g_dir.name, p_dir))

    if warnings_flat:
        print("⚠️ คำเตือน: พบโฟลเดอร์ชั้นที่ 1 ที่มีไฟล์ .xlsx/.pptx วางอยู่โดยตรง (ยังไม่ได้ย้ายเข้าโฟลเดอร์กลุ่ม 2 ชั้น):")
        for name in warnings_flat:
            print(f"   - data/raw/{name}/  (กรุณาย้ายเข้าไปไว้ใน data/raw/<ชื่อกลุ่ม>/{name}/)")
        print()

    return projects


def peek_excel_info(xlsx_path: Path) -> tuple[str, str, str, str]:
    """เลือกชีต CBA อัตโนมัติแล้วแอบอ่านรหัส NRIIS (E1), ชื่อโครงการ (C1), ชื่อชีต และจำนวนสูตร"""
    try:
        sheet_name, formula_count = select_cba_sheet(xlsx_path)
        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        ws = wb[sheet_name]
        row1 = next(ws.iter_rows(min_row=1, max_row=1, max_col=6, values_only=True), ())
        wb.close()
        title = str(row1[2]).strip() if len(row1) > 2 and row1[2] else ""
        code = str(row1[4]).strip() if len(row1) > 4 and row1[4] else ""
        f_txt = str(formula_count) if formula_count >= 0 else "ไม่ตรงเทมเพลต"
        return code, title, sheet_name, f_txt
    except Exception:
        return "", "", "อ่านไฟล์ไม่ได้", "-"


def inspect_documents(folder: Path) -> dict:
    """ตรวจสอบ Checklist ความครบถ้วนของไฟล์ต้นทางทั้ง 3 ประเภท (ค้นหาลึกถึงโฟลเดอร์ย่อย)"""
    files = iter_project_files(folder)

    pptx_files = [f for f in files if f.suffix.lower() == ".pptx"]
    xlsx_files = [f for f in files if f.suffix.lower() == ".xlsx"]
    extra_files = [f for f in files if f.suffix.lower() in {".docx", ".pdf"}]
    other_files = [
        str(f.relative_to(folder))
        for f in files
        if f.suffix.lower() in {".ppt", ".xls", ".doc", ".jpg", ".jpeg", ".png"}
    ]

    has_pptx = len(pptx_files) > 0
    has_xlsx = len(xlsx_files) > 0
    has_extra = len(extra_files) > 0

    score = int(has_pptx) + int(has_xlsx) + int(has_extra)

    missing = []
    if not has_pptx:
        missing.append("PPTX")
    if not has_xlsx:
        missing.append("XLSX")
    if not has_extra:
        missing.append("เอกสารเสริม(DOCX/PDF)")

    if score == 3:
        doc_status = "ครบ 3 ไฟล์"
    elif has_pptx and has_xlsx:
        doc_status = "ครบไฟล์หลัก (ขาดเอกสารเสริม)"
    else:
        doc_status = "ไฟล์หลักไม่ครบ"

    best_xlsx = pick_best_xlsx(xlsx_files)
    if best_xlsx is not None:
        nriis_code, project_title, sheet_used, formula_cnt = peek_excel_info(best_xlsx)
    else:
        nriis_code, project_title, sheet_used, formula_cnt = "", "", "-", "-"

    return {
        "has_pptx_bool": has_pptx,
        "has_xlsx_bool": has_xlsx,
        "has_extra_bool": has_extra,
        "has_core_bool": has_pptx and has_xlsx,
        "has_pptx": "มี" if has_pptx else "ขาด",
        "has_xlsx": "มี" if has_xlsx else "ขาด",
        "has_extra": "มี" if has_extra else "ขาด",
        "doc_score": f"{score}/3",
        "doc_status": doc_status,
        "missing_files": ", ".join(missing) if missing else "-",
        "other_files_warning": ", ".join(other_files) if other_files else "-",
        "excel_sheet_used": sheet_used,
        "excel_formula_count": formula_cnt,
        "nriis_code": nriis_code,
        "project_title": project_title,
    }


def extract_report_meta(md_path: Path) -> dict:
    """ดึงสถานะและข้อมูลสรุปจากไฟล์ .md ที่มีอยู่แล้ว"""
    meta = {"nriis_code": "", "project_title": "", "group": "", "audit_badge": ""}
    if not md_path.exists():
        return meta

    text = md_path.read_text(encoding="utf-8", errors="ignore")

    m_nriis = re.search(r"รหัส NRIIS.*?:\*\*\s*(.+)", text)
    if m_nriis and m_nriis.group(1).strip() != "-":
        meta["nriis_code"] = m_nriis.group(1).strip()

    m_title = re.search(r"ชื่อโครงการ:\*\*\s*(.+)", text)
    if m_title:
        meta["project_title"] = m_title.group(1).strip()

    m_group = re.search(r"กลุ่มประเภทโครงการ.*?:\*\*\s*(.+)", text)
    if m_group:
        meta["group"] = m_group.group(1).strip()

    for badge in ["🔴 ต้องปรับแก้ใหญ่", "🟡 ผ่านแบบมีเงื่อนไข", "🟢 ผ่านเกณฑ์สมบูรณ์", "🔴", "🟡", "🟢"]:
        if badge in text:
            meta["audit_badge"] = badge
            break

    return meta


def compute_selection_status(doc_info: dict, run_status: str) -> str:
    """จัดหมวดความพร้อมสำหรับคัดเลือกโครงการ"""
    if run_status == "SUCCESS":
        if doc_info["doc_score"] == "3/3":
            return "พร้อมคัดเลือก (ครบสมบูรณ์)"
        elif doc_info["has_core_bool"]:
            return "พร้อมคัดเลือก (ขาดเอกสารเสริม)"
        return "ตรวจบางส่วน (ไฟล์หลักไม่ครบ)"
    if run_status == "PARTIAL":
        return "ตรวจบางส่วน (ไฟล์หลักไม่ครบ)"
    if not doc_info["has_core_bool"]:
        return "ไม่พร้อม (ไฟล์หลักไม่ครบ)"
    if run_status == "ERROR":
        return "ต้องตรวจสอบ Error"
    return "รอตรวจ AI"


def build_row(
    program_group: str,
    project_name: str,
    doc_info: dict,
    existing: dict,
    md_path: Path,
    run_status=None,
    elapsed=None,
    err_msg="",
) -> dict:
    report_exists = md_path.exists()
    rep_meta = extract_report_meta(md_path) if report_exists else {}

    if run_status is None:
        if report_exists:
            run_status = "SUCCESS" if doc_info["has_core_bool"] else "PARTIAL"
        elif not doc_info["has_core_bool"]:
            run_status = "SKIPPED_MISSING_CORE"
        else:
            run_status = existing.get("run_status") or "PENDING"

    if report_exists:
        ip_status = "เสร็จแล้ว" if doc_info["has_pptx_bool"] else "ขาดไฟล์ PPTX"
        cba_status = "เสร็จแล้ว" if doc_info["has_xlsx_bool"] else "ขาดไฟล์ Excel"
    else:
        ip_status = "ยังไม่ตรวจ" if doc_info["has_pptx_bool"] else "ขาดไฟล์ PPTX"
        cba_status = "ยังไม่ตรวจ" if doc_info["has_xlsx_bool"] else "ขาดไฟล์ Excel"

    return {
        "program_group": program_group,
        "project_folder": project_name,
        "nriis_code": doc_info["nriis_code"] or rep_meta.get("nriis_code") or existing.get("nriis_code", ""),
        "project_title": doc_info["project_title"] or rep_meta.get("project_title") or existing.get("project_title", ""),
        "group": rep_meta.get("group") or existing.get("group", ""),
        "has_pptx": doc_info["has_pptx"],
        "has_xlsx": doc_info["has_xlsx"],
        "has_extra": doc_info["has_extra"],
        "doc_score": doc_info["doc_score"],
        "doc_status": doc_info["doc_status"],
        "missing_files": doc_info["missing_files"],
        "other_files_warning": doc_info["other_files_warning"],
        "excel_sheet_used": doc_info["excel_sheet_used"],
        "excel_formula_count": doc_info["excel_formula_count"],
        "ip_audit_status": ip_status,
        "cba_audit_status": cba_status,
        "run_status": run_status,
        "audit_badge": rep_meta.get("audit_badge") or existing.get("audit_badge", ""),
        "selection_status": compute_selection_status(doc_info, run_status),
        "elapsed_sec": elapsed if elapsed is not None else existing.get("elapsed_sec", ""),
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S") if elapsed is not None else existing.get("timestamp", ""),
        "report_path": str(md_path) if report_exists else "",
        "error_message": err_msg,
    }


def load_existing_summary() -> dict[tuple[str, str], dict]:
    if not SUMMARY_CSV.exists():
        return {}
    records = {}
    with SUMMARY_CSV.open("r", newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            p_folder = row.get("project_folder")
            if p_folder:
                p_group = row.get("program_group", "")
                records[(p_group, p_folder)] = row
    return records


def save_summary_csv(records: dict[tuple[str, str], dict]):
    SUMMARY_CSV.parent.mkdir(parents=True, exist_ok=True)
    ordered = sorted(
        records.values(),
        key=lambda r: (r.get("program_group", "").lower(), r.get("project_folder", "").lower()),
    )
    with SUMMARY_CSV.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(ordered)


def append_error_log(program_group: str, project_name: str, err_trace: str):
    ERROR_LOG.parent.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with ERROR_LOG.open("a", encoding="utf-8") as f:
        f.write(f"\n{'='*70}\n[{timestamp}] Group: {program_group} | Project: {project_name}\n{'='*70}\n")
        f.write(err_trace)


def main():
    parser = argparse.ArgumentParser(description="ระบบ Checklist เอกสารและรันตรวจสอบ Impact Pathway & CBA (รองรับหลายกลุ่ม)")
    parser.add_argument(
        "--scan-only",
        action="store_true",
        help="สแกนความครบถ้วนไฟล์และสถานะงานทุกกลุ่มลง CSV อย่างเดียว (ไม่รัน AI)",
    )
    parser.add_argument(
        "--group",
        nargs="+",
        help="เจาะจงชื่อกลุ่มโครงการ (program_group) ที่ต้องการรัน AI เช่น --group กลุ่มใหม่",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=5,
        help="จำนวนโครงการใหม่ที่จะรันในรอบนี้ (ค่าเริ่มต้น=5, ใส่ 0 เพื่อรันทั้งหมดที่เหลือ)",
    )
    parser.add_argument(
        "--only",
        nargs="+",
        help="ระบุชื่อโครงการเฉพาะ เช่น --only P04 หรือระบุพร้อมกลุ่ม --only กลุ่มใหม่/P04",
    )
    parser.add_argument(
        "--allow-partial",
        action="store_true",
        help="อนุญาตให้รันโครงการที่ขาดไฟล์หลัก (PPTX หรือ XLSX) ด้วย",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="บังคับรันใหม่ทับไฟล์รายงาน .md เดิม",
    )
    parser.add_argument(
        "--cooldown",
        type=int,
        default=3,
        help="หน่วงเวลาพักระหว่างโครงการ (วินาที)",
    )
    args = parser.parse_args()

    all_projects = find_all_projects(RAW_DIR)
    if not all_projects:
        print(f"⚠️ ไม่พบโฟลเดอร์โครงการในโครงสร้าง 2 ชั้นภายใต้ {RAW_DIR}/<ชื่อกลุ่ม>/<ชื่อโครงการ>/")
        return

    # 1. สแกนอัปเดต Checklist ของทุกกลุ่มลง batch_status.csv ก่อนเสมอ
    existing_records = load_existing_summary()
    doc_map = {}
    md_path_map = {}
    records = {}
    group_stats = defaultdict(lambda: {"total": 0, "full_3": 0, "core_2": 0, "missing_core": 0, "done": 0})

    for pgroup, folder in all_projects:
        pname = folder.name
        key = (pgroup, pname)
        md_path, _, _ = get_report_paths(folder, PROCESSED_DIR, program_group=pgroup)
        md_path_map[key] = md_path

        dinfo = inspect_documents(folder)
        doc_map[key] = dinfo

        st = group_stats[pgroup]
        st["total"] += 1
        if dinfo["doc_score"] == "3/3":
            st["full_3"] += 1
        elif dinfo["has_core_bool"]:
            st["core_2"] += 1
        else:
            st["missing_core"] += 1
        if md_path.exists():
            st["done"] += 1

        # รองรับข้อมูลเก่าจาก CSV เดิมที่อาจยังไม่มีคอลัมน์ program_group
        old_row = existing_records.get(key) or existing_records.get(("", pname), {})
        records[key] = build_row(pgroup, pname, dinfo, old_row, md_path)

    save_summary_csv(records)

    print(f"📋 สรุป Checklist แยกตามกลุ่มโครงการ ({len(all_projects)} โครงการ จาก {len(group_stats)} กลุ่ม):")
    for g_name, st in group_stats.items():
        print(
            f"   📁 [{g_name}] รวม {st['total']} | ครบ 3 ไฟล์: {st['full_3']} | "
            f"ครบหลัก 2/2: {st['core_2']} | ขาดไฟล์หลัก: {st['missing_core']} | ตรวจแล้ว: {st['done']}"
        )
    print(f"📄 อัปเดตตาราง Checklist รวมทุกกลุ่มแล้วที่: {SUMMARY_CSV}\n")

    if args.scan_only:
        print("✅ เสร็จสิ้นโหมด --scan-only สามารถเปิดไฟล์ CSV เพื่อตรวจสอบได้เลย")
        return

    # 2. กรองตาม --group (หากระบุ)
    pool = all_projects
    if args.group:
        wanted_groups = set(args.group)
        pool = [(g, f) for g, f in all_projects if g in wanted_groups]
        missing_groups = wanted_groups - {g for g, _ in pool}
        if missing_groups:
            print(f"⚠️ ไม่พบกลุ่มโครงการใน {RAW_DIR}: {', '.join(sorted(missing_groups))}")

    # 3. คัดเลือกโครงการที่จะรัน AI ในรอบนี้
    if args.only:
        wanted = set(args.only)
        selected = [
            (g, f) for g, f in pool
            if f.name in wanted or f"{g}/{f.name}" in wanted
        ]
        target_projects = [
            (g, f) for g, f in selected
            if doc_map[(g, f.name)]["doc_score"] != "0/3"
            and (args.force or not md_path_map[(g, f.name)].exists())
        ]
    else:
        candidates = []
        for g, f in pool:
            key = (g, f.name)
            md_path = md_path_map[key]
            dinfo = doc_map[key]
            if md_path.exists() and not args.force:
                continue
            if dinfo["doc_score"] == "0/3":
                continue
            if not dinfo["has_core_bool"] and not args.allow_partial:
                continue
            candidates.append((g, f))
        target_projects = candidates if args.limit <= 0 else candidates[: args.limit]

    if not target_projects:
        print("✅ ไม่มีโครงการค้างประมวลผลตามเงื่อนไขที่กำหนด")
        return

    total = len(target_projects)
    print(f"🚀 รอบนี้จะประมวลผล {total} โครงการ: {[f'{g}/{f.name}' for g, f in target_projects]}\n")

    batch_start = time.time()
    success_count = partial_count = fail_count = 0

    try:
        for idx, (pgroup, folder) in enumerate(target_projects, start=1):
            pname = folder.name
            key = (pgroup, pname)
            dinfo = doc_map[key]
            md_path = md_path_map[key]

            print(f"\n{'='*65}")
            print(f"▶️  [{idx}/{total}] [{pgroup}] {pname} | เอกสาร: {dinfo['doc_score']} ({dinfo['doc_status']}) | ชีต Excel: {dinfo['excel_sheet_used']}")
            print(f"{'='*65}")

            proj_start = time.time()
            try:
                run_single_project(str(folder), program_group=pgroup)
                elapsed = round(time.time() - proj_start, 1)
                status = "SUCCESS" if dinfo["has_core_bool"] else "PARTIAL"
                records[key] = build_row(pgroup, pname, dinfo, records[key], md_path, run_status=status, elapsed=elapsed)
                if status == "SUCCESS":
                    success_count += 1
                else:
                    partial_count += 1
                print(f"✅ [{idx}/{total}] เสร็จสิ้น ({status}): [{pgroup}] {pname} ({elapsed} วินาที)")

            except Exception as e:
                elapsed = round(time.time() - proj_start, 1)
                err_msg = f"{type(e).__name__}: {e}"
                append_error_log(pgroup, pname, traceback.format_exc())
                records[key] = build_row(
                    pgroup, pname, dinfo, records[key], md_path, run_status="ERROR", elapsed=elapsed, err_msg=err_msg
                )
                fail_count += 1
                print(f"❌ [{idx}/{total}] ล้มเหลว: [{pgroup}] {pname} -> {err_msg}")

            save_summary_csv(records)
            gc.collect()

            if idx < total and args.cooldown > 0:
                print(f"⏳ พักระบบ {args.cooldown} วินาที ก่อนเริ่มโครงการถัดไป...")
                time.sleep(args.cooldown)

    except KeyboardInterrupt:
        print("\n🛑 หยุดการทำงานกลางคัน (บันทึก Checklist ล่าสุดลง CSV เรียบร้อยแล้ว)")

    total_elapsed = round((time.time() - batch_start) / 60, 2)
    print(f"\n{'#'*65}")
    print(f"📊 สรุปรอบนี้ ({total_elapsed} นาที) | สำเร็จครบ: {success_count} | ตรวจบางส่วน: {partial_count} | Error: {fail_count}")
    print(f"📄 ตาราง Checklist รวมทุกกลุ่ม: {SUMMARY_CSV}")
    if fail_count > 0:
        print(f"🪵 รายละเอียด Error: {ERROR_LOG}")
    print(f"{'#'*65}")


if __name__ == "__main__":
    main()
