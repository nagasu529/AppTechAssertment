import re
import warnings
import openpyxl
import numpy as np

warnings.filterwarnings("ignore")

BENCHMARKS = {
    "AppTech": {"ex_post_bcr": 3.0, "ex_ante_bcr": 15.0, "irr": 10.0},
    "Upscale": {"ex_post_bcr": 5.0, "ex_ante_bcr": 30.0, "irr": 100.0},
    "ศูนย์ถ่ายทอดเทคโนโลยี": {"ex_post_bcr": 1.5, "ex_ante_bcr": 4.0, "irr": 10.0},
}

IGNORE_SHEET_KEYWORDS = ["dropdown", "คำอธิบาย", "คำชี้แจง", "คู่มือ", "วิธีใช้", "readme", "info"]
EXAMPLE_SHEET_KEYWORDS = ["ตัวอย่าง", "example", "sample", "template", "ต้นแบบ", "แบบฟอร์ม"]


def _to_float(v):
    if v is None or isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return 0.0


def inspect_cba_sheets(file_path):
    """สแกนทุกชีตในไฟล์ Excel โดยเปิดอ่านทั้งค่าผลลัพธ์จริง (data_only=True) และสูตร (data_only=False)"""
    wb_val = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    wb_frm = openpyxl.load_workbook(file_path, data_only=False, read_only=True)

    candidates = []

    for name in wb_val.sheetnames:
        low_name = name.strip().lower()
        if any(k in low_name for k in IGNORE_SHEET_KEYWORDS):
            continue

        ws_val = wb_val[name]
        ws_frm = wb_frm[name]
        is_visible = getattr(ws_val, "sheet_state", "visible") == "visible"

        rows_val = list(ws_val.iter_rows(max_row=150, max_col=30, values_only=True))
        rows_frm = list(ws_frm.iter_rows(max_row=150, max_col=30, values_only=True))

        has_year = False
        has_cost_hdr = False
        has_total_cost = False
        has_total_ben = False
        has_npv_val = False
        has_bcr_val = False
        has_project_title = False
        cost_sum = 0.0
        ben_sum = 0.0
        adopt_sum = 0.0
        formula_count = 0

        # เช็กชื่อโครงการในแถวแรก (C1)
        if rows_val and len(rows_val[0]) >= 3 and rows_val[0][2]:
            t_str = str(rows_val[0][2]).strip()
            if t_str and "ระบุชื่อ" not in t_str and "(ชื่อโครงการ)" not in t_str:
                has_project_title = True

        for r_idx, row in enumerate(rows_val):
            if r_idx < len(rows_frm):
                for cell_f in rows_frm[r_idx]:
                    if isinstance(cell_f, str) and cell_f.startswith("="):
                        formula_count += 1

            first_cols = " ".join(str(c) for c in row[:5] if c is not None)
            if "ปี พ.ศ." in first_cols:
                has_year = True
            if "รายการต้นทุน" in first_cols:
                has_cost_hdr = True

            # ตรวจแถว Total Cost (ไม่จับแถว "Total Benefit - Total Cost")
            if "Total Cost" in first_cols and "Total Benefit" not in first_cols:
                nums = [_to_float(c) for c in row[5:] if isinstance(c, (int, float)) and not isinstance(c, bool)]
                c_sum = sum(abs(x) for x in nums)
                if c_sum > 0:
                    has_total_cost = True
                    cost_sum = max(cost_sum, c_sum)

            # ตรวจแถว Total Benefit (ไม่จับแถว "Total Benefit - Total Cost")
            if "Total Benefit" in first_cols and "Total Cost" not in first_cols:
                nums = [_to_float(c) for c in row[5:] if isinstance(c, (int, float)) and not isinstance(c, bool)]
                b_sum = sum(abs(x) for x in nums)
                if b_sum > 0:
                    has_total_ben = True
                    ben_sum = max(ben_sum, b_sum)

            # ตรวจว่ามีค่าผลคำนวณ NPV / BCR จริงหรือไม่
            if "Net Present Value" in first_cols or re.search(r"\bNPV\b", first_cols):
                nums = [c for c in row[5:] if isinstance(c, (int, float)) and not isinstance(c, bool) and c != 0]
                if nums:
                    has_npv_val = True

            if "Benefit-Cost Ratio" in first_cols or re.search(r"\bBCR\b", first_cols):
                nums = [c for c in row[5:] if isinstance(c, (int, float)) and not isinstance(c, bool) and c != 0]
                if nums:
                    has_bcr_val = True

            # เผื่อกรณีเซลล์สูตรไม่มี cached value -> เช็กตัวเลขดิบในแถวต้นทุนย่อยและแถว Adoption
            if re.search(r"ต้นทุนที่\s*\d", first_cols):
                nums = [_to_float(c) for c in row[6:] if isinstance(c, (int, float)) and not isinstance(c, bool)]
                cost_sum += sum(abs(x) for x in nums)
            if "Adoption" in first_cols:
                nums = [_to_float(c) for c in row[6:] if isinstance(c, (int, float)) and not isinstance(c, bool)]
                adopt_sum += sum(abs(x) for x in nums)

        if not (has_year and has_cost_hdr):
            continue

        is_example = any(k in low_name for k in EXAMPLE_SHEET_KEYWORDS)
        has_calc_results = has_npv_val or has_bcr_val or has_total_ben or has_total_cost
        has_any_numbers = has_calc_results or (cost_sum > 0) or (adopt_sum > 0)

        result_score = (
            (40 if has_npv_val else 0)
            + (40 if has_bcr_val else 0)
            + (30 if has_total_ben else 0)
            + (25 if has_total_cost else 0)
            + (15 if cost_sum > 0 else 0)
            + (15 if adopt_sum > 0 else 0)
            + (10 if has_project_title else 0)
        )

        candidates.append({
            "name": name,
            "is_visible": is_visible,
            "is_example": is_example,
            "has_any_numbers": has_any_numbers,
            "has_calc_results": has_calc_results,
            "result_score": result_score,
            "formula_count": formula_count,
            "magnitude": cost_sum + ben_sum + adopt_sum,
        })

    sheetnames_all = list(wb_val.sheetnames)
    wb_val.close()
    wb_frm.close()
    return candidates, sheetnames_all


def _rank_key(c: dict):
    """ลำดับความสำคัญ: ไม่ใช่ชีตตัวอย่าง -> มีตัวเลขจริง -> มองเห็นได้ -> คะแนนผลคำนวณสูงสุด -> ปลอดสูตร(ตัวตัดเชือก) -> ขนาดตัวเลข"""
    return (
        not c["is_example"],
        c["has_any_numbers"],
        c["is_visible"],
        c["result_score"],
        c["formula_count"] == 0,
        c["magnitude"],
    )


def score_cba_file(file_path):
    """คืนค่าอันดับความสมบูรณ์ของไฟล์ .xlsx สำหรับช่วย pick_best_xlsx เลือกไฟล์ที่มีผลคำนวณจริง"""
    candidates, _ = inspect_cba_sheets(file_path)
    if not candidates:
        return (False, False, False, -1, False, 0.0)
    candidates.sort(key=_rank_key, reverse=True)
    return _rank_key(candidates[0])


def select_cba_sheet(file_path, require_no_formula=False):
    """เลือกชีต CBA ที่มีผลการคำนวณจริงโดยอัตโนมัติ (ไม่ต้อง Copy Value และไม่ต้องลบชีตอื่น)"""
    candidates, sheetnames_all = inspect_cba_sheets(file_path)

    if not candidates:
        fallback = next((s for s in sheetnames_all if not any(k in s.lower() for k in IGNORE_SHEET_KEYWORDS)), sheetnames_all[0])
        return fallback, -1

    if require_no_formula:
        no_frm = [c for c in candidates if c["formula_count"] == 0 and c["has_any_numbers"] and not c["is_example"]]
        if not no_frm:
            info = [(c["name"], c["formula_count"], c["result_score"]) for c in candidates]
            raise ValueError(f"ไม่พบชีต CBA ที่มีผลคำนวณและไม่มีสูตรในไฟล์ {file_path} (ชีตที่พบ: {info})")
        no_frm.sort(key=_rank_key, reverse=True)
        return no_frm[0]["name"], 0

    candidates.sort(key=_rank_key, reverse=True)
    best = candidates[0]
    return best["name"], best["formula_count"]


def calc_irr(cashflows):
    cf = np.array(cashflows, dtype=float)
    if len(cf) < 2 or np.all(cf >= 0) or np.all(cf <= 0):
        return None

    def npv_at(r):
        idx = np.arange(len(cf))
        return float(np.sum(cf / ((1.0 + r) ** idx)))

    grid = np.concatenate([
        np.linspace(-0.99, 0.0, 200),
        np.linspace(0.0, 2.0, 400),
        np.linspace(2.0, 50.0, 500),
    ])
    vals = [npv_at(r) for r in grid]
    for i in range(len(grid) - 1):
        if vals[i] == 0:
            return float(grid[i])
        if vals[i] * vals[i + 1] < 0:
            lo, hi = grid[i], grid[i + 1]
            for _ in range(100):
                mid = (lo + hi) / 2.0
                if npv_at(lo) * npv_at(mid) <= 0:
                    hi = mid
                else:
                    lo = mid
            return float((lo + hi) / 2.0)
    return None


def parse_cba_excel(file_path, require_no_formula=False):
    """อ่านไฟล์ Excel เทมเพลตมาตรฐาน บพท. แบบ Anchor-based (รองรับทั้งไฟล์มีสูตรและ Value ล้วน)"""
    sheet_name, formula_count = select_cba_sheet(file_path, require_no_formula=require_no_formula)
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb[sheet_name]
    print(f"   📊 เลือกอ่านชีต Excel: '{sheet_name}' (จำนวนสูตรที่พบ: {formula_count})")

    max_r = min(ws.max_row, 150)
    max_c = min(ws.max_column, 30)

    def find_row(keyword, col_limit=5, start_r=1):
        if start_r is None:
            start_r = 1
        for r in range(start_r, max_r + 1):
            for c in range(1, col_limit + 1):
                val = ws.cell(r, c).value
                if val is not None and keyword in str(val):
                    return r
        return None

    project_title = str(ws.cell(1, 3).value or "").strip()
    nriis_code = str(ws.cell(1, 5).value or "").strip()
    utilization = str(ws.cell(1, 6).value or "").strip()

    r_year = find_row("ปี พ.ศ.")
    if r_year is None:
        wb.close()
        raise ValueError(f"ชีต '{sheet_name}' ไม่พบหัวแถว 'ปี พ.ศ.' (โครงสร้างไฟล์ไม่ตรงเทมเพลต บพท.)")

    r_t = find_row("t", col_limit=2, start_r=r_year)
    r_pv = find_row("PV Factor", col_limit=3, start_r=r_year)

    year_cols = {}
    for c in range(1, max_c + 1):
        v = ws.cell(r_year, c).value
        if isinstance(v, (int, float)) and 2550 <= int(v) <= 2600:
            year_cols[int(v)] = c

    sorted_years = sorted(year_cols.keys())
    if not sorted_years:
        wb.close()
        raise ValueError(f"ชีต '{sheet_name}' ไม่พบคอลัมน์ปี พ.ศ. (2550-2600)")

    t_map = {y: _to_float(ws.cell(r_t, year_cols[y]).value) for y in sorted_years} if r_t else {}
    pv_map = {y: _to_float(ws.cell(r_pv, year_cols[y]).value) for y in sorted_years} if r_pv else {}

    # หาปีฐานจากแถว t=0 หรือแถว PV Factor = 1.0
    excel_base_year = next((y for y, t in t_map.items() if t == 0 and ws.cell(r_t, year_cols[y]).value is not None), None)
    if excel_base_year is None:
        excel_base_year = next((y for y, pv in pv_map.items() if abs(pv - 1.0) < 1e-6), None)

    excel_discount_rate = None
    if excel_base_year and (excel_base_year + 1) in pv_map and pv_map[excel_base_year + 1] > 0:
        excel_discount_rate = round((1.0 / pv_map[excel_base_year + 1]) - 1.0, 4)

    # อ่านต้นทุน
    r_cost_start = find_row("รายการต้นทุน")
    r_total_cost = find_row("Total Cost", col_limit=3, start_r=r_cost_start)
    if r_cost_start is None or r_total_cost is None:
        wb.close()
        raise ValueError(f"ชีต '{sheet_name}' ไม่พบตาราง 'รายการต้นทุน' หรือ 'Total Cost'")

    costs_items = []
    for r in range(r_cost_start + 1, r_total_cost):
        name = str(ws.cell(r, 1).value or "").strip()
        ctype = str(ws.cell(r, 6).value or "").strip()
        yearly = {y: _to_float(ws.cell(r, year_cols[y]).value) for y in sorted_years}
        if sum(abs(x) for x in yearly.values()) > 0:
            costs_items.append({"name": name, "type": ctype, "yearly": yearly})

    total_cost_yearly = {y: _to_float(ws.cell(r_total_cost, year_cols[y]).value) for y in sorted_years}
    if sum(abs(x) for x in total_cost_yearly.values()) == 0:
        for y in sorted_years:
            total_cost_yearly[y] = sum(item["yearly"][y] for item in costs_items)

    # อ่านผลประโยชน์ (กรองเฉพาะรายการที่มีค่าจริง > 0 และมี Fallback คำนวณหากเซลล์สูตรไม่มี cached value)
    r_ben_start = find_row("Benefit", start_r=r_total_cost) or r_total_cost
    r_total_ben = find_row("Total Benefit", col_limit=3, start_r=r_ben_start)
    if r_total_ben is None:
        wb.close()
        raise ValueError(f"ชีต '{sheet_name}' ไม่พบแถว 'Total Benefit'")

    item_rows = []
    for r in range(r_ben_start, r_total_ben):
        val = str(ws.cell(r, 1).value or "").strip()
        if re.match(r"^รายการที่\s*\d+", val):
            item_rows.append(r)

    benefits_items = []
    for idx, b_r in enumerate(item_rows):
        title = str(ws.cell(b_r, 3).value or "").strip()
        b_type = str(ws.cell(b_r + 1, 6).value or "").strip()
        user_type = str(ws.cell(b_r + 1, 7).value or "").strip()
        impact_dim = str(ws.cell(b_r + 1, 8).value or "").strip()

        w_adopt_desc = str(ws.cell(b_r + 2, 3).value or "").strip()
        w_adopt_unit = str(ws.cell(b_r + 2, 4).value or "").strip()
        w_adopt = {y: _to_float(ws.cell(b_r + 2, year_cols[y]).value) for y in sorted_years}
        w_ben = {y: _to_float(ws.cell(b_r + 3, year_cols[y]).value) for y in sorted_years}
        w_net = {y: _to_float(ws.cell(b_r + 4, year_cols[y]).value) for y in sorted_years}
        w_net_unit = str(ws.cell(b_r + 4, 4).value or "").strip()

        wo_adopt_desc = str(ws.cell(b_r + 6, 3).value or "").strip()
        wo_adopt = {y: _to_float(ws.cell(b_r + 6, year_cols[y]).value) for y in sorted_years}
        wo_ben = {y: _to_float(ws.cell(b_r + 7, year_cols[y]).value) for y in sorted_years}
        wo_net = {y: _to_float(ws.cell(b_r + 8, year_cols[y]).value) for y in sorted_years}

        contrib = _to_float(ws.cell(b_r + 9, 6).value)
        inc_net = {y: _to_float(ws.cell(b_r + 9, year_cols[y]).value) for y in sorted_years}

        # Fallback: หากเซลล์สูตรไม่มี cached value ให้คำนวณจาก Adoption × Benefit และ Contribution โดยตรง
        if sum(abs(x) for x in w_net.values()) == 0 and sum(abs(x) for x in w_adopt.values()) > 0:
            w_net = {y: w_adopt[y] * w_ben[y] for y in sorted_years}
        if sum(abs(x) for x in wo_net.values()) == 0 and sum(abs(x) for x in wo_adopt.values()) > 0:
            wo_net = {y: wo_adopt[y] * wo_ben[y] for y in sorted_years}
        if sum(abs(x) for x in inc_net.values()) == 0 and sum(abs(x) for x in w_net.values()) > 0:
            c_mult = contrib if contrib > 0 else 1.0
            inc_net = {y: (w_net[y] - wo_net[y]) * c_mult for y in sorted_years}

        if sum(abs(x) for x in inc_net.values()) > 0 or sum(abs(x) for x in w_net.values()) > 0:
            nz_years = [y for y in sorted_years if w_adopt[y] > 0]
            growth_rates = {}
            for i in range(1, len(nz_years)):
                yp, yc = nz_years[i - 1], nz_years[i]
                if yc == yp + 1 and w_adopt[yp] > 0:
                    growth_rates[f"{yp}->{yc}"] = round((w_adopt[yc] / w_adopt[yp] - 1.0) * 100, 2)

            unit_mismatch = ("เดือน" in w_adopt_unit or "เดือน" in w_adopt_desc) and ("ปี" in w_net_unit)

            benefits_items.append({
                "index": idx + 1,
                "title": title,
                "benefit_type": b_type,
                "user_type": user_type,
                "impact_dim": impact_dim,
                "with_adopt_desc": w_adopt_desc,
                "with_adopt_unit": w_adopt_unit,
                "with_adopt": w_adopt,
                "without_adopt_desc": wo_adopt_desc,
                "without_net": wo_net,
                "contribution": contrib,
                "incremental_net": inc_net,
                "adoption_yoy_growth_pct": growth_rates,
                "is_adoption_constant": (len(set(round(w_adopt[y], 4) for y in nz_years)) <= 1) if len(nz_years) > 1 else False,
                "has_without_counterfactual": sum(abs(x) for x in wo_net.values()) > 0,
                "unit_month_vs_year_suspect": unit_mismatch,
            })

    total_ben_yearly = {y: _to_float(ws.cell(r_total_ben, year_cols[y]).value) for y in sorted_years}
    if sum(abs(x) for x in total_ben_yearly.values()) == 0:
        for y in sorted_years:
            total_ben_yearly[y] = sum(item["incremental_net"][y] for item in benefits_items)

    r_npv = find_row("Net Present Value", col_limit=5, start_r=r_total_ben)
    r_bcr = find_row("Benefit-Cost Ratio", col_limit=5, start_r=r_total_ben)
    reported = {
        "ex_ante_period": str(ws.cell(r_npv - 1, 8).value or "").strip() if r_npv else "",
        "ex_post_period": str(ws.cell(r_npv - 1, 11).value or "").strip() if r_npv else "",
        "ex_ante_npv": _to_float(ws.cell(r_npv, 7).value) if (r_npv and ws.cell(r_npv, 7).value is not None) else None,
        "ex_post_npv": _to_float(ws.cell(r_npv, 10).value) if (r_npv and ws.cell(r_npv, 10).value is not None) else None,
        "ex_ante_bcr": _to_float(ws.cell(r_bcr, 7).value) if (r_bcr and ws.cell(r_bcr, 7).value is not None) else None,
        "ex_post_bcr": _to_float(ws.cell(r_bcr, 10).value) if (r_bcr and ws.cell(r_bcr, 10).value is not None) else None,
    }

    wb.close()

    return {
        "sheet_name": sheet_name,
        "formula_count": formula_count,
        "project_title": project_title,
        "nriis_code": nriis_code,
        "utilization": utilization,
        "years": sorted_years,
        "excel_base_year": excel_base_year,
        "excel_discount_rate": excel_discount_rate,
        "costs_items": costs_items,
        "total_cost_yearly": total_cost_yearly,
        "benefits_items": benefits_items,
        "total_benefit_yearly": total_ben_yearly,
        "reported": reported,
    }


def evaluate_cashflows(years, costs, benefits, start_year, base_year=2568, r=0.05, ex_post_end=2569, ex_ante_end=2573):
    out = {}
    for label, end_y in [("Ex-Post", ex_post_end), ("Ex-Ante", ex_ante_end)]:
        sub_y = [y for y in years if start_year <= y <= end_y]
        if not sub_y:
            out[label] = {
                "period": f"{start_year}-{end_y}",
                "PVC": 0.0,
                "PVB": 0.0,
                "NPV": 0.0,
                "BCR": None,
                "IRR_pct": None,
            }
            continue

        pvc, pvb, net_cfs = 0.0, 0.0, []
        for y in sub_y:
            c = costs.get(y, 0.0)
            b = benefits.get(y, 0.0)
            pv_f = 1.0 / ((1.0 + r) ** (y - base_year))
            pvc += c * pv_f
            pvb += b * pv_f
            net_cfs.append(b - c)
        npv = pvb - pvc
        bcr = (pvb / pvc) if pvc > 0 else None
        irr = calc_irr(net_cfs)
        out[label] = {
            "period": f"{sub_y[0]}-{sub_y[-1]}",
            "PVC": round(pvc, 2),
            "PVB": round(pvb, 2),
            "NPV": round(npv, 2),
            "BCR": round(bcr, 2) if bcr is not None else None,
            "IRR_pct": round(irr * 100, 2) if irr is not None else None,
        }
    return out


def analyze_cba(file_path, group="AppTech", require_no_formula=False):
    """วิเคราะห์ CBA ครบทั้งระดับ 1 (Re-calc) และระดับ 2 (Adjusted Scenarios)"""
    p = parse_cba_excel(file_path, require_no_formula=require_no_formula)
    years = p["years"]
    costs = p["total_cost_yearly"]
    benefits = p["total_benefit_yearly"]

    cost_years = [y for y in years if costs.get(y, 0) > 0]
    ben_years = [y for y in years if benefits.get(y, 0) > 0]
    has_prior = any(y < 2568 for y in cost_years)
    std_start = min(cost_years) if has_prior else 2568

    # ระดับ 1: Re-calculate จาก Cash Flow เดิม ปรับปีฐานเป็น 2568 (r=5%) + คำนวณ IRR
    level1 = evaluate_cashflows(years, costs, benefits, start_year=std_start, base_year=2568, r=0.05)

    # ระดับ 2: จำลองปรับสมมติฐานให้ตรงเกณฑ์
    adj_notes = []
    adj_ben_half = {y: 0.0 for y in years}
    adj_ben_full = {y: 0.0 for y in years}

    for item in p["benefits_items"]:
        c_orig = item["contribution"]
        c_adj = 0.8 if c_orig >= 1.0 else c_orig
        if c_orig >= 1.0:
            adj_notes.append(f"รายการที่ {item['index']}: ปรับ Contribution จาก {c_orig} เป็น {c_adj} (เกณฑ์ < 1)")

        prev_w = None
        capped = False
        for y in years:
            inc_val = item["incremental_net"].get(y, 0.0)
            if y < 2569:
                if inc_val > 0:
                    adj_notes.append(f"รายการที่ {item['index']}: ตัดผลประโยชน์ปี {y} ออก (เกณฑ์เริ่มเกิดปี 2569 เป็นต้นไป)")
                continue

            scale = (c_adj / c_orig) if c_orig > 0 else 1.0
            w_val = item["with_adopt"].get(y, 0.0)
            if prev_w is not None and prev_w > 0 and w_val > prev_w * 1.30001:
                scale *= (prev_w * 1.30) / w_val
                prev_w = prev_w * 1.30
                capped = True
            elif w_val > 0:
                prev_w = w_val

            val_adj = inc_val * scale
            adj_ben_full[y] += val_adj
            adj_ben_half[y] += (val_adj * 0.5) if (y == 2569 and val_adj > 0) else val_adj

        if capped:
            adj_notes.append(f"รายการที่ {item['index']}: จำกัดอัตราการเติบโตของ Adoption ไม่เกิน 30%/ปี")

    if benefits.get(2569, 0) > 0:
        adj_notes.append("ปรับผลประโยชน์ปี 2569 เหลือครึ่งปีหลัง (50%) หลังปิดโครงการตามเกณฑ์ บพท.")

    level2_full = evaluate_cashflows(years, costs, adj_ben_full, start_year=std_start, base_year=2568, r=0.05)
    level2_half = evaluate_cashflows(years, costs, adj_ben_half, start_year=std_start, base_year=2568, r=0.05)

    bm_key = next((k for k in BENCHMARKS if k in group), "AppTech")
    bm = BENCHMARKS[bm_key]

    return {
        "parsed": p,
        "group_used": bm_key,
        "benchmark": bm,
        "has_prior_project": has_prior,
        "std_start_year": std_start,
        "cost_years": cost_years,
        "benefit_start_year": min(ben_years) if ben_years else None,
        "level1": level1,
        "level2_full2569": level2_full,
        "level2_half2569": level2_half,
        "adjustment_notes": list(dict.fromkeys(adj_notes)),
    }


def _fmt(val, suffix=""):
    if val is None:
        return "ไม่ระบุ/คำนวณไม่ได้"
    return f"{val:,.2f}{suffix}"


def build_cba_markdown_tables(analysis):
    """สร้างตารางสรุปข้อมูล Excel, ตารางเปรียบเทียบระดับ 1-2, และตารางตรวจเกณฑ์อัตโนมัติ (Python ล้วน)"""
    p = analysis["parsed"]
    rep = p["reported"]
    l1 = analysis["level1"]
    l2f = analysis["level2_full2569"]
    l2h = analysis["level2_half2569"]
    bm = analysis["benchmark"]

    cost_lines = []
    for c in p["costs_items"]:
        nz = {y: v for y, v in c["yearly"].items() if v > 0}
        cost_lines.append(f"- {c['name']} ({c['type']}): " + ", ".join(f"ปี {y} = {v:,.0f} บาท" for y, v in nz.items()))
    if not cost_lines:
        cost_lines.append("- ไม่พบรายการต้นทุนที่มีค่า > 0")

    ben_lines = []
    for b in p["benefits_items"]:
        g_vals = list(b["adoption_yoy_growth_pct"].values())
        g_txt = f"{min(g_vals):.2f}% – {max(g_vals):.2f}%/ปี" if g_vals else "ไม่มีข้อมูลเติบโต"
        warn = " **[ข้อสังเกต: หน่วยระบุต่อเดือนแต่ผลสุทธิระบุต่อปี]**" if b["unit_month_vs_year_suspect"] else ""
        ben_lines.append(
            f"- **รายการที่ {b['index']}:** {b['title']} | Contribution = `{b['contribution']}` | "
            f"Adoption โต `{g_txt}` (คงที่หรือไม่: `{'คงที่' if b['is_adoption_constant'] else 'ไม่คงที่'}`) | "
            f"มีคู่เทียบ Without: `{'มี' if b['has_without_counterfactual'] else 'ไม่มี'}`{warn}"
        )
    if not ben_lines:
        ben_lines.append("- ไม่พบรายการผลประโยชน์ที่มีค่า > 0")

    scenario_table = f"""
### ตารางเปรียบเทียบผลการคำนวณ CBA (รายงานใน Excel เทียบกับ ระดับ 1 และ ระดับ 2)

| กรณีการคำนวณ (อัตราคิดลด 5%) | กรอบ Ex-Post | Ex-Post NPV (บาท) | Ex-Post BCR | Ex-Post IRR | กรอบ Ex-Ante | Ex-Ante NPV (บาท) | Ex-Ante BCR | Ex-Ante IRR |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **ค่าที่โครงการรายงานใน Excel** *(ปีฐานในไฟล์: {p['excel_base_year']})* | {rep['ex_post_period'] or '-'} | {_fmt(rep['ex_post_npv'])} | {_fmt(rep['ex_post_bcr'])} | ไม่ระบุ | {rep['ex_ante_period'] or '-'} | {_fmt(rep['ex_ante_npv'])} | {_fmt(rep['ex_ante_bcr'])} | ไม่ระบุ |
| **ระดับ 1: Re-calc** *(Cash Flow เดิม ปรับปีฐานเป็น 2568)* | {l1['Ex-Post']['period']} | {_fmt(l1['Ex-Post']['NPV'])} | {_fmt(l1['Ex-Post']['BCR'])} | {_fmt(l1['Ex-Post']['IRR_pct'], '%')} | {l1['Ex-Ante']['period']} | {_fmt(l1['Ex-Ante']['NPV'])} | {_fmt(l1['Ex-Ante']['BCR'])} | {_fmt(l1['Ex-Ante']['IRR_pct'], '%')} |
| **ระดับ 2A: ปรับเกณฑ์** *(ฐาน 2568, ตัดผลประโยชน์ก่อน 2569, ปี 2569 เต็มปี)* | {l2f['Ex-Post']['period']} | {_fmt(l2f['Ex-Post']['NPV'])} | {_fmt(l2f['Ex-Post']['BCR'])} | {_fmt(l2f['Ex-Post']['IRR_pct'], '%')} | {l2f['Ex-Ante']['period']} | {_fmt(l2f['Ex-Ante']['NPV'])} | {_fmt(l2f['Ex-Ante']['BCR'])} | {_fmt(l2f['Ex-Ante']['IRR_pct'], '%')} |
| **ระดับ 2B: ปรับเกณฑ์เข้ม** *(ฐาน 2568, ตัดก่อน 2569 + ปี 2569 ครึ่งปีหลัง 50%)* | {l2h['Ex-Post']['period']} | {_fmt(l2h['Ex-Post']['NPV'])} | {_fmt(l2h['Ex-Post']['BCR'])} | {_fmt(l2h['Ex-Post']['IRR_pct'], '%')} | {l2h['Ex-Ante']['period']} | {_fmt(l2h['Ex-Ante']['NPV'])} | {_fmt(l2h['Ex-Ante']['BCR'])} | {_fmt(l2h['Ex-Ante']['IRR_pct'], '%')} |

**สมมติฐานที่ระบบปรับแก้ในระดับ 2:**
""" + ("\n".join(f"- {n}" for n in analysis["adjustment_notes"]) if analysis["adjustment_notes"] else "- ไม่พบสมมติฐานที่ต้องปรับแก้เชิงคณิตศาสตร์")

    r1_ok = (p["excel_base_year"] == 2568) and (p["excel_discount_rate"] == 0.05)
    r5_ok = (analysis["benefit_start_year"] is not None) and (analysis["benefit_start_year"] >= 2569)
    any_const = any(b["is_adoption_constant"] for b in p["benefits_items"])
    max_g = max([g for b in p["benefits_items"] for g in b["adoption_yoy_growth_pct"].values()], default=0)
    r6_ok = (len(p["benefits_items"]) > 0) and (not any_const) and (max_g <= 30.0)
    r7_ok = (len(p["benefits_items"]) > 0) and all(b["contribution"] < 1.0 for b in p["benefits_items"])
    r8_ok = (len(p["benefits_items"]) > 0) and all(b["has_without_counterfactual"] for b in p["benefits_items"])

    def npv_bcr_ok(d):
        if d["BCR"] is None or d["BCR"] < 0:
            return False
        return (d["NPV"] < 0 and d["BCR"] < 1) or (d["NPV"] > 0 and d["BCR"] > 1) or (d["NPV"] == 0 and d["BCR"] == 1)

    r9_ok = npv_bcr_ok(l1["Ex-Post"]) and npv_bcr_ok(l1["Ex-Ante"])

    ep_bcr = l1["Ex-Post"]["BCR"]
    ea_bcr = l1["Ex-Ante"]["BCR"]
    irr_val = l1["Ex-Ante"]["IRR_pct"]
    ep_bcr_ok = (ep_bcr is not None) and (ep_bcr < bm["ex_post_bcr"])
    ea_bcr_ok = (ea_bcr is not None) and (ea_bcr < bm["ex_ante_bcr"])
    irr_ok = (irr_val is not None) and (irr_val < bm["irr"])
    r10_ok = ep_bcr_ok and ea_bcr_ok and irr_ok

    auto_checks = f"""
### ข้อมูลที่ถอดได้จริงจากไฟล์ Excel (`{p['nriis_code'] or '-'}`)
- **ชีตที่ระบบเลือกอ่าน:** `{p['sheet_name']}` (จำนวนสูตรในชีต: `{p['formula_count']}`)
- **ชื่อโครงการใน Excel:** {p['project_title'] or '-'} | **การใช้ประโยชน์:** {p['utilization'] or '-'}
- **รายการต้นทุนที่มีค่าจริง ({len(p['costs_items'])} รายการ):**
{chr(10).join(cost_lines)}
- **รายการผลประโยชน์ที่มีค่าจริง ({len(p['benefits_items'])} รายการ — กรองแถวว่างออกแล้ว):**
{chr(10).join(ben_lines)}

{scenario_table}

### ผลตรวจเกณฑ์ CBA เชิงคณิตศาสตร์อัตโนมัติ (Python Pre-Audit — กลุ่มอ้างอิง: {analysis['group_used']})
| ข้อ | ประเด็น CBA | ค่าที่ตรวจพบจริง | เกณฑ์ที่ถูกต้อง | ผลตรวจเบื้องต้น |
| :---: | :--- | :--- | :--- | :---: |
| 1 | ปีฐาน และอัตราคิดลด | ปีฐาน `{p['excel_base_year']}`, Discount Rate `{(p['excel_discount_rate'] or 0)*100:.2f}%` | ปีฐาน `2568`, Discount Rate `5.00%` | {'✅ ถูกต้อง' if r1_ok else '❌ ไม่ถูกต้อง'} |
| 2 | กรอบระยะเวลาประเมิน | มีงบปี `{analysis['cost_years']}` -> ควรใช้ Ex-Post `{l1['Ex-Post']['period']}` / Ex-Ante `{l1['Ex-Ante']['period']}` (ในไฟล์ระบุ `{rep['ex_post_period']}` / `{rep['ex_ante_period']}`) | มีโครงการก่อน 2568 ให้นับจากปีที่ได้งบก่อนหน้า ถึง 2569 / 2573 | ⚠️ ตรวจเทียบ IP |
| 3 | ความครบถ้วนของต้นทุน | พบ `{len(p['costs_items'])}` รายการ (ปี `{analysis['cost_years']}`) | ต้องรวมงบปีก่อน 2568 และงบภาคีทั้งหมดที่ระบุใน IP | ⚠️ ตรวจเทียบ IP |
| 4 | จำนวนผู้ใช้ประโยชน์ | พบรายการผลประโยชน์ที่มีค่าจริง `{len(p['benefits_items'])}` รายการ | ต้องเท่ากับจำนวนกลุ่ม User ใน Impact Pathway | ⚠️ ตรวจเทียบ IP |
| 5 | ปีเริ่มผลประโยชน์ & หน่วย | ผลประโยชน์เริ่มปี `{analysis['benefit_start_year']}` (ข้อสังเกตหน่วยเดือน/ปี: `{'พบ' if any(b['unit_month_vs_year_suspect'] for b in p['benefits_items']) else 'ไม่พบ'}`) | เริ่มปี `2569` เป็นต้นไป (ปี 2569 คิดครึ่งปีหลัง) และหักต้นทุน/Double Counting | {'✅ ถูกต้อง' if r5_ok else '❌ ไม่ถูกต้อง'} |
| 6 | Adoption Growth Rate | คงที่: `{'ใช่' if any_const else 'ไม่'}`, สูงสุด `{max_g:.2f}%/ปี` | ต้องไม่คงที่ และโตไม่เกิน `30%/ปี` | {'✅ ผ่านเกณฑ์ (ตรวจที่มา)' if r6_ok else '❌ ไม่ถูกต้อง'} |
| 7 | Contribution | ค่าที่ใช้: `{[b['contribution'] for b in p['benefits_items']]}` | ต้องน้อยกว่า `1` (< 100%) | {'✅ ถูกต้อง' if r7_ok else '❌ ไม่ถูกต้อง'} |
| 8 | คู่เทียบ (Counterfactual) | มีการหักลบ Without Project: `{'ครบทุกรายการ' if r8_ok else 'ไม่ครบ'}` | ใช้กรณีไม่มีโครงการ (Counterfactual) | {'✅ ถูกต้อง' if r8_ok else '❌ ไม่ถูกต้อง'} |
| 9 | ความสอดคล้อง NPV & BCR | ระดับ 1: Ex-Post (`{l1['Ex-Post']['NPV']:,.0f}` / `{ep_bcr}`), Ex-Ante (`{l1['Ex-Ante']['NPV']:,.0f}` / `{ea_bcr}`) | BCR ห้ามติดลบ; NPV<0 -> BCR<1, NPV>0 -> BCR>1 | {'✅ ถูกต้อง' if r9_ok else '❌ ไม่ถูกต้อง'} |
| 10 | เพดาน BCR & IRR ({analysis['group_used']}) | ระดับ 1: Ex-Post BCR `{ep_bcr}`, Ex-Ante BCR `{ea_bcr}`, IRR `{_fmt(irr_val, '%')}` | Ex-Post BCR `<{bm['ex_post_bcr']}`, Ex-Ante BCR `<{bm['ex_ante_bcr']}`, IRR `<{bm['irr']}%` | {'✅ ผ่านเกณฑ์' if r10_ok else '❌ เกินเพดาน/ไม่รายงาน IRR'} |
"""
    return auto_checks.strip()
