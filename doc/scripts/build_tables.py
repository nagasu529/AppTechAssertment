"""
build_tables.py
ดึงข้อมูลจาก doc/data/master_audit_matrix_v2.csv แล้วสร้างไฟล์ตาราง LaTeX .tex
รวมถึงตารางเปรียบเทียบตัวเลข CBA, ตารางเกณฑ์การให้คะแนน, ตารางทั้งหมด 79 โครงการ (longtable),
และตารางกลุ่มข้อมูลไม่สมบูรณ์ (Incomplete-Data)
"""
from pathlib import Path
import pandas as pd
import numpy as np

BASE_DIR = Path(__file__).resolve().parent.parent.parent
CSV_PATH = BASE_DIR / "doc" / "data" / "master_audit_matrix_v2.csv"
OUT_DIR = BASE_DIR / "doc" / "tables"
OUT_DIR.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(CSV_PATH)


def escape_latex(s):
    if pd.isna(s):
        return "-"
    s = str(s).strip()
    if not s:
        return "-"
    s = s.replace("\\", r"\textbackslash{}")
    s = s.replace("&", r"\&")
    for c in ["%", "$", "#", "_", "{", "}"]:
        s = s.replace(c, "\\" + c)
    s = s.replace("~", r"\textasciitilde{}")
    s = s.replace("^", r"\textasciicircum{}")
    s = s.replace("→", r"$\rightarrow$")
    s = s.replace("≠", r"$\neq$")
    s = s.replace("≥", r"$\ge$")
    s = s.replace("≤", r"$\le$")
    return s


def fmt_num(val, decimals=2):
    if pd.isna(val) or str(val).strip() in ("", "-", "None", "nan"):
        return "-"
    try:
        v = float(val)
        return f"{v:,.{decimals}f}"
    except Exception:
        return escape_latex(val)


def fmt_mbaht(val):
    """แปลงหน่วยบาทเป็นล้านบาท (ทศนิยม 2 ตำแหน่ง) เพื่อความกระชับในตารางใหญ่"""
    if pd.isna(val) or str(val).strip() in ("", "-", "None", "nan"):
        return "-"
    try:
        v = float(val) / 1_000_000.0
        return f"{v:,.2f}"
    except Exception:
        return "-"


# 1. ตารางสรุปภาพรวมตาม Risk Tier
def build_tier_summary():
    order = ["Critical", "High", "Moderate", "Low", "Incomplete-Data"]
    tier_desc = {
        "Critical": "วิกฤต (ต้องรื้อโมเดล CBA และปรับแก้ IP ใหม่ทั้งระบบ)",
        "High": "ความเสี่ยงสูง (มีจุดผิดพลาดสำคัญหลายข้อ ต้องแก้ไขก่อนรับรอง)",
        "Moderate": "ความเสี่ยงปานกลาง (โครงสร้างหลักใช้ได้ แก้ไขเฉพาะจุด)",
        "Low": "ความเสี่ยงต่ำ (สอดคล้องตามเกณฑ์มาตรฐานส่วนใหญ่)",
        "Incomplete-Data": "ข้อมูลไม่ครบถ้วน (Excel ว่าง/ไม่มีตัวเลขต้นทุนหรือผลประโยชน์)",
    }
    total_n = len(df)
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\small",
        r"\caption{การกระจายตัวของโครงการวิจัยตามระดับความเสี่ยง (Risk Tier) และคะแนนความรุนแรงเฉลี่ย}",
        r"\label{tab:portfolio_tier_summary}",
        r"\begin{tabular}{lp{5.2cm}rrrrr}",
        r"\toprule",
        r"\textbf{Risk Tier} & \textbf{นิยามและลักษณะปัญหา} & \textbf{จำนวน} & \textbf{สัดส่วน} & \textbf{CBA เฉลี่ย} & \textbf{IP เฉลี่ย} & \textbf{Total เฉลี่ย} \\",
        r"\midrule",
    ]
    for t in order:
        sub = df[df["Risk Tier"] == t]
        n = len(sub)
        pct = (n / total_n) * 100
        mean_cba = sub["CBA Error Score (0-100)"].mean() if n > 0 else 0
        mean_ip = sub["IP Misalignment Score (0-100)"].mean() if n > 0 else 0
        mean_sev = sub["Total Severity (0-200)"].mean() if n > 0 else 0
        tex.append(
            f"\\textbf{{{t}}} & {tier_desc[t]} & {n} & {pct:.1f}\\% & {mean_cba:.1f} & {mean_ip:.1f} & {mean_sev:.1f} \\\\"
        )
    tex.extend([
        r"\midrule",
        f"\\textbf{{รวมทั้งสิ้น}} & \\textbf{{โครงการที่ผ่านการตรวจประเมินทั้งหมด}} & \\textbf{{{total_n}}} & \\textbf{{100.0\\%}} & \\textbf{{{df['CBA Error Score (0-100)'].mean():.1f}}} & \\textbf{{{df['IP Misalignment Score (0-100)'].mean():.1f}}} & \\textbf{{{df['Total Severity (0-200)'].mean():.1f}}} \\\\",
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_portfolio_tier_summary.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_portfolio_tier_summary.tex")


# 2. ตารางสรุปตามชุดโครงการ (Program Group)
def build_program_summary():
    order = ["Apptech-68", "UpScale-68", "Export-68"]
    groups = [g for g in order if g in df["Program Group"].unique()]
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\small",
        r"\caption{การกระจายตัวของระดับความเสี่ยงและคะแนนเฉลี่ยแยกตามชุดโครงการ (Program Group)}",
        r"\label{tab:program_group_summary}",
        r"\begin{tabular}{lrrrrrrrrr}",
        r"\toprule",
        r"\textbf{ชุดโครงการ} & \textbf{รวม} & \textbf{Critical} & \textbf{High} & \textbf{Moderate} & \textbf{Low} & \textbf{Incomp.} & \textbf{CBA เฉลี่ย} & \textbf{IP เฉลี่ย} & \textbf{Total เฉลี่ย} \\",
        r"\midrule",
    ]
    for g in groups:
        sub = df[df["Program Group"] == g]
        n_crit = (sub["Risk Tier"] == "Critical").sum()
        n_high = (sub["Risk Tier"] == "High").sum()
        n_mod = (sub["Risk Tier"] == "Moderate").sum()
        n_low = (sub["Risk Tier"] == "Low").sum()
        n_inc = (sub["Risk Tier"] == "Incomplete-Data").sum()
        mcba = sub["CBA Error Score (0-100)"].mean()
        mip = sub["IP Misalignment Score (0-100)"].mean()
        mtot = sub["Total Severity (0-200)"].mean()
        tex.append(
            f"\\textbf{{{escape_latex(g)}}} & {len(sub)} & {n_crit} & {n_high} & {n_mod} & {n_low} & {n_inc} & {mcba:.1f} & {mip:.1f} & {mtot:.1f} \\\\"
        )
    tex.extend([
        r"\midrule",
        f"\\textbf{{รวมทั้งสิ้น}} & \\textbf{{{len(df)}}} & \\textbf{{{(df['Risk Tier']=='Critical').sum()}}} & \\textbf{{{(df['Risk Tier']=='High').sum()}}} & \\textbf{{{(df['Risk Tier']=='Moderate').sum()}}} & \\textbf{{{(df['Risk Tier']=='Low').sum()}}} & \\textbf{{{(df['Risk Tier']=='Incomplete-Data').sum()}}} & \\textbf{{{df['CBA Error Score (0-100)'].mean():.1f}}} & \\textbf{{{df['IP Misalignment Score (0-100)'].mean():.1f}}} & \\textbf{{{df['Total Severity (0-200)'].mean():.1f}}} \\\\",
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_program_group_summary.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_program_group_summary.tex")


# 3. ตารางเปรียบเทียบค่ากลาง (Median) ของ NPV และ BCR ทั้ง 3 ระดับ
def build_cba_level_comparison():
    comp = df[df["สถานะข้อมูล CBA"] == "Complete"].copy()
    
    def med(col):
        s = pd.to_numeric(comp[col], errors="coerce").dropna()
        return s.median() if len(s) > 0 else 0.0

    def neg_cnt(col):
        s = pd.to_numeric(comp[col], errors="coerce").dropna()
        return int((s < 0).sum())

    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\small",
        r"\caption{การเปรียบเทียบค่ามัธยฐาน (Median) และจำนวนโครงการที่ขาดทุน (NPV < 0) ระหว่างค่าที่รายงาน ระดับที่ 1 และระดับที่ 2B (เฉพาะโครงการที่มีข้อมูลคำนวณครบ 70 โครงการ)}",
        r"\label{tab:cba_level_comparison}",
        r"\begin{tabular}{lrrr}",
        r"\toprule",
        r"\textbf{ตัวชี้วัดทางการเงิน (Financial Metric)} & \textbf{ระดับ 0: Reported (Excel)} & \textbf{ระดับ 1: Re-calc (ฐาน 2568)} & \textbf{ระดับ 2B: ปรับเกณฑ์เข้ม บพท.} \\",
        r"\midrule",
        f"มัธยฐาน Ex-Post BCR (เท่า) & {med('Rep Ex-Post BCR'):,.2f} & {med('L1 Ex-Post BCR'):,.2f} & {med('L2B Ex-Post BCR'):,.2f} \\\\",
        f"มัธยฐาน Ex-Ante BCR (เท่า) & {med('Rep Ex-Ante BCR'):,.2f} & {med('L1 Ex-Ante BCR'):,.2f} & {med('L2B Ex-Ante BCR'):,.2f} \\\\",
        f"มัธยฐาน Ex-Post NPV (บาท) & {med('Rep Ex-Post NPV'):,.0f} & {med('L1 Ex-Post NPV'):,.0f} & {med('L2B Ex-Post NPV'):,.0f} \\\\",
        f"มัธยฐาน Ex-Ante NPV (บาท) & {med('Rep Ex-Ante NPV'):,.0f} & {med('L1 Ex-Ante NPV'):,.0f} & {med('L2B Ex-Ante NPV'):,.0f} \\\\",
        r"\midrule",
        f"จำนวนโครงการที่ Ex-Post NPV ติดลบ (< 0) & {neg_cnt('Rep Ex-Post NPV')} โครงการ & {neg_cnt('L1 Ex-Post NPV')} โครงการ & \\textbf{{{neg_cnt('L2B Ex-Post NPV')} โครงการ}} \\\\",
        f"จำนวนโครงการที่ Ex-Ante NPV ติดลบ (< 0) & {neg_cnt('Rep Ex-Ante NPV')} โครงการ & {neg_cnt('L1 Ex-Ante NPV')} โครงการ & \\textbf{{{neg_cnt('L2B Ex-Ante NPV')} โครงการ}} \\\\",
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ]
    (OUT_DIR / "tab_cba_level_comparison.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_cba_level_comparison.tex")


# 4. ตารางความผิดพลาดเกณฑ์ CBA ข้อ 1-10 (แยก ❌ และ ⚠️)
def build_cba_criteria_failure():
    cba_titles = [
        ("CBA ข้อ1 (ปีฐาน)", "ข้อ 1", "ปีฐาน 2568 และอัตราคิดลด 5.0% ต่อปี"),
        ("CBA ข้อ2 (กรอบเวลา)", "ข้อ 2", "กรอบระยะเวลาประเมิน Ex-Post (ถึง 2569) และ Ex-Ante (ถึง 2573)"),
        ("CBA ข้อ3 (ต้นทุน)", "ข้อ 3", "ความครบถ้วนของต้นทุนวิจัย งบปีก่อนหน้า และงบสมทบภาคี"),
        ("CBA ข้อ4 (ผู้ใช้)", "ข้อ 4", "จำนวนรายการผลประโยชน์สอดคล้องกับกลุ่มผู้ใช้ประโยชน์ (Users)"),
        ("CBA ข้อ5 (ปีเริ่ม/หน่วย)", "ข้อ 5", "ปีเริ่มเกิดผลประโยชน์ (ตั้งแต่ 2569) และความถูกต้องของหน่วยเวลา"),
        ("CBA ข้อ6 (Adoption)", "ข้อ 6", "อัตราขยายผลการยอมรับเทคโนโลยี (ไม่คงที่ และโตไม่เกิน 30%/ปี)"),
        ("CBA ข้อ7 (Contrib)", "ข้อ 7", "สัดส่วนผลจากโครงการ Contribution Share (< 100%)"),
        ("CBA ข้อ8 (Without)", "ข้อ 8", "การหักลบกรณีไม่มีโครงการ (Without Project / Counterfactual)"),
        ("CBA ข้อ9 (NPV/BCR)", "ข้อ 9", "ความสอดคล้องเชิงคณิตศาสตร์ระหว่างเครื่องหมาย NPV และค่า BCR"),
        ("CBA ข้อ10 (เพดาน)", "ข้อ 10", "ค่า BCR และ IRR ไม่เกินเพดานสูงสุดตามกลุ่มประเภทโครงการ"),
    ]
    total_n = len(df)
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\footnotesize",
        r"\setlength{\tabcolsep}{3.5pt}",
        r"\caption{สถิติผลการตรวจเกณฑ์มาตรฐาน CBA 10 ข้อ ของทั้ง 79 โครงการ}",
        r"\label{tab:cba_criteria_failure}",
        r"\begin{tabular}{lp{6.2cm}rrrr}",
        r"\toprule",
        r"\textbf{เกณฑ์} & \textbf{รายละเอียดเกณฑ์มาตรฐาน บพท.} & \textbf{ผ่าน} & \textbf{ต้องตรวจเทียบ} & \textbf{ไม่ผ่าน} & \textbf{สัดส่วนไม่ผ่าน} \\",
        r"\midrule",
    ]
    for col, num, title in cba_titles:
        if col in df.columns:
            s = df[col].astype(str)
            n_ok = s.str.contains("✅").sum()
            n_warn = s.str.contains("⚠️|⚠").sum()
            n_fail = s.str.contains("❌").sum()
            pct_fail = (n_fail / total_n) * 100
            tex.append(
                f"\\textbf{{{num}}} & {escape_latex(title)} & {n_ok} & {n_warn} & \\textbf{{{n_fail}}} & \\textbf{{{pct_fail:.1f}\\%}} \\\\"
            )
    tex.extend([
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_cba_criteria_failure.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_cba_criteria_failure.tex")


# 5. ตารางความผิดพลาด Impact Pathway 11 ข้อย่อย (ใช้รหัสจริงจาก summarize_portfolio.py)
def build_ip_criteria_failure():
    ip_items = [
        ("1.1 งบประมาณ", "1.1 งบประมาณโครงการ (งบปี 2568, งบปีก่อนหน้า และงบสมทบภาคี)"),
        ("1.2 ระยะเวลา", "1.2 ระยะเวลาดำเนินงาน (รวมระยะเวลาโครงการต่อเนื่องก่อนหน้า)"),
        ("1.3 นักวิจัย/สถาบัน", "1.3 จำนวนนักวิจัยและชื่อสถาบันของหัวหน้าโครงการ"),
        ("1.4 หน่วยงานภาคี", "1.4 รายชื่อหน่วยงานภาคีเครือข่ายร่วมดำเนินการในพื้นที่"),
        ("1.5 องค์ความรู้เดิม", "1.5 องค์ความรู้เดิมและสัดส่วนการต่อยอดจากโครงการก่อนหน้า (%)"),
        ("2.1 เรียงลำดับ Output", "2.1 การจัดเรียงลำดับผลผลิต (Output) ตามห่วงโซ่คุณค่า"),
        ("2.2 ความจับต้องได้ Output", "2.2 ความเป็นรูปธรรมและความจับต้องได้ของผลผลิต"),
        ("3.1 กลุ่ม Users", "3.1 การระบุกลุ่มผู้ใช้ประโยชน์ (Users) และจำนวนเป้าหมายชัดเจน"),
        ("3.2 Changes (With vs Without)", "3.2 การเปลี่ยนแปลงของผู้ใช้ประโยชน์ (เปรียบเทียบ With vs Without)"),
        ("4 Impact", "4.0 ผลกระทบระดับพื้นที่ (เศรษฐกิจ/สังคม/สิ่งแวดล้อม ห้ามใส่รายได้ครัวเรือน)"),
        ("5 Timeline", "5.0 เส้นเวลา 3 จุด (ปีที่เกิด Output, ปีเริ่มเกิด Outcome, ปีที่เกิด Impact)"),
    ]
    total_n = len(df)
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\footnotesize",
        r"\setlength{\tabcolsep}{3.5pt}",
        r"\caption{สถิติความบกพร่องตามองค์ประกอบของสายโซ่ผลลัพธ์ (Impact Pathway 11 ข้อย่อย)}",
        r"\label{tab:ip_criteria_failure}",
        r"\begin{tabular}{p{7.8cm}rrrrr}",
        r"\toprule",
        r"\textbf{หัวข้อในตาราง Impact Pathway (11 ข้อย่อย)} & \textbf{รวมที่ผิด} & \textbf{สัดส่วน} & \textbf{Apptech} & \textbf{UpScale} & \textbf{Export} \\",
        r"\midrule",
    ]
    for code_label, full_desc in ip_items:
        mask = df["รายการหัวข้อ IP ที่ผิด"].fillna("").astype(str).apply(
            lambda x: code_label in [p.strip() for p in x.split(",")]
        )
        n_all = mask.sum()
        pct = (n_all / total_n) * 100
        n_app = (mask & (df["Program Group"] == "Apptech-68")).sum()
        n_ups = (mask & (df["Program Group"] == "UpScale-68")).sum()
        n_exp = (mask & (df["Program Group"] == "Export-68")).sum()
        tex.append(
            f"{escape_latex(full_desc)} & \\textbf{{{n_all}}} & \\textbf{{{pct:.1f}\\%}} & {n_app} & {n_ups} & {n_exp} \\\\"
        )
    tex.extend([
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_ip_criteria_failure.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_ip_criteria_failure.tex")


# 6. ตารางข้อขัดแย้ง Cross-Check และสัญญาณวิกฤต
def build_crosscheck_conflicts():
    cc_cols = [
        ("CC2 กรอบเวลาขัดแย้ง", "Cross-check ข้อ 2: กรอบระยะเวลาใน Excel ไม่ตรงปีงบประมาณหรือ Timeline ใน IP"),
        ("งบ/กลุ่ม-ผลลัพธ์ไม่สมดุล", "ความไม่สมดุลระหว่างงบประมาณ/กลุ่มโครงการกับผลลัพธ์ที่คาดการณ์ (BCR/IRR ทะลุเพดาน หรือขาดทุนสุทธิ)"),
        ("CC3 ต้นทุนขัดแย้ง", "Cross-check ข้อ 3: ต้นทุนรวมใน Excel ไม่สอดคล้องกับงบประมาณและงบภาคีใน IP ข้อ 1.1"),
        ("Ex-Post Sign Flip (+→-)", "Ex-Post NPV Sign Flip: รายงานว่ากำไร (NPV > 0) แต่พลิกเป็นขาดทุน (NPV < 0) เมื่อคิดตามเกณฑ์ระดับ 2B"),
        ("CC4 Users/ผลประโยชน์ขัดแย้ง", "Cross-check ข้อ 4: จำนวนรายการผลประโยชน์ใน Excel ไม่สอดคล้องกับกลุ่ม Users ใน IP ข้อ 3.1/3.2"),
        ("Reported≠L1 Formula Error", "Reported vs Level 1 Mismatch: ค่า BCR ที่รายงานใน Excel ต่างจากผลคำนวณซ้ำจาก Cash Flow เดิมเกิน 20%"),
        ("เตือนหน่วยเดือน/ปี", "ความสับสนหน่วยเวลา: ระบุหน่วย Adoption ต่อเดือน แต่คำนวณผลประโยชน์สุทธิเป็นต่อปีโดยไม่ปรับหน่วย"),
        ("กลุ่ม IP ไม่ตรงชุดทุน", "การจัดกลุ่มโครงการในสไลด์ IP ไม่ตรงกับกรอบชุดทุน (เช่น ทุน UpScale-68/Export-68 แต่ระบุเป็น AppTech)"),
        ("Excel ไม่มีค่า cache", "ไฟล์ Excel ไม่มีค่า Cache ของสูตรในช่องสรุป NPV/BCR (แสดงค่าเป็น 0 หรือว่างในโหมดอ่านค่า)"),
        ("BCR สุดโต่ง (>100)", "ตัวเลข BCR สูงสุดโต่งเกิน 100 เท่า (Extreme Outlier จากการคูณหน่วยผิดหรือเคลมยอดรวมทั้งพื้นที่)"),
    ]
    total_n = len(df)
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\footnotesize",
        r"\setlength{\tabcolsep}{3.5pt}",
        r"\caption{สถิติความขัดแย้งข้ามเอกสาร (Cross-Check) และสัญญาณความผิดพลาดวิกฤตในพอร์ตโฟลิโอ}",
        r"\label{tab:crosscheck_conflicts}",
        r"\begin{tabular}{p{8.0cm}rrrrr}",
        r"\toprule",
        r"\textbf{ประเด็นความขัดแย้ง / สัญญาณวิกฤต} & \textbf{จำนวนที่พบ} & \textbf{สัดส่วน} & \textbf{Apptech} & \textbf{UpScale} & \textbf{Export} \\",
        r"\midrule",
    ]
    for col, desc in cc_cols:
        if col in df.columns:
            mask = df[col].astype(str) == "ใช่"
            n_all = mask.sum()
            pct = (n_all / total_n) * 100
            n_app = (mask & (df["Program Group"] == "Apptech-68")).sum()
            n_ups = (mask & (df["Program Group"] == "UpScale-68")).sum()
            n_exp = (mask & (df["Program Group"] == "Export-68")).sum()
            tex.append(
                f"{escape_latex(desc)} & \\textbf{{{n_all}}} & \\textbf{{{pct:.1f}\\%}} & {n_app} & {n_ups} & {n_exp} \\\\"
            )
    tex.extend([
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_crosscheck_conflicts.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_crosscheck_conflicts.tex")


# 7. ตารางโครงการระดับวิกฤต (Critical Cases ทั้ง 14 โครงการ)
def build_top_critical_cases():
    crits = df[df["Risk Tier"] == "Critical"].sort_values(by="อันดับ", ascending=True)
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\footnotesize",
        r"\setlength{\tabcolsep}{3pt}",
        r"\caption{สรุปข้อมูลโครงการที่มีความเสี่ยงระดับวิกฤต (Critical Tier) ทั้ง 14 โครงการ เรียงตามคะแนนความรุนแรง}",
        r"\label{tab:top_critical_cases}",
        r"\begin{tabular}{cp{4.1cm}llrrrcc}",
        r"\toprule",
        r"\textbf{อันดับ} & \textbf{โฟลเดอร์ / หัวหน้าโครงการ} & \textbf{ชุดทุน} & \textbf{กลุ่ม IP} & \textbf{CBA} & \textbf{IP} & \textbf{Total} & \textbf{Ex-Ante BCR (Rep$\rightarrow$L2B)} & \textbf{Sign Flip} \\",
        r"\midrule",
    ]
    for _, row in crits.iterrows():
        rk = int(row["อันดับ"])
        folder = escape_latex(str(row["โฟลเดอร์โครงการ"])[:42])
        pg = escape_latex(str(row["Program Group"]))
        grp = escape_latex(str(row["กลุ่มโครงการ"]))
        cba_sc = f"{float(row['CBA Error Score (0-100)']):.0f}"
        ip_sc = f"{float(row['IP Misalignment Score (0-100)']):.0f}"
        tot_sc = f"{float(row['Total Severity (0-200)']):.0f}"
        rep_b = fmt_num(row["Rep Ex-Ante BCR"])
        l2b_b = fmt_num(row["L2B Ex-Ante BCR"])
        bcr_str = f"{rep_b} $\\rightarrow$ {l2b_b}"
        sf = "พลิกติดลบ" if str(row["Ex-Post Sign Flip (+→-)"]) == "ใช่" else "-"
        tex.append(
            f"{rk} & {folder} & {pg} & {grp} & {cba_sc} & {ip_sc} & \\textbf{{{tot_sc}}} & {bcr_str} & {sf} \\\\"
        )
    tex.extend([
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_top_critical_cases.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_top_critical_cases.tex")


# 8. ตารางรวมทั้ง 79 โครงการสำหรับภาคผนวก ก (Longtable)
def build_all_79_projects_longtable():
    df_sorted = df.sort_values(by="อันดับ", ascending=True)
    tex = [
        r"{\footnotesize",
        r"\setlength{\tabcolsep}{2.5pt}",
        r"\begin{longtable}{cp{4.2cm}llrrrcccr}",
        r"\caption{ตารางสรุปผลการตรวจสอบและตัวชี้วัดสำคัญครบทั้ง 79 โครงการ เรียงตามลำดับคะแนนความรุนแรง} \label{tab:all_79_projects} \\",
        r"\toprule",
        r"\textbf{\#} & \textbf{ชื่อโฟลเดอร์โครงการ / นักวิจัย} & \textbf{ชุดทุน} & \textbf{Risk Tier} & \textbf{CBA} & \textbf{IP} & \textbf{รวม} & \textbf{CBAผิด} & \textbf{IPผิด} & \textbf{Ex-Ante BCR (Rep$\rightarrow$L2B)} & \textbf{L2B NPV (ลบ.)} \\",
        r"\midrule",
        r"\endfirsthead",
        r"\multicolumn{11}{l}{\textit{(ต่อจากหน้าก่อนหน้า) ตารางสรุปผลการตรวจสอบครบทั้ง 79 โครงการ}} \\",
        r"\toprule",
        r"\textbf{\#} & \textbf{ชื่อโฟลเดอร์โครงการ / นักวิจัย} & \textbf{ชุดทุน} & \textbf{Risk Tier} & \textbf{CBA} & \textbf{IP} & \textbf{รวม} & \textbf{CBAผิด} & \textbf{IPผิด} & \textbf{Ex-Ante BCR (Rep$\rightarrow$L2B)} & \textbf{L2B NPV (ลบ.)} \\",
        r"\midrule",
        r"\endhead",
        r"\midrule",
        r"\multicolumn{11}{r}{\textit{มีต่อหน้าถัดไป...}} \\",
        r"\endfoot",
        r"\bottomrule",
        r"\endlastfoot",
    ]
    for _, row in df_sorted.iterrows():
        rk = int(row["อันดับ"])
        folder = str(row["โฟลเดอร์โครงการ"]).strip()
        if len(folder) > 38:
            folder = folder[:36] + "..."
        folder_esc = escape_latex(folder)
        pg = escape_latex(str(row["Program Group"]).replace("-68", ""))
        tier = escape_latex(str(row["Risk Tier"]).replace("Incomplete-Data", "Incomp."))
        cba_sc = f"{float(row['CBA Error Score (0-100)']):.0f}"
        ip_sc = f"{float(row['IP Misalignment Score (0-100)']):.0f}"
        tot_sc = f"{float(row['Total Severity (0-200)']):.0f}"
        cba_f = f"{int(row['จำนวนข้อ CBA ที่ผิด'])}/7"
        ip_f = f"{int(row['จำนวนข้อ IP ที่ผิด (จาก 11)'])}/11"
        rep_b = fmt_num(row["Rep Ex-Ante BCR"])
        l2b_b = fmt_num(row["L2B Ex-Ante BCR"])
        bcr_str = f"{rep_b}$\\rightarrow${l2b_b}"
        npv_m = fmt_mbaht(row["L2B Ex-Ante NPV"])
        tex.append(
            f"{rk} & {folder_esc} & {pg} & {tier} & {cba_sc} & {ip_sc} & \\textbf{{{tot_sc}}} & {cba_f} & {ip_f} & {bcr_str} & {npv_m} \\\\"
        )
    tex.append(r"\end{longtable}")
    tex.append(r"}")
    (OUT_DIR / "tab_all_79_projects.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_all_79_projects.tex")


# 9. ตารางโครงการกลุ่มข้อมูลไม่สมบูรณ์ (Incomplete-Data 9 โครงการ) สำหรับภาคผนวก ข
def build_incomplete_projects_table():
    inc = df[df["Risk Tier"] == "Incomplete-Data"].sort_values(by="อันดับ", ascending=True)
    tex = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\footnotesize",
        r"\setlength{\tabcolsep}{3pt}",
        r"\caption{รายชื่อโครงการที่ข้อมูลการคำนวณ CBA ในไฟล์ Excel ไม่ครบถ้วน (Incomplete-Data จำนวน 9 โครงการ)}",
        r"\label{tab:incomplete_projects}",
        r"\begin{tabular}{cp{4.2cm}lp{2.2cm}rrp{3.6cm}}",
        r"\toprule",
        r"\textbf{อันดับ} & \textbf{โฟลเดอร์โครงการ / หัวหน้าโครงการ} & \textbf{ชุดทุน} & \textbf{รหัส NRIIS} & \textbf{รายการต้นทุน} & \textbf{รายการผลประโยชน์} & \textbf{สาเหตุที่ประเมิน CBA เชิงลึกไม่ได้} \\",
        r"\midrule",
    ]
    for _, row in inc.iterrows():
        rk = int(row["อันดับ"])
        folder = escape_latex(str(row["โฟลเดอร์โครงการ"])[:42])
        pg = escape_latex(str(row["Program Group"]))
        nriis = escape_latex(str(row["รหัส NRIIS"])[:22])
        nc = int(row["จำนวนรายการต้นทุน"])
        nb = int(row["จำนวนรายการผลประโยชน์"])
        reason = escape_latex(str(row["เหตุผลข้อมูลไม่ครบ"]))
        tex.append(f"{rk} & {folder} & {pg} & {nriis} & {nc} & {nb} & {reason} \\\\")
    tex.extend([
        r"\bottomrule",
        r"\end{tabular}",
        r"\end{table}",
    ])
    (OUT_DIR / "tab_incomplete_projects.tex").write_text("\n".join(tex), encoding="utf-8")
    print("generated tab_incomplete_projects.tex")


if __name__ == "__main__":
    build_tier_summary()
    build_program_summary()
    build_cba_level_comparison()
    build_cba_criteria_failure()
    build_ip_criteria_failure()
    build_crosscheck_conflicts()
    build_top_critical_cases()
    build_all_79_projects_longtable()
    build_incomplete_projects_table()
