import re
from pathlib import Path
from crewai import Agent, Task, Crew, Process, LLM
from extractors import load_project_folder, iter_project_files, get_report_paths
from cba_engine import analyze_cba, build_cba_markdown_tables, score_cba_file


def load_manual_section(file_path: str, section_name: str) -> str:
    text = Path(file_path).read_text(encoding="utf-8")
    pattern = rf"<!-- SECTION:{section_name} -->(.*?)<!-- END:{section_name} -->"
    match = re.search(pattern, text, flags=re.DOTALL)
    if not match:
        raise ValueError(f"ไม่พบหัวข้อ {section_name} ในไฟล์ {file_path}")
    return match.group(1).strip()


def pick_best_xlsx(xlsx_files: list[Path]) -> Path | None:
    """กรณีมีไฟล์ .xlsx หลายไฟล์ในโฟลเดอร์/โฟลเดอร์ย่อย ให้เลือกไฟล์ที่มีชีต CBA และมีผลการคำนวณจริงครบถ้วนที่สุด"""
    if not xlsx_files:
        return None
    if len(xlsx_files) == 1:
        return xlsx_files[0]

    best_file = xlsx_files[0]
    best_score = (False, False, False, -1, False, 0.0)
    for f in xlsx_files:
        try:
            sc = score_cba_file(f)
            if sc > best_score:
                best_score = sc
                best_file = f
        except Exception:
            continue
    return best_file


def _detect_group(ip_audit_text: str) -> str:
    """ดึงกลุ่มโครงการจากบรรทัด 'กลุ่มโครงการ:' เพื่อไม่ให้จับผิดคำในเนื้อหาอธิบาย"""
    m = re.search(r"กลุ่มโครงการ\s*:\s*(.+)", ip_audit_text)
    target = m.group(1) if m else ip_audit_text[:300]
    for g in ["Upscale", "ศูนย์ถ่ายทอดเทคโนโลยี", "AppTech"]:
        if g.lower() in target.lower():
            return g
    return "AppTech"


def run_single_project(project_folder: str, program_group: str | None = None):
    folder = Path(project_folder)
    project_name = folder.name

    # หากไม่ได้ส่งชื่อกลุ่มมาตรงๆ ให้ดึงจากชื่อโฟลเดอร์แม่ (กรณีจัดโครงสร้าง 2 ชั้น data/raw/<กลุ่ม>/<โครงการ>)
    if program_group is None:
        program_group = folder.parent.name if folder.parent.name.lower() != "raw" else ""

    # 1. โหลดเกณฑ์จากคู่มือกลาง
    manual_file = "impact_pathway_cba_2568.md"
    PROGRAM_PARAMS = load_manual_section(manual_file, "PROGRAM_PARAMS")
    IP_CRITERIA = load_manual_section(manual_file, "IP_CRITERIA")
    CBA_CRITERIA = load_manual_section(manual_file, "CBA_CRITERIA")

    # 2. เช็กความครบถ้วนไฟล์ต้นทางทั้งหมด (รวมไฟล์ในโฟลเดอร์ย่อย)
    files = iter_project_files(folder)
    pptx_files = [f for f in files if f.suffix.lower() == ".pptx"]
    xlsx_files = [f for f in files if f.suffix.lower() == ".xlsx"]
    extra_files = [f for f in files if f.suffix.lower() in {".docx", ".pdf"}]

    has_pptx = len(pptx_files) > 0
    has_xlsx = len(xlsx_files) > 0
    has_extra = len(extra_files) > 0

    project_data = load_project_folder(folder, include_xlsx=False)

    # 3. ประมวลผล Excel CBA ด้วย Python (คัดไฟล์และชีตที่มีผลการคำนวณจริงอัตโนมัติ)
    xlsx_path = pick_best_xlsx(xlsx_files)
    if xlsx_path is not None:
        cba_init = analyze_cba(xlsx_path, group="AppTech")
        cba_summary_for_llm = build_cba_markdown_tables(cba_init)
    else:
        cba_init = None
        cba_summary_for_llm = "⚠️ **ไม่พบไฟล์ Excel (.xlsx) ในโฟลเดอร์โครงการ** ไม่สามารถคำนวณและตรวจสอบ CBA ได้"

    pptx_text = project_data["pptx"][:8000] if has_pptx else "⚠️ ไม่พบไฟล์ Impact Pathway (.pptx) ในโฟลเดอร์โครงการ"
    extra_text = project_data["extra"][:6000] if has_extra else "ไม่ปรากฏเอกสารรายละเอียดเพิ่มเติม (.docx/.pdf)"

    # 4. ตั้งค่า Ollama LLM (หากย้ายไปรันบน Windows i5 เปลี่ยนเป็น "ollama/qwen2.5:3b")
    local_llm = LLM(
        model="ollama/qwen2.5",
        base_url="http://localhost:11434",
        temperature=0.2,
        max_tokens=2048,
        frequency_penalty=0.2,
        stream=True,
        timeout=300,
        max_retries=1,
    )

    # 5. สร้างทีม 3 Agents
    ip_extractor = Agent(
        role="นักถอดความ Impact Pathway",
        goal="ถอดข้อความจริงจาก PPTX และเอกสารแนบ แยกเป็น 5 กล่องครบถ้วนโดยไม่วิจารณ์",
        backstory="ผู้ช่วยวิจัยที่อ่านเอกสารละเอียด ถอดข้อเท็จจริงตรงตามสไลด์เป๊ะๆ",
        llm=local_llm,
        allow_delegation=False,
        max_retry_limit=0,
        verbose=True,
    )

    ip_auditor = Agent(
        role="ผู้ประเมิน Impact Pathway บพท.",
        goal="จัดกลุ่มโครงการ และตรวจ Impact Pathway ครบทุกข้อย่อย (1.1-1.5, 2.1-2.2, 3.1-3.2, 4, 5) อย่างเคร่งครัด",
        backstory="ผู้เชี่ยวชาญประเมินผลกระทบงานวิจัย ยึดเกณฑ์ บพท. เป๊ะ ห้ามปล่อยผ่านรายได้ครัวเรือนในช่อง Impact",
        llm=local_llm,
        allow_delegation=False,
        max_retry_limit=0,
        verbose=True,
    )

    cba_reviewer = Agent(
        role="นักเศรษฐศาสตร์ตรวจความสอดคล้องและผู้ร่างข้อความปรับแก้",
        goal="ตรวจ Cross-check ระหว่าง Impact Pathway กับผลคำนวณ Python CBA พร้อมให้ความเห็นและร่างข้อความปรับแก้สำเร็จรูป",
        backstory="ผู้เชี่ยวชาญ CBA และสำนวนวิชาการตามแนวทาง รศ.ดร.สุวรรณา ประณีตวตกุล",
        llm=local_llm,
        allow_delegation=False,
        max_retry_limit=0,
        verbose=True,
    )

    # 6. กำหนด Tasks
    t1_extract = Task(
        description=f"""
        ถอดข้อความและความหมายจริงของโครงการ '{project_name}' จากเอกสารด้านล่าง (ห้ามวิจารณ์ หากไม่พบไฟล์หรือข้อมูลให้ระบุว่า 'ไม่ปรากฏ'):
        [เอกสารแนบ]: {extra_text}
        [Impact Pathway PPTX]: {pptx_text}

        สรุปแยก 5 กล่องให้ชัดเจน:
        1. Input: (1.1) งบปี 2568 และงบปีก่อนหน้า/งบสมทบภาคี (1.2) ระยะเวลารวมโครงการก่อนหน้า (1.3) จำนวนนักวิจัยและสถาบันหัวหน้าโครงการ (1.4) หน่วยงานภาคี (1.5) องค์ความรู้เดิมจากโครงการก่อนหน้า
        2. Output: รายการผลผลิตทั้งหมดตามลำดับจริงในสไลด์
        3. Outcome: ระบุจำนวนกลุ่ม Users และชื่อแต่ละกลุ่ม พร้อม Changes ของแต่ละกลุ่ม
        4. Impact: ข้อความด้านเศรษฐกิจ, สังคม, สิ่งแวดล้อมตามที่เขียนจริง
        5. Timeline: ระบุปีที่เกิดผลผลิต, ปีที่เริ่มเกิด Outcome หลังจบโครงการ, และปีที่เกิด Impact ตามที่เขียนจริง
        """,
        expected_output="สรุปข้อความที่ถอดได้จริงจาก Impact Pathway ครบทั้ง 5 กล่อง",
        agent=ip_extractor,
    )

    t2_ip_audit = Task(
        description=f"""
        ใช้เกณฑ์ต่อไปนี้ประเมินข้อมูลที่ถอดได้จาก Task 1:
        {PROGRAM_PARAMS}
        {IP_CRITERIA}

        กฎเหล็กที่ห้ามละเลย:
        - บรรทัดแรกสุดให้ระบุกลุ่มโครงการชัดเจนในรูปแบบ: `กลุ่มโครงการ: AppTech` หรือ `กลุ่มโครงการ: Upscale` หรือ `กลุ่มโครงการ: ศูนย์ถ่ายทอดเทคโนโลยี`
        - ตารางต้องมีครบทั้ง 11 แถว ห้ามข้ามและห้ามซ้ำแถว ได้แก่: 1.1 งบประมาณ, 1.2 ระยะเวลา, 1.3 นักวิจัยและสถาบัน, 1.4 หน่วยงานภาคี, 1.5 องค์ความรู้เดิม, 2.1 การเรียงลำดับ Output, 2.2 ความจับต้องได้ของ Output, 3.1 กลุ่ม Users, 3.2 Changes (With vs Without), 4 Impact (เศรษฐกิจ/สังคม/สิ่งแวดล้อม), และ 5 Timeline (ต้องเช็กครบ 3 จุด: ปีที่เกิดผลผลิต / ปีที่เริ่มเกิด Outcome หลังจบโครงการ / ปีที่เกิด Impact)
        - หากช่อง Impact นำตัวเลขรายได้ระดับรายบุคคล/ครัวเรือนมาใส่ ต้องฟันธงว่า "ไม่ถูกต้อง/ไม่เห็นด้วย" ทันที
        - หากไม่มีไฟล์ PPTX ให้ระบุในตารางว่า "ไม่สามารถประเมินได้ (ขาดไฟล์ PPTX)"

        แสดงผลเป็นตาราง Markdown 5 คอลัมน์:
        | หัวข้อ | สิ่งที่ถอดความได้ | เกณฑ์มาตรฐาน | ผลการประเมิน (ถูก/ผิด, เห็นด้วย/ไม่เห็นด้วย) | เหตุผลและแนวทางแก้ไข |
        """,
        expected_output="บรรทัดระบุกลุ่มโครงการ และตารางประเมิน Impact Pathway ครบทั้ง 11 แถวโดยไม่มีแถวซ้ำ",
        agent=ip_auditor,
        context=[t1_extract],
    )

    t3_cba_review = Task(
        description=f"""
        พิจารณาผลการถอด Impact Pathway (Task 1), ผลการประเมิน IP (Task 2) และผลคำนวณ CBA ด้านล่าง:
        {cba_summary_for_llm}

        เกณฑ์ CBA อ้างอิง:
        {CBA_CRITERIA}

        งานที่ต้องทำ (ห้ามคำนวณเลขใหม่เอง ให้ยึดตัวเลขจาก Python ด้านบน หากขาดไฟล์ใดให้ระบุข้อจำกัดชัดเจน):
        1. **ประเมินสถานะภาพรวม:** ระบุสถานะ (🟢 ผ่านเกณฑ์สมบูรณ์ | 🟡 ผ่านแบบมีเงื่อนไข | 🔴 ต้องปรับแก้ใหญ่) และ Top 3 Red Flags
        2. **ความเห็นตรวจชนข้ามไฟล์ (Cross-check IP vs. CBA) และวิจารณ์ผลระดับ 1–2:**
           - เช็กข้อ 2 (กรอบเวลา) และข้อ 3 (ต้นทุนใน Excel ครบตามที่ IP ระบุงบก่อนปี 2568/งบภาคีหรือไม่)
           - เช็กข้อ 4 (จำนวนรายการผลประโยชน์ที่มีค่าจริงใน Excel เท่ากับจำนวนกลุ่ม User ใน IP หรือไม่)
           - ให้ความเห็นต่อจุดผิดพลาดที่ Python ตรวจพบ พร้อมเปรียบเทียบผลระดับ 1 กับระดับ 2B
        3. **ชุดข้อความปรับแก้สำเร็จรูป (Ready-to-Use Revision Copy):**
           - ร่างข้อความปรับแก้สำหรับ Outputs, Outcomes, Impacts (ตามสำนวนวิชาการ รศ.ดร.สุวรรณา ประณีตวตกุล) และ Timeline 3 ระยะ
           - สรุปรายการแก้ไขไฟล์ Excel CBA เป็นข้อๆ (หรือระบุให้ส่งไฟล์ Excel เพิ่มเติมหากขาดไฟล์)
        """,
        expected_output="สรุปสถานะและ Red Flags, ความเห็น Cross-check CBA, และชุดข้อความปรับแก้สำเร็จรูปครบถ้วน",
        agent=cba_reviewer,
        context=[t1_extract, t2_ip_audit],
    )

    crew = Crew(
        agents=[ip_extractor, ip_auditor, cba_reviewer],
        tasks=[t1_extract, t2_ip_audit, t3_cba_review],
        process=Process.sequential,
    )
    crew.kickoff()

    # 7. อัปเดตผล CBA ตามกลุ่มโครงการจริง (ถ้ามีไฟล์ Excel)
    ip_audit_text = str(t2_ip_audit.output)
    detected_group = _detect_group(ip_audit_text)

    if xlsx_path is not None:
        cba_final = analyze_cba(xlsx_path, group=detected_group)
        cba_final_md = build_cba_markdown_tables(cba_final)
        nriis_code = cba_final["parsed"]["nriis_code"] or "-"
        project_title = cba_final["parsed"]["project_title"] or project_name
        xlsx_rel = str(xlsx_path.relative_to(folder))
        sheet_info = f"`{xlsx_rel}` -> ชีต `{cba_final['parsed']['sheet_name']}` (สูตร: {cba_final['parsed']['formula_count']})"
    else:
        cba_final_md = "⚠️ **ไม่สามารถตรวจสอบ CBA ได้ เนื่องจากไม่พบไฟล์ Excel (.xlsx) ในโฟลเดอร์โครงการ**"
        nriis_code = "-"
        project_title = project_name
        sheet_info = "-"

    # 8. Python ประกอบไฟล์ .md ขั้นสุดท้าย (แยกโฟลเดอร์ปลายทางตาม program_group)
    final_md = f"""# รายงานการตรวจสอบ Impact Pathway และ CBA: {project_name}

## ข้อมูลสรุปโครงการ (Project Metadata)
- **กลุ่มชุดโครงการ (Program Group):** {program_group or "-"}
- **รหัส/โฟลเดอร์โครงการ:** {project_name}
- **รหัส NRIIS (จาก Excel):** {nriis_code}
- **ชื่อโครงการ:** {project_title}
- **กลุ่มประเภทโครงการ บพท.:** {detected_group}
- **ไฟล์และชีต Excel ที่ใช้วิเคราะห์:** {sheet_info}
- **Checklist เอกสารต้นทาง:** PPTX (`{'มี' if has_pptx else 'ขาด'}`) | XLSX (`{'มี' if has_xlsx else 'ขาด'}`) | เอกสารเสริม (`{'มี' if has_extra else 'ขาด'}`)

---

## ส่วนที่ 1: การถอดความและประเมิน Impact Pathway
{ip_audit_text}

---

## ส่วนที่ 2: การถอดค่า การคำนวณเทียบ (ระดับ 1–2) และตรวจเกณฑ์ CBA
{cba_final_md}

---

## ส่วนที่ 3: ความเห็นตรวจชนข้ามไฟล์ (Cross-check) และชุดข้อความปรับแก้สำเร็จรูป
{str(t3_cba_review.output)}
"""

    out_path, debug_dir, _ = get_report_paths(folder, program_group=program_group)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    debug_dir.mkdir(parents=True, exist_ok=True)

    (debug_dir / "01_ip_extract.md").write_text(str(t1_extract.output), encoding="utf-8")
    (debug_dir / "02_ip_audit.md").write_text(ip_audit_text, encoding="utf-8")
    (debug_dir / "03_cba_python.md").write_text(cba_final_md, encoding="utf-8")
    (debug_dir / "04_cba_review.md").write_text(str(t3_cba_review.output), encoding="utf-8")

    out_path.write_text(final_md, encoding="utf-8")
    print(f"\n✅ บันทึกรายงานฉบับสมบูรณ์เรียบร้อยที่: {out_path}")


if __name__ == "__main__":
    run_single_project("data/raw/Apptech-68/P01")
