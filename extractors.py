import hashlib
import re
import unicodedata
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import openpyxl
from docx import Document
from pypdf import PdfReader


def make_safe_slug(name: str, max_bytes: int = 150) -> str:
    """
    แปลงชื่อโฟลเดอร์/ชื่อกลุ่มให้ปลอดภัยสำหรับสร้างชื่อไฟล์บน macOS/Windows (กัน File name too long):
    - หากชื่อเดิมไม่เกิน max_bytes จะคงชื่อเดิมไว้
    - หากยาวเกิน จะตัดตามขอบเขต UTF-8 และต่อท้ายด้วยรหัสแฮช 8 หลักเพื่อไม่ให้ชื่อซ้ำกัน
    """
    normalized = unicodedata.normalize("NFC", name).strip()
    clean = re.sub(r'[<>:"/\\|?*\r\n\t]+', "_", normalized).rstrip(" .")
    if not clean:
        clean = "unnamed"

    if len(clean.encode("utf-8")) <= max_bytes:
        return clean

    short_hash = hashlib.md5(normalized.encode("utf-8")).hexdigest()[:8]
    budget = max_bytes - 9  # เผื่อ "_" + hash 8 ตัวอักษร
    chars = []
    used = 0
    for ch in clean:
        ch_bytes = len(ch.encode("utf-8"))
        if used + ch_bytes > budget:
            break
        chars.append(ch)
        used += ch_bytes

    prefix = "".join(chars).rstrip(" ._-")
    return f"{prefix}_{short_hash}" if prefix else short_hash


def get_report_paths(
    project_folder,
    processed_dir: Path = Path("data/processed"),
    program_group: str = "",
) -> tuple[Path, Path, str]:
    """คืนค่า (เส้นทางไฟล์ .md รายงาน, โฟลเดอร์ debug, ชื่อไฟล์แบบปลอดภัย) แยกโฟลเดอร์ย่อยตาม program_group"""
    folder = Path(project_folder)
    proj_slug = make_safe_slug(folder.name, max_bytes=150)

    if program_group and program_group.strip():
        group_slug = make_safe_slug(program_group, max_bytes=120)
        report_path = processed_dir / group_slug / f"{proj_slug}_audit_report.md"
        debug_dir = processed_dir / "debug" / group_slug / proj_slug
    else:
        report_path = processed_dir / f"{proj_slug}_audit_report.md"
        debug_dir = processed_dir / "debug" / proj_slug

    return report_path, debug_dir, proj_slug


def iter_project_files(folder_path) -> list[Path]:
    """
    ค้นหาไฟล์ทั้งหมดในโฟลเดอร์โครงการ รวมถึงไฟล์ในโฟลเดอร์ย่อยที่ซ้อนอยู่ข้างใน:
    - ข้ามไฟล์/โฟลเดอร์ซ่อน (.), ไฟล์ชั่วคราว (~$), และโฟลเดอร์ขยะ __MACOSX
    - เรียงลำดับให้ไฟล์ที่อยู่ชั้นบนสุดมาก่อน แล้วค่อยเรียงตามชื่อไฟล์
    """
    root = Path(folder_path)
    files = []
    for p in root.rglob("*"):
        if not p.is_file():
            continue
        rel_parts = p.relative_to(root).parts
        if any(part.startswith((".", "~$")) or part == "__MACOSX" for part in rel_parts):
            continue
        files.append(p)

    files.sort(key=lambda p: (len(p.relative_to(root).parts), str(p.relative_to(root)).lower()))
    return files


def _extract_shape_text(shape):
    """ดึงข้อความจาก shape รวมถึงกล่องข้อความที่ถูก Group ไว้และตารางใน PPTX"""
    lines = []
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            lines.extend(_extract_shape_text(child))
    else:
        if getattr(shape, "has_text_frame", False):
            for p in shape.text_frame.paragraphs:
                text = p.text.strip()
                if text:
                    lines.append(text)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                row_text = " | ".join(cell.text.strip().replace("\n", " ") for cell in row.cells)
                if row_text.strip(" |"):
                    lines.append(f"| {row_text} |")
    return lines


def read_pptx(file_path):
    prs = Presentation(file_path)
    slides_out = []
    for i, slide in enumerate(prs.slides, start=1):
        lines = [f"### Slide {i}"]
        for shape in slide.shapes:
            lines.extend(_extract_shape_text(shape))
        slides_out.append("\n".join(lines))
    return "\n\n".join(slides_out)


def _format_cell(val):
    if val is None:
        return ""
    if isinstance(val, float):
        if val.is_integer():
            return f"{int(val):,}"
        return f"{val:,.4f}".rstrip("0").rstrip(".")
    if isinstance(val, int):
        return f"{val:,}"
    return str(val).strip().replace("\n", " ")


def read_xlsx_values(file_path):
    """อ่านไฟล์ Excel แปลงเป็น Markdown Table (ใช้งานเมื่อ include_xlsx=True เท่านั้น)"""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheets_out = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows_data = []
        max_col_used = 0

        for row in ws.iter_rows(values_only=True):
            formatted = [_format_cell(c) for c in row]
            if any(cell != "" for cell in formatted):
                last_idx = max(idx for idx, val in enumerate(formatted) if val != "") + 1
                max_col_used = max(max_col_used, last_idx)
                rows_data.append(formatted)

        if not rows_data:
            continue

        md_lines = [f"### Sheet: {sheet_name}"]
        for r_idx, row in enumerate(rows_data):
            trimmed = row[:max_col_used]
            trimmed += [""] * (max_col_used - len(trimmed))
            md_lines.append("| " + " | ".join(trimmed) + " |")
            if r_idx == 0:
                md_lines.append("| " + " | ".join(["---"] * max_col_used) + " |")
        sheets_out.append("\n".join(md_lines))

    wb.close()
    return "\n\n".join(sheets_out)


def read_doc_or_pdf(file_path):
    ext = Path(file_path).suffix.lower()
    if ext == ".docx":
        doc = Document(file_path)
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_txt = " | ".join(c.text.strip().replace("\n", " ") for c in row.cells)
                if row_txt.strip(" |"):
                    parts.append(f"| {row_txt} |")
        return "\n".join(parts)
    elif ext == ".pdf":
        reader = PdfReader(file_path)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    return ""


def load_project_folder(folder_path, include_xlsx=False):
    """อ่านไฟล์ในโฟลเดอร์โครงการและโฟลเดอร์ย่อย (ค่าเริ่มต้นไม่อ่าน .xlsx ซ้ำ เพราะให้ cba_engine.py จัดการโดยตรง)"""
    root = Path(folder_path)
    data = {"pptx": "", "xlsx": "", "extra": ""}

    for file in iter_project_files(root):
        rel_name = str(file.relative_to(root))
        ext = file.suffix.lower()
        try:
            if ext == ".pptx":
                data["pptx"] += f"\n[File: {rel_name}]\n" + read_pptx(file)
            elif ext == ".xlsx" and include_xlsx:
                data["xlsx"] += f"\n[File: {rel_name}]\n" + read_xlsx_values(file)
            elif ext in [".docx", ".pdf"]:
                data["extra"] += f"\n[File: {rel_name}]\n" + read_doc_or_pdf(file)
        except Exception as e:
            warn = f"\n[File: {rel_name}] ⚠️ อ่านไฟล์ไม่สำเร็จ: {type(e).__name__}: {e}\n"
            if ext == ".pptx":
                data["pptx"] += warn
            elif ext in [".docx", ".pdf"]:
                data["extra"] += warn

    return data
