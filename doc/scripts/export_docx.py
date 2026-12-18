"""
export_docx.py
รวมไฟล์ LaTeX ทั้งหมดเป็นไฟล์เดียวที่สะอาดสำหรับ Pandoc และแปลงเป็น doc/build/executive_report.docx
"""
from pathlib import Path
import re
import subprocess

DOC_DIR = Path(__file__).resolve().parent.parent
MAIN_TEX = DOC_DIR / "main.tex"
PANDOC_TEX = DOC_DIR / "build" / "main_pandoc.tex"
OUT_DOCX = DOC_DIR / "build" / "executive_report.docx"
PANDOC_BIN = "/Users/nagasu/miniforge3/envs/data-ai/bin/pandoc"

def inline_inputs(text: str, base_dir: Path) -> str:
    def repl(m):
        rel = m.group(1).strip()
        if rel == "preamble.tex" or rel == "preamble":
            return ""
        p = base_dir / rel
        if not p.suffix:
            p = p.with_suffix(".tex")
        sub = p.read_text(encoding="utf-8")
        return inline_inputs(sub, base_dir)
    return re.sub(r"\\input\{([^}]+)\}", repl, text)

raw = MAIN_TEX.read_text(encoding="utf-8")
flat = inline_inputs(raw, DOC_DIR)

cleaned_lines = []
for ln in flat.splitlines():
    if "\\titleformat" in ln or "\\normalfont\\fontsize" in ln:
        continue
    cleaned_lines.append(ln)

flat_clean = "\n".join(cleaned_lines).replace(".pdf}", ".png}")
PANDOC_TEX.write_text(flat_clean, encoding="utf-8")

cmd = [
    PANDOC_BIN,
    str(PANDOC_TEX),
    f"--resource-path={DOC_DIR}:{DOC_DIR / 'figures'}",
    "--toc",
    "-o",
    str(OUT_DOCX),
]
subprocess.run(cmd, check=True)
print(f"Successfully generated {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
