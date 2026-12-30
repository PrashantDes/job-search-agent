"""Generate ATS-friendly tailored resumes (.docx + .pdf) and read local master resumes."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from fpdf import FPDF
from fpdf.enums import XPos, YPos
from pypdf import PdfReader

WORKSPACE = Path(__file__).resolve().parent.parent
APPLICATIONS_DIR = WORKSPACE / "Applications"


def slugify(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", text.strip())
    return cleaned.strip("_")[:60] or "Untitled"


def safe_latin1(text: str) -> str:
    replacements = {
        "\u2013": "-",
        "\u2014": "-",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2022": "-",
        "\u20b9": "INR ",
        "\u00a0": " ",
    }
    for src, dst in replacements.items():
        text = text.replace(src, dst)
    return text.encode("latin-1", "replace").decode("latin-1")


def find_local_master_resume(workspace: Path = WORKSPACE) -> Path | None:
    candidates: list[Path] = []
    for ext in ("*.pdf", "*.docx"):
        for path in workspace.glob(ext):
            if "peter_pandey" in path.name.lower():
                continue
            if "resume" in path.name.lower() or "cv" in path.name.lower() or "prashant" in path.name.lower():
                candidates.append(path)
    return candidates[0] if candidates else None


def extract_resume_text(path: Path) -> str:
    if path.suffix.lower() == ".pdf":
        reader = PdfReader(str(path))
        return "\n".join((page.extract_text() or "") for page in reader.pages).strip()
    if path.suffix.lower() == ".docx":
        doc = Document(str(path))
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if row_txt:
                    parts.append(row_txt)
        return "\n".join(parts)
    raise ValueError(f"Unsupported resume format: {path.suffix}")


def build_docx(data: dict[str, Any], out_path: Path) -> None:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

    navy = RGBColor(0x1E, 0x3A, 0x8A)
    dark = RGBColor(0x1F, 0x29, 0x37)
    muted = RGBColor(0x4B, 0x55, 0x63)

    # Header
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h.paragraph_format.space_after = Pt(2)
    run = h.add_run(data["name"])
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = navy

    if data.get("headline"):
        sub = doc.add_paragraph()
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub.paragraph_format.space_after = Pt(3)
        r = sub.add_run(data["headline"])
        r.font.size = Pt(10.5)
        r.bold = True
        r.font.color.rgb = dark

    contact = " | ".join(x for x in data.get("contact_items", []) if x)
    if contact:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_after = Pt(8)
        cr = cp.add_run(contact)
        cr.font.size = Pt(9)
        cr.font.color.rgb = muted

    def add_section_heading(title: str) -> None:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(title.upper())
        r.bold = True
        r.font.size = Pt(10.5)
        r.font.color.rgb = navy

    if data.get("summary"):
        add_section_heading("Professional Summary")
        p = doc.add_paragraph(data["summary"])
        p.paragraph_format.space_after = Pt(4)
        for r in p.runs:
            r.font.size = Pt(9.5)

    if data.get("skills"):
        add_section_heading("Technical Skills")
        for skill_group in data["skills"]:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            label = skill_group.get("category", "")
            items = skill_group.get("items", "")
            if label:
                r1 = p.add_run(f"{label}: ")
                r1.bold = True
                r1.font.size = Pt(9.5)
            r2 = p.add_run(items)
            r2.font.size = Pt(9.5)

    if data.get("experience"):
        add_section_heading("Experience")
        for exp in data["experience"]:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(1)
            r1 = p.add_run(f"{exp.get('role', '')} — {exp.get('company', '')}")
            r1.bold = True
            r1.font.size = Pt(10)
            if exp.get("dates"):
                r2 = p.add_run(f"  ({exp['dates']})")
                r2.font.size = Pt(9)
                r2.font.color.rgb = muted
            for bullet in exp.get("bullets", []):
                bp = doc.add_paragraph(style="List Bullet")
                bp.paragraph_format.space_after = Pt(1.5)
                br = bp.add_run(bullet)
                br.font.size = Pt(9.5)

    if data.get("projects"):
        add_section_heading("Key Projects")
        for proj in data["projects"]:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(1)
            r1 = p.add_run(proj.get("name", ""))
            r1.bold = True
            r1.font.size = Pt(10)
            if proj.get("tech"):
                r2 = p.add_run(f" | {proj['tech']}")
                r2.font.size = Pt(9)
                r2.font.color.rgb = muted
            for bullet in proj.get("bullets", []):
                bp = doc.add_paragraph(style="List Bullet")
                bp.paragraph_format.space_after = Pt(1.5)
                br = bp.add_run(bullet)
                br.font.size = Pt(9.5)

    if data.get("education"):
        add_section_heading("Education")
        for edu in data["education"]:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            r1 = p.add_run(f"{edu.get('degree', '')} — {edu.get('institution', '')}")
            r1.bold = True
            r1.font.size = Pt(9.5)
            if edu.get("details"):
                r2 = p.add_run(f" ({edu['details']})")
                r2.font.size = Pt(9)
                r2.font.color.rgb = muted

    if data.get("certifications"):
        add_section_heading("Certifications")
        for cert in data["certifications"]:
            bp = doc.add_paragraph(style="List Bullet")
            bp.paragraph_format.space_after = Pt(1.5)
            br = bp.add_run(cert)
            br.font.size = Pt(9.2)

    doc.save(str(out_path))


def build_pdf(data: dict[str, Any], out_path: Path) -> None:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.set_margins(15, 13, 15)
    pdf.add_page()
    w = pdf.epw

    def mcell(h: float, text: str, align: str = "L") -> None:
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(w, h, safe_latin1(text), align=align, new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    # Name
    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(30, 58, 138)
    pdf.cell(w, 8, safe_latin1(data["name"]), align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

    if data.get("headline"):
        pdf.set_font("Helvetica", "B", 10)
        pdf.set_text_color(31, 41, 55)
        mcell(5, data["headline"], align="C")

    contact = " | ".join(x for x in data.get("contact_items", []) if x)
    if contact:
        pdf.set_font("Helvetica", "", 8.5)
        pdf.set_text_color(75, 85, 99)
        mcell(4.5, contact, align="C")
    pdf.ln(2)

    def heading(title: str) -> None:
        pdf.ln(2)
        pdf.set_x(pdf.l_margin)
        pdf.set_font("Helvetica", "B", 10.5)
        pdf.set_text_color(30, 58, 138)
        pdf.cell(w, 6, safe_latin1(title.upper()), new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        y = pdf.get_y()
        pdf.set_draw_color(203, 213, 225)
        pdf.line(pdf.l_margin, y, pdf.w - pdf.r_margin, y)
        pdf.ln(1.5)
        pdf.set_text_color(31, 41, 55)

    if data.get("summary"):
        heading("Professional Summary")
        pdf.set_font("Helvetica", "", 9.5)
        mcell(4.8, data["summary"])

    if data.get("skills"):
        heading("Technical Skills")
        for sg in data["skills"]:
            cat = sg.get("category", "")
            items = sg.get("items", "")
            pdf.set_font("Helvetica", "", 9.5)
            line = f"{cat}: {items}" if cat else items
            mcell(4.8, line)

    if data.get("experience"):
        heading("Experience")
        for exp in data["experience"]:
            pdf.set_font("Helvetica", "B", 9.8)
            line = f"{exp.get('role', '')} - {exp.get('company', '')}"
            if exp.get("dates"):
                line += f" ({exp['dates']})"
            mcell(5, line)
            pdf.set_font("Helvetica", "", 9.3)
            for b in exp.get("bullets", []):
                mcell(4.6, f"  - {b}")
            pdf.ln(1)

    if data.get("projects"):
        heading("Key Projects")
        for proj in data["projects"]:
            pdf.set_font("Helvetica", "B", 9.8)
            line = proj.get("name", "")
            if proj.get("tech"):
                line += f" | {proj['tech']}"
            mcell(5, line)
            pdf.set_font("Helvetica", "", 9.3)
            for b in proj.get("bullets", []):
                mcell(4.6, f"  - {b}")
            pdf.ln(1)

    if data.get("education"):
        heading("Education")
        for edu in data["education"]:
            pdf.set_font("Helvetica", "B", 9.5)
            line = f"{edu.get('degree', '')} - {edu.get('institution', '')}"
            if edu.get("details"):
                line += f" ({edu['details']})"
            mcell(4.8, line)

    if data.get("certifications"):
        heading("Certifications")
        pdf.set_font("Helvetica", "", 9.2)
        for cert in data["certifications"]:
            mcell(4.5, f"  - {cert}")

    pdf.output(str(out_path))


def cmd_extract_master() -> dict[str, Any]:
    path = find_local_master_resume()
    if not path:
        return {"found": False, "path": None, "text": ""}
    return {"found": True, "path": str(path), "text": extract_resume_text(path)}


def cmd_generate(input_path: Path) -> dict[str, Any]:
    data = json.loads(input_path.read_text(encoding="utf-8"))
    job_id = data.get("job_id", "0")
    company = data.get("company", "Company")
    role = data.get("role", "Role")
    candidate = data.get("name", "Prashant Lodhi")

    folder_name = f"Job_{job_id}_{slugify(company)}_{slugify(role)}"
    out_dir = APPLICATIONS_DIR / folder_name
    out_dir.mkdir(parents=True, exist_ok=True)

    base = f"{slugify(candidate)}_{slugify(company)}_{slugify(role)}"
    docx_path = out_dir / f"{base}.docx"
    pdf_path = out_dir / f"{base}.pdf"
    summary_path = out_dir / "tailoring_summary.md"

    build_docx(data, docx_path)
    build_pdf(data, pdf_path)

    changes = data.get("tailoring_notes") or []
    summary_lines = [
        f"# Tailoring Summary — Job #{job_id}: {company} ({role})",
        "",
        f"- **DOCX**: `{docx_path.name}`",
        f"- **PDF**: `{pdf_path.name}`",
        "",
        "## What was tailored",
        *[f"- {c}" for c in changes],
    ]
    summary_path.write_text("\n".join(summary_lines) + "\n", encoding="utf-8")

    return {
        "folder": str(out_dir),
        "docx": str(docx_path),
        "pdf": str(pdf_path),
        "summary": str(summary_path),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build tailored resumes and read local master resume")
    sub = parser.add_subparsers(dest="cmd", required=True)
    sub.add_parser("extract-master")
    p_gen = sub.add_parser("generate")
    p_gen.add_argument("--input", type=Path, required=True)

    args = parser.parse_args()
    if args.cmd == "extract-master":
        result = cmd_extract_master()
    elif args.cmd == "generate":
        result = cmd_generate(args.input)
    else:
        raise SystemExit(f"Unknown command: {args.cmd}")

    print(json.dumps(result, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
