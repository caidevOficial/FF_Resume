#!/usr/bin/env python3
"""Build ATS-optimized bilingual (ES & EN) Data Engineer CVs in DOCX and PDF."""

from __future__ import annotations

import argparse
import html
import json
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_DATA_FILE = SCRIPT_DIR / "cv_data.json"

ACCENT_HEX = "0F4C81"
LINK_HEX = "0369A1"
TEXT_HEX = "1E293B"
MUTED_HEX = "475569"
BORDER_HEX = "CBD5E1"


def resolve_browser_executable() -> Path:
    """Resolve Chrome/Edge executable, failing fast if CHROME_PATH is set but missing."""
    env_chrome = os.environ.get("CHROME_PATH", "").strip()
    if env_chrome:
        candidate = Path(env_chrome)
        if not candidate.is_file():
            raise FileNotFoundError(f"CHROME_PATH points to a non-existent file: {env_chrome}")
        return candidate

    for name in ("chrome", "google-chrome", "chromium", "msedge"):
        found = shutil.which(name)
        if found:
            return Path(found)

    windows_candidates = [
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    ]
    for candidate in windows_candidates:
        if candidate.is_file():
            return candidate

    raise RuntimeError(
        "No supported headless browser (Chrome or Edge) found. "
        "Install Google Chrome or set CHROME_PATH."
    )


def atomic_write_bytes(data: bytes, target_path: Path) -> None:
    """Atomically write bytes into target_path via a staged file in target_path.parent."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            dir=target_path.parent,
            prefix=f".tmp_{target_path.stem}_",
            suffix=target_path.suffix,
            delete=False,
        ) as handle:
            tmp_path = Path(handle.name)
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        if tmp_path.stat().st_size == 0:
            raise RuntimeError(f"Refusing to commit empty output file: {target_path}")
        os.replace(tmp_path, target_path)
    finally:
        if tmp_path is not None and tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def set_paragraph_bottom_border(paragraph: Any, color_hex: str = BORDER_HEX, sz: str = "6") -> None:
    """Add a clean bottom border to a paragraph using OOXML."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color_hex)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def add_run(
    paragraph: Any,
    text: str,
    *,
    font_name: str = "Calibri",
    size_pt: float = 9.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor = RGBColor.from_string(TEXT_HEX),
) -> Any:
    run = paragraph.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color_rgb
    return run


def add_hyperlink(
    paragraph: Any,
    url: str,
    text: str,
    *,
    font_name: str = "Calibri",
    size_pt: float = 9.5,
    color_hex: str = LINK_HEX,
    bold: bool = False,
) -> None:
    """Append an external OOXML w:hyperlink element to a python-docx paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:cs"), font_name)
    r_pr.append(r_fonts)

    if bold:
        r_pr.append(OxmlElement("w:b"))

    color = OxmlElement("w:color")
    color.set(qn("w:val"), color_hex)
    r_pr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(round(size_pt * 2))))
    r_pr.append(sz)

    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), str(int(round(size_pt * 2))))
    r_pr.append(sz_cs)

    new_run.append(r_pr)
    text_elem = OxmlElement("w:t")
    text_elem.text = text
    new_run.append(text_elem)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_section_heading_docx(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.keep_with_next = True
    add_run(
        p,
        title,
        size_pt=10.5,
        bold=True,
        color_rgb=RGBColor.from_string(ACCENT_HEX),
    )
    set_paragraph_bottom_border(p, color_hex=ACCENT_HEX, sz="6")


def build_docx(cv: dict[str, Any], target_path: Path) -> None:
    """Generate a single-column linear ATS-friendly .docx file."""
    doc = Document()

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = RGBColor.from_string(TEXT_HEX)

    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.52)
        section.bottom_margin = Inches(0.52)
        section.left_margin = Inches(0.58)
        section.right_margin = Inches(0.58)

    header = cv["header"]
    headings = cv["headings"]

    # Header Block (plain paragraphs, never in header/footer or table)
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(1.5)
    p_name.paragraph_format.keep_with_next = True
    add_run(
        p_name,
        header["name"],
        size_pt=18.0,
        bold=True,
        color_rgb=RGBColor.from_string(ACCENT_HEX),
    )

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(1.5)
    p_title.paragraph_format.keep_with_next = True
    add_run(p_title, f"{header['title']} — {header['subtitle']}", size_pt=9.5, bold=True)

    p_contact = doc.add_paragraph()
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(4)
    add_run(p_contact, f"{header['location']} | ", size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))
    add_hyperlink(p_contact, f"mailto:{header['email']}", header["email"], size_pt=9.0)
    add_run(p_contact, " | ", size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))
    add_hyperlink(p_contact, header["linkedin_url"], header["linkedin_display"], size_pt=9.0)
    add_run(p_contact, " | ", size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))
    add_hyperlink(p_contact, header["github_url"], header["github_display"], size_pt=9.0)

    # 1. Summary
    add_section_heading_docx(doc, headings["summary"])
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(0)
    p_sum.paragraph_format.space_after = Pt(3)
    p_sum.paragraph_format.line_spacing = 1.12
    add_run(p_sum, cv["summary"], size_pt=9.5)

    # 2. Technical Skills
    add_section_heading_docx(doc, headings["skills"])
    for skill in cv["skills"]:
        p_skill = doc.add_paragraph()
        p_skill.paragraph_format.space_before = Pt(0)
        p_skill.paragraph_format.space_after = Pt(2)
        p_skill.paragraph_format.line_spacing = 1.12
        add_run(p_skill, f"{skill['category']}: ", size_pt=9.5, bold=True)
        add_run(p_skill, skill["items"], size_pt=9.5)

    # 3. Professional Experience
    add_section_heading_docx(doc, headings["experience"])
    for comp_idx, company in enumerate(cv["experience"]):
        p_comp = doc.add_paragraph()
        p_comp.paragraph_format.space_before = Pt(4 if comp_idx > 0 else 1)
        p_comp.paragraph_format.space_after = Pt(2)
        p_comp.paragraph_format.keep_with_next = True
        add_run(
            p_comp,
            f"{company['company']} — {company['tenure']}",
            size_pt=10.0,
            bold=True,
            color_rgb=RGBColor.from_string(ACCENT_HEX),
        )

        for role in company["roles"]:
            p_role = doc.add_paragraph()
            p_role.paragraph_format.space_before = Pt(3)
            p_role.paragraph_format.space_after = Pt(1)
            p_role.paragraph_format.keep_with_next = True
            add_run(p_role, f"{role['title']} | {role['period']}", size_pt=9.5, bold=True)

            if role.get("team"):
                p_team = doc.add_paragraph()
                p_team.paragraph_format.space_before = Pt(0)
                p_team.paragraph_format.space_after = Pt(1.5)
                p_team.paragraph_format.keep_with_next = True
                add_run(
                    p_team,
                    role["team"],
                    size_pt=9.0,
                    italic=True,
                    color_rgb=RGBColor.from_string(MUTED_HEX),
                )

            for b_idx, bullet in enumerate(role["bullets"]):
                p_bul = doc.add_paragraph(style="List Bullet")
                p_bul.paragraph_format.space_before = Pt(0)
                p_bul.paragraph_format.space_after = Pt(1.5 if b_idx < len(role["bullets"]) - 1 else 2.5)
                p_bul.paragraph_format.line_spacing = 1.10
                add_run(p_bul, bullet, size_pt=9.25)

    # 4. Education
    add_section_heading_docx(doc, headings["education"])
    for edu in cv["education"]:
        p_edu_top = doc.add_paragraph()
        p_edu_top.paragraph_format.space_before = Pt(2)
        p_edu_top.paragraph_format.space_after = Pt(1)
        p_edu_top.paragraph_format.keep_with_next = True
        add_run(p_edu_top, f"{edu['degree']} — {edu['institution']}", size_pt=9.5, bold=True)
        add_run(
            p_edu_top,
            f" | {edu['period']}",
            size_pt=9.0,
            color_rgb=RGBColor.from_string(MUTED_HEX),
        )

        p_edu_focus = doc.add_paragraph()
        p_edu_focus.paragraph_format.space_before = Pt(0)
        p_edu_focus.paragraph_format.space_after = Pt(2.5)
        p_edu_focus.paragraph_format.line_spacing = 1.10
        add_run(p_edu_focus, edu["focus"], size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))

    # 5. Certifications
    add_section_heading_docx(doc, headings["certifications"])
    for cert in cv["certifications"]:
        p_cert = doc.add_paragraph()
        p_cert.paragraph_format.space_before = Pt(1)
        p_cert.paragraph_format.space_after = Pt(2)
        p_cert.paragraph_format.line_spacing = 1.10
        add_run(p_cert, cert["name"], size_pt=9.25, bold=True)
        meta_parts = [cert["issuer"], cert["date"]]
        if cert.get("credential_id"):
            meta_parts.append(cert["credential_id"])
        add_run(
            p_cert,
            f" — {' · '.join(meta_parts)}",
            size_pt=9.0,
            color_rgb=RGBColor.from_string(MUTED_HEX),
        )
        links = cert.get("links") or []
        if links:
            add_run(p_cert, " (", size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))
            for idx, link in enumerate(links):
                if idx > 0:
                    add_run(p_cert, " | ", size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))
                add_hyperlink(p_cert, link["url"], link["label"], size_pt=9.0)
            add_run(p_cert, ")", size_pt=9.0, color_rgb=RGBColor.from_string(MUTED_HEX))

    # 6. Languages
    add_section_heading_docx(doc, headings["languages"])
    p_lang = doc.add_paragraph()
    p_lang.paragraph_format.space_before = Pt(1)
    p_lang.paragraph_format.space_after = Pt(0)
    add_run(p_lang, cv["languages"], size_pt=9.5)

    # Atomic save via staged temp file in target directory
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            dir=target_path.parent,
            prefix=f".tmp_{target_path.stem}_",
            suffix=".docx",
            delete=False,
        ) as handle:
            tmp_path = Path(handle.name)
        doc.save(str(tmp_path))
        if tmp_path.stat().st_size == 0:
            raise RuntimeError(f"Generated empty DOCX file: {target_path}")
        os.replace(tmp_path, target_path)
    finally:
        if tmp_path is not None and tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def render_html(cv: dict[str, Any]) -> str:
    """Render clean, linear single-column semantic HTML5 + print CSS."""
    e = html.escape
    header = cv["header"]
    headings = cv["headings"]

    skills_html = "\n".join(
        f'<p class="skill-line"><strong>{e(item["category"])}:</strong> {e(item["items"])}</p>'
        for item in cv["skills"]
    )

    exp_blocks: list[str] = []
    for company in cv["experience"]:
        roles_html: list[str] = []
        for role in company["roles"]:
            bullets_html = "\n".join(f"<li>{e(b)}</li>" for b in role["bullets"])
            team_html = f'<p class="role-team">{e(role["team"])}</p>' if role.get("team") else ""
            roles_html.append(
                f"""
                <article class="role-entry">
                    <div class="role-header">
                        <h4 class="role-title">{e(role["title"])} | {e(role["period"])}</h4>
                    </div>
                    {team_html}
                    <ul class="role-bullets">
                        {bullets_html}
                    </ul>
                </article>
                """.strip()
            )
        exp_blocks.append(
            f"""
            <div class="company-block">
                <h3 class="company-banner">{e(company["company"])} — {e(company["tenure"])}</h3>
                {"".join(roles_html)}
            </div>
            """.strip()
        )

    edu_html = "\n".join(
        f"""
        <article class="edu-entry">
            <p class="edu-header"><strong>{e(edu["degree"])}</strong> — {e(edu["institution"])} <span class="muted">| {e(edu["period"])}</span></p>
            <p class="edu-focus">{e(edu["focus"])}</p>
        </article>
        """.strip()
        for edu in cv["education"]
    )

    cert_lines: list[str] = []
    for cert in cv["certifications"]:
        meta_parts = [cert["issuer"], cert["date"]]
        if cert.get("credential_id"):
            meta_parts.append(cert["credential_id"])
        meta_str = e(" · ".join(meta_parts))
        links = cert.get("links") or []
        if links:
            anchors = " | ".join(
                f'<a href="{e(lnk["url"], quote=True)}">{e(lnk["label"])}</a>'
                for lnk in links
            )
            links_html = f" ({anchors})"
        else:
            links_html = ""
        cert_lines.append(
            f'<p class="cert-entry"><strong>{e(cert["name"])}</strong> — <span class="muted">{meta_str}</span>{links_html}</p>'
        )

    return f"""<!DOCTYPE html>
<html lang="{e(cv["html_lang"])}">
<head>
<meta charset="UTF-8">
<title>{e(header["name"])} - {e(header["title"])}</title>
<style>
  @page {{
    size: letter;
    margin: 0.52in 0.58in;
  }}
  * {{
    box-sizing: border-box;
  }}
  body {{
    font-family: 'Calibri', 'Arial', 'Helvetica', sans-serif;
    font-size: 9.5pt;
    line-height: 1.34;
    color: #{TEXT_HEX};
    margin: 0;
    padding: 0;
  }}
  header {{
    margin-bottom: 8pt;
  }}
  h1 {{
    font-size: 18pt;
    line-height: 1.15;
    color: #{ACCENT_HEX};
    margin: 0 0 2pt 0;
    font-weight: 700;
  }}
  .subtitle {{
    font-size: 9.5pt;
    font-weight: 700;
    color: #{TEXT_HEX};
    margin: 0 0 2.5pt 0;
  }}
  .contact-line {{
    font-size: 9pt;
    color: #{MUTED_HEX};
    margin: 0;
  }}
  a {{
    color: #{LINK_HEX};
    text-decoration: underline;
  }}
  section {{
    margin-top: 8.5pt;
  }}
  h2 {{
    font-size: 10.5pt;
    line-height: 1.2;
    font-weight: 700;
    color: #{ACCENT_HEX};
    border-bottom: 1pt solid #{ACCENT_HEX};
    padding-bottom: 2pt;
    margin: 0 0 4.5pt 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  p {{
    margin: 0 0 3pt 0;
  }}
  .skill-line {{
    margin: 0 0 2.5pt 0;
  }}
  .company-block {{
    margin-bottom: 5pt;
  }}
  .company-banner {{
    font-size: 10pt;
    font-weight: 700;
    color: #{ACCENT_HEX};
    margin: 5pt 0 2.5pt 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  .role-entry {{
    margin-bottom: 4.5pt;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .role-header {{
    display: block;
    margin: 2pt 0 1pt 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  .role-title {{
    font-size: 9.5pt;
    font-weight: 700;
    color: #{TEXT_HEX};
    margin: 0;
  }}
  .role-team {{
    font-size: 9pt;
    font-style: italic;
    color: #{MUTED_HEX};
    margin: 0 0 2pt 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  .role-bullets {{
    margin: 0 0 2pt 14pt;
    padding: 0;
  }}
  .role-bullets li {{
    margin: 0 0 1.8pt 0;
    font-size: 9.2pt;
    line-height: 1.3;
  }}
  .edu-entry {{
    margin-bottom: 3.5pt;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .edu-header {{
    margin: 0 0 1pt 0;
  }}
  .edu-focus {{
    font-size: 9pt;
    color: #{MUTED_HEX};
    margin: 0;
  }}
  .cert-entry {{
    font-size: 9.1pt;
    margin: 0 0 2.5pt 0;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .muted {{
    color: #{MUTED_HEX};
  }}
</style>
</head>
<body>
  <header>
    <h1>{e(header["name"])}</h1>
    <p class="subtitle">{e(header["title"])} — {e(header["subtitle"])}</p>
    <p class="contact-line">{e(header["location"])} | <a href="mailto:{e(header["email"], quote=True)}">{e(header["email"])}</a> | <a href="{e(header["linkedin_url"], quote=True)}">{e(header["linkedin_display"])}</a> | <a href="{e(header["github_url"], quote=True)}">{e(header["github_display"])}</a></p>
  </header>

  <main>
    <section>
      <h2>{e(headings["summary"])}</h2>
      <p>{e(cv["summary"])}</p>
    </section>

    <section>
      <h2>{e(headings["skills"])}</h2>
      {skills_html}
    </section>

    <section>
      <h2>{e(headings["experience"])}</h2>
      {"".join(exp_blocks)}
    </section>

    <section>
      <h2>{e(headings["education"])}</h2>
      {edu_html}
    </section>

    <section>
      <h2>{e(headings["certifications"])}</h2>
      {"".join(cert_lines)}
    </section>

    <section>
      <h2>{e(headings["languages"])}</h2>
      <p>{e(cv["languages"])}</p>
    </section>
  </main>
</body>
</html>
"""


def build_pdf(cv: dict[str, Any], target_path: Path, browser_exe: Path) -> None:
    """Render HTML5 CV to a selectable, link-preserving PDF using headless Chrome/Edge."""
    html_content = render_html(cv)

    with tempfile.TemporaryDirectory(prefix="ats_cv_pdf_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        profile_dir = tmp_dir / "chrome_profile"
        profile_dir.mkdir(parents=True, exist_ok=True)
        html_path = tmp_dir / f"{cv['output_basename']}.html"
        temp_pdf = tmp_dir / f"{cv['output_basename']}.pdf"

        html_path.write_text(html_content, encoding="utf-8")

        cmd = [
            str(browser_exe),
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            "--no-pdf-header-footer",
            f"--user-data-dir={profile_dir}",
            f"--print-to-pdf={temp_pdf}",
            html_path.as_uri(),
        ]
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=60,
            check=False,
        )
        if result.returncode != 0:
            raise RuntimeError(
                f"Browser PDF export failed (exit={result.returncode}): {result.stderr.strip()}"
            )
        if not temp_pdf.is_file() or temp_pdf.stat().st_size == 0:
            raise RuntimeError(f"Browser produced missing or empty PDF: {temp_pdf}")

        pdf_bytes = temp_pdf.read_bytes()

    atomic_write_bytes(pdf_bytes, target_path)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build ATS-optimized Data Engineer CVs (DOCX & PDF) in ES and EN."
    )
    parser.add_argument(
        "--lang",
        choices=("es", "en", "all"),
        default="all",
        help="Language version to generate (default: all).",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=SCRIPT_DIR,
        help="Output directory for generated DOCX and PDF files (default: script directory).",
    )
    parser.add_argument(
        "--data",
        type=Path,
        default=DEFAULT_DATA_FILE,
        help="Path to structured CV JSON data (default: ats/cv_data.json).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    data_path = args.data.resolve()
    out_dir = args.out_dir.resolve()

    if not data_path.is_file():
        raise FileNotFoundError(f"CV data JSON not found: {data_path}")

    payload = json.loads(data_path.read_text(encoding="utf-8"))
    browser_exe = resolve_browser_executable()

    langs = ("es", "en") if args.lang == "all" else (args.lang,)
    for lang in langs:
        cv = payload[lang]
        basename = cv["output_basename"]
        docx_path = out_dir / f"{basename}.docx"
        pdf_path = out_dir / f"{basename}.pdf"

        build_docx(cv, docx_path)
        build_pdf(cv, pdf_path, browser_exe)
        print(f"[{lang.upper()}] Generated {docx_path.name} and {pdf_path.name}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
