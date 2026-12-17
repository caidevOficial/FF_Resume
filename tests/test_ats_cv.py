from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import docx
import lxml.etree as etree
import lxml.html
import pymupdf

REPO_ROOT = Path(__file__).resolve().parent.parent
ATS_DIR = REPO_ROOT / "ats"
BUILD_SCRIPT = ATS_DIR / "build_ats_cv.py"
CV_DATA_JSON = ATS_DIR / "cv_data.json"
MAIN_JS = REPO_ROOT / "js" / "mainScript.js"

DELIVERABLES = {
    "es": {
        "pdf": ATS_DIR / "Facundo_Falcone_Data_Engineer_ES.pdf",
        "docx": ATS_DIR / "Facundo_Falcone_Data_Engineer_ES.docx",
        "html": REPO_ROOT / "es-AR" / "index.html",
        "expected_href": "../ats/Facundo_Falcone_Data_Engineer_ES.pdf",
        "expected_download": "Facundo_Falcone_Data_Engineer_ES.pdf",
        "headings": [
            "Resumen Profesional",
            "Habilidades Técnicas",
            "Experiencia Profesional",
            "Educación",
            "Certificaciones",
            "Idiomas",
        ],
    },
    "en": {
        "pdf": ATS_DIR / "Facundo_Falcone_Data_Engineer_EN.pdf",
        "docx": ATS_DIR / "Facundo_Falcone_Data_Engineer_EN.docx",
        "html": REPO_ROOT / "en-US" / "index.html",
        "expected_href": "../ats/Facundo_Falcone_Data_Engineer_EN.pdf",
        "expected_download": "Facundo_Falcone_Data_Engineer_EN.pdf",
        "headings": [
            "Professional Summary",
            "Technical Skills",
            "Professional Experience",
            "Education",
            "Certifications",
            "Languages",
        ],
    },
}

EMOJI_RE = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF\uFE0F]")

PLACEHOLDER_PATTERNS = [
    re.compile(r"\[X%?\]", re.IGNORECASE),
    re.compile(r"\[N(?:\s+[^\]]*)?\]", re.IGNORECASE),
    re.compile(r"\bTBD\b", re.IGNORECASE),
    re.compile(r"\bTODO\b", re.IGNORECASE),
    re.compile(r"\[placeholder\]", re.IGNORECASE),
]

DISCARDED_PATTERNS = [
    ("Anone.it", re.compile(r"Anone\.it", re.IGNORECASE)),
    ("IntegraGO", re.compile(r"IntegraGO", re.IGNORECASE)),
    ("Hewlett-Packard", re.compile(r"Hewlett-Packard", re.IGNORECASE)),
    ("Quilmes", re.compile(r"Quilmes", re.IGNORECASE)),
    ("UNQ", re.compile(r"\bUNQ\b", re.IGNORECASE)),
    ("Skillsoft", re.compile(r"Skillsoft", re.IGNORECASE)),
    ("CCDA", re.compile(r"\bCCDA\b", re.IGNORECASE)),
    ("Power BI", re.compile(r"Power\s+BI", re.IGNORECASE)),
    ("SoloLearn", re.compile(r"SoloLearn", re.IGNORECASE)),
    ("Eduonix", re.compile(r"Eduonix", re.IGNORECASE)),
    ("TodoCode", re.compile(r"TodoCode", re.IGNORECASE)),
    ("PoloTic", re.compile(r"PoloTic", re.IGNORECASE)),
    ("Fundación Telefónica", re.compile(r"Fundaci[oó]n\s+Telef[oó]nica", re.IGNORECASE)),
    ("JavaScript", re.compile(r"JavaScript", re.IGNORECASE)),
    ("PHP", re.compile(r"\bPHP\b", re.IGNORECASE)),
    ("C#", re.compile(r"(?:^|[\s,;/|(])C#(?=$|[\s,;/|)])", re.IGNORECASE)),
]

INVENTED_TECH_PATTERNS = [
    (name, re.compile(rf"\b{re.escape(name)}\b", re.IGNORECASE))
    for name in (
        "Airflow",
        "Spark",
        "Kafka",
        "dbt",
        "Snowflake",
        "Databricks",
        "Docker",
        "Kubernetes",
        "AWS",
        "Redshift",
    )
]

REQUIRED_LINKS = [
    "mailto:a.facundo.falcone@gmail.com",
    "https://www.linkedin.com/in/facundo-falcone/",
    "https://github.com/caidevOficial",
    "https://www.credly.com/badges/99099089-bccc-4bbb-a58a-4e7ce9943ea9/linked_in_profile",
    "https://www.udemy.com/certificate/UC-8659df6a-0562-47d0-a5f1-36336e8206fe/",
    "https://platzi.com/p/facufalcone/curso/4095-road-to-data-diploma/diploma/detalle/",
    "https://platzi.com/p/facufalcone/curso/2912-pandas-numpy/diploma/detalle/",
    "https://codigofacilito.com/certificates/41887.pdf",
    "https://platzi.com/p/facufalcone/curso/1911-course/diploma/detalle/",
]

CLAUDE_ACADEMY_URL = "https://academy.claude.com/verify/077c247b2bab490c443ecd9e8ded36ad"

REQUIRED_KEYWORD_PATTERNS = [
    ("Python", re.compile(r"\bPython\b")),
    ("BigQuery", re.compile(r"\bBigQuery\b")),
    ("GCP / Google Cloud Platform", re.compile(r"\b(?:GCP|Google Cloud Platform)\b")),
    ("SQL", re.compile(r"\bSQL\b")),
    ("ETL", re.compile(r"\bETL\b")),
    ("ELT", re.compile(r"\bELT\b")),
    ("Terraform", re.compile(r"\bTerraform\b")),
    ("Azure DevOps", re.compile(r"\bAzure DevOps\b")),
    ("CI/CD", re.compile(r"CI/CD")),
    ("YAML", re.compile(r"\bYAML\b")),
    ("Pandas", re.compile(r"\bPandas\b")),
    ("NumPy", re.compile(r"\bNumPy\b")),
    ("Apache Hive", re.compile(r"\bApache Hive\b")),
    ("Accenture", re.compile(r"\bAccenture\b")),
    ("UTN", re.compile(r"\bUTN\b")),
    ("UNICABA", re.compile(r"\bUNICABA\b")),
    ("B2", re.compile(r"\bB2\b")),
]

ROLE_HEADER_RE = re.compile(
    r"^(?:"
    r"Accenture(?:\s+Argentina)?|"
    r"Universidad\s+Tecnol[oó]gica\s+Nacional(?:\s+\(UTN\))?|"
    r"(?:Junior\s+)?Data\s+Engineer(?:\s+Analyst)?|"
    r"Analytics\s+Associate|"
    r"(?:Main|Assistant)\s+Professor(?:\s+\[[^\]]+\])?|"
    r"Profesor\s+(?:Titular|Ayudante)(?:\s+\[[^\]]+\])?"
    r")(?:\s*[—–\-|·(].*)?$",
    re.IGNORECASE,
)


def extract_pdf_text_pages(pdf_path: Path) -> list[str]:
    with pymupdf.open(str(pdf_path)) as doc:
        return [page.get_text("text") for page in doc]


def extract_pdf_uris(pdf_path: Path) -> set[str]:
    uris: set[str] = set()
    with pymupdf.open(str(pdf_path)) as doc:
        for page in doc:
            for link in page.get_links():
                if link.get("kind") == pymupdf.LINK_URI and link.get("uri"):
                    uris.add(link["uri"])
    return uris


def extract_docx_text(docx_path: Path) -> str:
    document = docx.Document(str(docx_path))
    return "\n".join(p.text for p in document.paragraphs)


def extract_docx_hyperlink_targets(docx_path: Path) -> set[str]:
    ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    with zipfile.ZipFile(docx_path, "r") as zf:
        rels_xml = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
        doc_xml = etree.fromstring(zf.read("word/document.xml"))

    rel_targets: dict[str, str] = {}
    for rel in rels_xml.findall(f"{{{ns_rel}}}Relationship"):
        rel_type = rel.get("Type", "")
        if rel.get("TargetMode") == "External" and rel_type.endswith("/hyperlink"):
            rel_id = rel.get("Id")
            target = rel.get("Target")
            if rel_id and target:
                rel_targets[rel_id] = target

    used_targets: set[str] = set()
    for hyperlink in doc_xml.findall(f".//{{{ns_w}}}hyperlink"):
        rid = hyperlink.get(f"{{{ns_r}}}id")
        if rid and rid in rel_targets:
            used_targets.add(rel_targets[rid])
    return used_targets


class TestATSCVDeliverables(unittest.TestCase):
    def test_required_files_exist_and_non_empty(self) -> None:
        required_files = [
            BUILD_SCRIPT,
            CV_DATA_JSON,
            DELIVERABLES["es"]["pdf"],
            DELIVERABLES["es"]["docx"],
            DELIVERABLES["en"]["pdf"],
            DELIVERABLES["en"]["docx"],
        ]
        for file_path in required_files:
            with self.subTest(file=str(file_path)):
                self.assertTrue(file_path.is_file(), f"Missing file: {file_path}")
                self.assertGreater(file_path.stat().st_size, 0, f"Empty file: {file_path}")

    def test_pdf_page_count_and_balance(self) -> None:
        for lang, cfg in DELIVERABLES.items():
            pdf_path = cfg["pdf"]
            all_headings = {h.casefold() for h in cfg["headings"]}
            with self.subTest(lang=lang, pdf=pdf_path.name):
                pages = extract_pdf_text_pages(pdf_path)
                self.assertGreaterEqual(len(pages), 1, "PDF must have at least 1 page")
                self.assertLessEqual(len(pages), 2, f"PDF overflow: {len(pages)} pages (max 2)")

                if len(pages) == 2:
                    page2_text = pages[1].strip()
                    page2_lines = [line.strip() for line in pages[1].splitlines() if line.strip()]
                    self.assertGreaterEqual(
                        len(page2_lines),
                        12,
                        f"{lang} page 2 has only {len(page2_lines)} non-empty lines (< 12)",
                    )
                    self.assertGreaterEqual(
                        len(page2_text),
                        300,
                        f"{lang} page 2 has only {len(page2_text)} chars (< 300)",
                    )

                    page1_lines = [line.strip() for line in pages[0].splitlines() if line.strip()]
                    self.assertTrue(page1_lines, f"{lang} page 1 has no text")
                    last_line = page1_lines[-1].rstrip(":").strip()
                    self.assertNotIn(
                        last_line.casefold(),
                        all_headings,
                        f"{lang} page 1 ends with orphan section heading: {last_line!r}",
                    )
                    self.assertIsNone(
                        ROLE_HEADER_RE.match(last_line),
                        f"{lang} page 1 ends with orphan role header: {last_line!r}",
                    )

    def test_linear_reading_order_pdf_and_docx(self) -> None:
        for lang, cfg in DELIVERABLES.items():
            texts = {
                "pdf": "\n".join(extract_pdf_text_pages(cfg["pdf"])),
                "docx": extract_docx_text(cfg["docx"]),
            }
            for fmt, text in texts.items():
                with self.subTest(lang=lang, fmt=fmt):
                    positions: list[int] = []
                    for heading in cfg["headings"]:
                        match = re.search(
                            rf"^\s*{re.escape(heading)}\s*:?\s*$",
                            text,
                            re.IGNORECASE | re.MULTILINE,
                        )
                        self.assertIsNotNone(
                            match,
                            f"[{lang}/{fmt}] Missing canonical heading line: {heading!r}",
                        )
                        assert match is not None
                        positions.append(match.start())

                    self.assertEqual(
                        positions,
                        sorted(positions),
                        f"[{lang}/{fmt}] Headings out of canonical order: {cfg['headings']}",
                    )

                    exp_start = positions[2]
                    edu_start = positions[3]
                    exp_slice = text[exp_start:edu_start]

                    acc_match = re.search(r"\bAccenture\b", exp_slice)
                    utn_match = re.search(
                        r"\b(?:UTN|Universidad\s+Tecnol[oó]gica\s+Nacional)\b",
                        exp_slice,
                    )
                    self.assertIsNotNone(acc_match, f"[{lang}/{fmt}] Accenture missing in Experience")
                    self.assertIsNotNone(utn_match, f"[{lang}/{fmt}] UTN missing in Experience")
                    assert acc_match is not None and utn_match is not None
                    self.assertLess(
                        acc_match.start(),
                        utn_match.start(),
                        f"[{lang}/{fmt}] Accenture must appear before UTN in Experience",
                    )

                    role_patterns = [
                        ("Data Engineer Analyst", re.compile(r"\bData\s+Engineer\s+Analyst\b")),
                        (
                            "Data Engineer",
                            re.compile(r"(?<!Junior\s)\bData\s+Engineer\b(?!\s+Analyst)"),
                        ),
                        ("Junior Data Engineer", re.compile(r"\bJunior\s+Data\s+Engineer\b")),
                        ("Analytics Associate", re.compile(r"\bAnalytics\s+Associate\b")),
                    ]
                    role_positions: list[int] = []
                    for role_name, pattern in role_patterns:
                        m = pattern.search(exp_slice)
                        self.assertIsNotNone(
                            m,
                            f"[{lang}/{fmt}] Missing Accenture role in Experience: {role_name!r}",
                        )
                        assert m is not None
                        role_positions.append(m.start())

                    self.assertEqual(
                        role_positions,
                        sorted(role_positions),
                        f"[{lang}/{fmt}] Accenture roles not in reverse-chronological order",
                    )

    def test_zero_disallowed_artifacts(self) -> None:
        for lang, cfg in DELIVERABLES.items():
            texts = {
                "pdf": "\n".join(extract_pdf_text_pages(cfg["pdf"])),
                "docx": extract_docx_text(cfg["docx"]),
            }
            for fmt, text in texts.items():
                with self.subTest(lang=lang, fmt=fmt):
                    self.assertGreater(len(text.strip()), 500, f"[{lang}/{fmt}] Selectable text too short")
                    self.assertIsNone(EMOJI_RE.search(text), f"[{lang}/{fmt}] Emoji/pictograph found")
                    self.assertNotIn("\ufffd", text, f"[{lang}/{fmt}] Replacement char U+FFFD found")
                    self.assertNotIn("\x00", text, f"[{lang}/{fmt}] Null byte found")

                    for pat in PLACEHOLDER_PATTERNS:
                        m = pat.search(text)
                        self.assertIsNone(
                            m,
                            f"[{lang}/{fmt}] Placeholder found: {m.group(0) if m else ''}",
                        )

                    for label, pat in DISCARDED_PATTERNS:
                        m = pat.search(text)
                        self.assertIsNone(
                            m,
                            f"[{lang}/{fmt}] Discarded item {label!r} found: {m.group(0) if m else ''}",
                        )

                    for label, pat in INVENTED_TECH_PATTERNS:
                        m = pat.search(text)
                        self.assertIsNone(
                            m,
                            f"[{lang}/{fmt}] Invented technology {label!r} found",
                        )

    def test_docx_has_no_tables_images_or_floating_shapes(self) -> None:
        ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        ns_v = "urn:schemas-microsoft-com:vml"
        for lang, cfg in DELIVERABLES.items():
            docx_path = cfg["docx"]
            with self.subTest(lang=lang, docx=docx_path.name):
                document = docx.Document(str(docx_path))
                self.assertEqual(len(document.tables), 0, f"[{lang}] DOCX must contain zero tables")
                self.assertEqual(
                    len(document.inline_shapes),
                    0,
                    f"[{lang}] DOCX must contain zero inline shapes",
                )
                with zipfile.ZipFile(docx_path, "r") as zf:
                    xml_names = [
                        name for name in zf.namelist()
                        if name.startswith("word/") and name.endswith(".xml")
                    ]
                    for name in xml_names:
                        root = etree.fromstring(zf.read(name))
                        self.assertEqual(
                            len(root.findall(f".//{{{ns_w}}}tbl")),
                            0,
                            f"[{lang}] <w:tbl> found in {name}",
                        )
                        self.assertEqual(
                            len(root.findall(f".//{{{ns_w}}}drawing")),
                            0,
                            f"[{lang}] <w:drawing> found in {name}",
                        )
                        self.assertEqual(
                            len(root.findall(f".//{{{ns_v}}}shape")),
                            0,
                            f"[{lang}] <v:shape> found in {name}",
                        )
                        self.assertEqual(
                            len(root.findall(f".//{{{ns_w}}}pict")),
                            0,
                            f"[{lang}] <w:pict> found in {name}",
                        )

    def test_clickable_hyperlinks_pdf_and_docx(self) -> None:
        for lang, cfg in DELIVERABLES.items():
            pdf_text = "\n".join(extract_pdf_text_pages(cfg["pdf"]))
            docx_text = extract_docx_text(cfg["docx"])
            links_by_fmt = {
                "pdf": (extract_pdf_uris(cfg["pdf"]), pdf_text),
                "docx": (extract_docx_hyperlink_targets(cfg["docx"]), docx_text),
            }
            for fmt, (uris, text) in links_by_fmt.items():
                with self.subTest(lang=lang, fmt=fmt):
                    for required_url in REQUIRED_LINKS:
                        self.assertIn(
                            required_url,
                            uris,
                            f"[{lang}/{fmt}] Missing clickable link: {required_url}",
                        )
                    if "Claude Academy" in text or "Anthropic" in text:
                        self.assertIn(
                            CLAUDE_ACADEMY_URL,
                            uris,
                            f"[{lang}/{fmt}] Anthropic Claude Academy mentioned without verification link",
                        )

    def test_keyword_and_content_coverage(self) -> None:
        for lang, cfg in DELIVERABLES.items():
            texts = {
                "pdf": "\n".join(extract_pdf_text_pages(cfg["pdf"])),
                "docx": extract_docx_text(cfg["docx"]),
            }
            for fmt, text in texts.items():
                with self.subTest(lang=lang, fmt=fmt):
                    for label, pattern in REQUIRED_KEYWORD_PATTERNS:
                        self.assertIsNotNone(
                            pattern.search(text),
                            f"[{lang}/{fmt}] Missing required profile keyword: {label}",
                        )

    def test_web_integration_download_links(self) -> None:
        for lang, cfg in DELIVERABLES.items():
            html_path = cfg["html"]
            with self.subTest(lang=lang, html=str(html_path)):
                raw_html = html_path.read_text(encoding="utf-8")
                self.assertNotIn("window.print", raw_html, f"{html_path.name} still references window.print")

                doc = lxml.html.fromstring(raw_html)
                self.assertEqual(
                    len(doc.xpath('//*[@id="printResumeBtn"]')),
                    0,
                    f"{html_path.name} still contains #printResumeBtn",
                )

                btns = doc.xpath('//a[@id="downloadPdfBtn"]')
                self.assertEqual(
                    len(btns),
                    1,
                    f"{html_path.name} must contain exactly one <a id='downloadPdfBtn'>",
                )
                btn = btns[0]
                classes = (btn.get("class") or "").split()
                self.assertIn("btn-secondary", classes, "#downloadPdfBtn must keep .btn-secondary class")

                href = btn.get("href")
                self.assertEqual(href, cfg["expected_href"])
                self.assertEqual(btn.get("download"), cfg["expected_download"])

                assert href is not None
                resolved_target = (html_path.parent / href).resolve()
                self.assertTrue(resolved_target.is_file(), f"Linked PDF does not exist: {resolved_target}")
                self.assertGreater(resolved_target.stat().st_size, 0, f"Linked PDF is empty: {resolved_target}")

                # Verify key interactive elements remain intact
                for expected_id in ("themeToggle", "certSearchInput", "certDialog"):
                    self.assertEqual(
                        len(doc.xpath(f'//*[@id="{expected_id}"]')),
                        1,
                        f"{html_path.name} missing preserved element #{expected_id}",
                    )

        js_text = MAIN_JS.read_text(encoding="utf-8")
        self.assertNotIn("printResumeBtn", js_text, "js/mainScript.js still references printResumeBtn")
        self.assertNotIn("window.print", js_text, "js/mainScript.js still references window.print")

    def test_reproducible_build_cli_smoke(self) -> None:
        help_res = subprocess.run(
            [sys.executable, str(BUILD_SCRIPT), "--help"],
            capture_output=True,
            text=True,
            timeout=30,
        )
        self.assertEqual(help_res.returncode, 0, f"build_ats_cv.py --help failed: {help_res.stderr}")

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            before_ats = {p.name for p in ATS_DIR.iterdir()} if ATS_DIR.is_dir() else set()
            if "--out-dir" in help_res.stdout:
                cmd = [sys.executable, str(BUILD_SCRIPT), "--out-dir", str(tmp_path)]
                check_dir = tmp_path
            else:
                cmd = [sys.executable, str(BUILD_SCRIPT)]
                check_dir = ATS_DIR

            res = subprocess.run(
                cmd,
                cwd=str(tmp_path),
                capture_output=True,
                text=True,
                timeout=90,
            )
            self.assertEqual(
                res.returncode,
                0,
                f"build_ats_cv.py failed (exit {res.returncode}):\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}",
            )

            for fname in (
                "Facundo_Falcone_Data_Engineer_ES.pdf",
                "Facundo_Falcone_Data_Engineer_ES.docx",
                "Facundo_Falcone_Data_Engineer_EN.pdf",
                "Facundo_Falcone_Data_Engineer_EN.docx",
            ):
                out_file = check_dir / fname
                self.assertTrue(out_file.is_file(), f"CLI build missing {out_file}")
                self.assertGreater(out_file.stat().st_size, 0, f"CLI build produced empty {out_file}")

            if "--out-dir" in help_res.stdout:
                after_ats = {p.name for p in ATS_DIR.iterdir()}
                self.assertEqual(before_ats, after_ats, "CLI --out-dir mutated ats/ directory")


if __name__ == "__main__":
    unittest.main()
