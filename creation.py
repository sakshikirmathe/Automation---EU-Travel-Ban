#!/usr/bin/env python3
"""
SanctionsMap scraper (Desktop/Sanction Scrapper):

- Creates folder structure on Desktop:
    Sanction Scrapper/
        xml_files/
        xml_chunks/
        pdf/
        pdf_text_chunks/
        sanctions_output.xlsx

- Downloads XML with original file name into xml_files/
- Splits <sanctionEntity> into xml_chunks/entity1.xml, entity2.xml, ...

- Downloads PDF with original file name into pdf/
- Extracts text and splits into pdf_text_chunks/ as:
    PROGRAMME_entity1.txt, PROGRAMME_entity2.txt, ...

- Builds sanctions_output.xlsx with 28 columns, one row per entity,
  only WEB_LINK and SOURCE filled.
"""

import re
import os
import sys
import requests
import xml.etree.ElementTree as ET
import pandas as pd
import pdfplumber
from pathlib import Path
from playwright.sync_api import sync_playwright

# ---------------- CONFIG ----------------
SANCTIONS_URL = "https://www.sanctionsmap.eu/#/main/travel/ban"

# Main folder on Desktop (fixed, no timestamp)
desktop = Path.home() / "Desktop"
parent_dir = desktop / "Sanction Scrapper"
parent_dir.mkdir(parents=True, exist_ok=True)

# Sub-folders
xml_folder = parent_dir / "xml_files"
xml_chunks_folder = parent_dir / "xml_chunks"
pdf_folder = parent_dir / "pdf"
pdf_text_chunks_folder = parent_dir / "pdf_text_chunks"

for d in (xml_folder, xml_chunks_folder, pdf_folder, pdf_text_chunks_folder):
    d.mkdir(parents=True, exist_ok=True)

# Excel output path (no timestamp, fixed name)
xlsx_path = parent_dir / "sanctions_output.xlsx"

# 28-column template
CSV_COLUMNS = [
    "FULL_NAME", "CATEGORY", "F_NAME", "M_NAME", "L_NAME", "GENDER", "DOB",
    "ADD_CITY", "ADD_COUNTRY", "STATE", "NATIONALITIES", "ADDRESS",
    "IDENTITY NUMBER", "IDENTITY TYPE", "REF_DATE", "DETAILS", "WEB_LINK",
    "VIOLATION_ID", "SOURCE", "ALIAS", "ASSOCIATES", "MAIN ACTIVITY",
    "CITIZENSHIP INFORMATION", "STATUS", "REM1", "REM2", "REM3", "REMARKS"
]

DEFAULT_WEB_LINK = "https://www.sanctionsmap.eu/#/main/travel/ban"
DEFAULT_SOURCE = "EU TRAVEL BAN"


# --------- Helper: download a URL and keep original filename ----------
def download_url_to_file(url, dest_folder, session=None, timeout=60):
    """
    Download url into dest_folder, using the original filename from:
    - Content-Disposition header, if present
    - otherwise last part of the URL path

    Returns Path to the saved file.
    """
    dest_folder = Path(dest_folder)
    dest_folder.mkdir(parents=True, exist_ok=True)

    if session is None:
        session = requests.Session()
    resp = session.get(url, timeout=timeout, allow_redirects=True)
    resp.raise_for_status()

    # Try Content-Disposition header
    cd = resp.headers.get("Content-Disposition", "")
    filename = None
    if "filename" in cd.lower():
        # handle filename="xxx" and filename*=UTF-8''xxx
        m = re.search(r"filename\*?=(?:UTF-8''|\"?)([^\";]+)\"?", cd, flags=re.IGNORECASE)
        if m:
            filename = m.group(1).strip().strip('"')

    # Fallback: use last part of URL path
    if not filename:
        filename = url.split("/")[-1].split("?")[0] or "downloaded_file"

    # Clean up filename just in case
    filename = filename.replace("\\", "_").replace("/", "_")

    dest_path = dest_folder / filename
    with open(dest_path, "wb") as f:
        f.write(resp.content)

    return dest_path


# --------- Find & download XML from site using Playwright ----------
def find_and_download_xml(page):
    print("➡️ Navigating to SanctionsMap to find XML link...")
    page.goto(SANCTIONS_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(7000)  # let SPA render

    possible_xpaths = [
        "//ul[@class='filter-list']//li//a//a",
        "//a[contains(@href, 'export') and contains(@href, '.xml')]",
        "//a[contains(@href, '/travelbans/file/') and contains(@href, '.xml')]",
        "//a[contains(@href, '/export') and contains(@href, '.xml')]",
    ]

    href = None

    # Try several XPaths
    for xp in possible_xpaths:
        try:
            locator = page.locator(xp).first
            if locator:
                h = locator.get_attribute("href")
                if h:
                    href = h
                    break
        except Exception:
            continue

    # Fallback: scan all <a> tags
    if not href:
        all_links = page.locator("//a")
        count = all_links.count()
        for i in range(count):
            try:
                a = all_links.nth(i)
                a_href = a.get_attribute("href") or ""
                if ".xml" in a_href.lower():
                    href = a_href
                    break
            except Exception:
                continue

    if not href:
        raise RuntimeError("Could not find XML link on the page.")

    if href.startswith("/"):
        href = "https://www.sanctionsmap.eu" + href

    print(f"📄 Found XML URL: {href}")
    print("⬇️ Downloading XML with original filename...")
    xml_file_path = download_url_to_file(href, xml_folder)
    print(f"✅ XML saved to: {xml_file_path}")
    return xml_file_path


# --------- Split XML into entity1.xml, entity2.xml, ... ----------
def split_xml_entities(input_xml_path, output_folder):
    print("🔎 Parsing XML and splitting sanctionEntity tags...")
    tree = ET.parse(input_xml_path)
    root = tree.getroot()

    namespace = ""
    if root.tag.startswith("{"):
        namespace = root.tag.split("}")[0] + "}"

    entities = root.findall(f".//{namespace}sanctionEntity")
    total = len(entities)
    print(f"Found {total} <sanctionEntity> elements")

    # Clear old chunks
    for old in Path(output_folder).glob("*.xml"):
        try:
            old.unlink()
        except Exception:
            pass

    seq = 1
    for ent in entities:
        filename = f"entity{seq}.xml"
        out_path = Path(output_folder) / filename

        wrapper = ET.Element("root")
        ent_tree = ET.fromstring(ET.tostring(ent, encoding="utf-8"))
        wrapper.append(ent_tree)

        ET.ElementTree(wrapper).write(out_path, encoding="utf-8", xml_declaration=True)
        seq += 1

    return total


# --------- Create Excel (sanctions_output.xlsx) ----------
def create_xlsx_with_entity_rows(entity_count, xlsx_file_path):
    print(f"📊 Creating Excel with {entity_count} rows (1 per entity)...")

    if entity_count <= 0:
        df = pd.DataFrame(columns=CSV_COLUMNS)
    else:
        rows = [dict.fromkeys(CSV_COLUMNS, "") for _ in range(entity_count)]
        df = pd.DataFrame(rows, columns=CSV_COLUMNS)

    # Fill WEB_LINK and SOURCE defaults
    if "WEB_LINK" in df.columns:
        df["WEB_LINK"] = DEFAULT_WEB_LINK
    if "SOURCE" in df.columns:
        df["SOURCE"] = DEFAULT_SOURCE

    df = df[CSV_COLUMNS]
    df.to_excel(xlsx_file_path, index=False)
    print(f"✅ Excel saved to: {xlsx_file_path}")


# --------- Find & download PDF ----------
def find_and_download_pdf(page):
    print("➡️ Navigating to SanctionsMap to find PDF link...")
    page.goto(SANCTIONS_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(7000)

    possible_pdf_xpaths = [
        "//a[contains(text(),'PDF') and contains(@href, '/travelbans/file/')]",
        "//a[contains(@href, '.pdf') and contains(@href, 'travelbans')]",
        "//a[contains(@href, '.pdf')]",
    ]

    href = None
    for xp in possible_pdf_xpaths:
        try:
            locator = page.locator(xp).first
            if locator:
                h = locator.get_attribute("href")
                if h:
                    href = h
                    break
        except Exception:
            continue

    if not href:
        all_links = page.locator("//a")
        count = all_links.count()
        for i in range(count):
            try:
                a_href = all_links.nth(i).get_attribute("href") or ""
                if ".pdf" in a_href.lower():
                    href = a_href
                    break
            except Exception:
                continue

    if not href:
        raise RuntimeError("Could not find PDF link on the page.")

    if href.startswith("/"):
        href = "https://www.sanctionsmap.eu" + href

    print(f"📄 Found PDF URL: {href}")
    print("⬇️ Downloading PDF with original filename...")
    pdf_file_path = download_url_to_file(href, pdf_folder)
    print(f"✅ PDF saved to: {pdf_file_path}")
    return pdf_file_path


# --------- Extract text from PDF ----------
def extract_text_from_pdf(pdf_file_path):
    print("📥 Extracting text from PDF...")
    full_text = ""
    with pdfplumber.open(pdf_file_path) as pdf:
        for p in pdf.pages:
            text = p.extract_text()
            if text:
                full_text += text + "\n"
    return full_text


# --------- Split PDF text into (programme, text) chunks ----------
def split_entities_from_text(text):
    """
    Splits text into entity chunks based on "Entity <number>".
    For each chunk, tries to detect 'Programme: <CODE>'.

    Returns a list:
        [ {"programme": "AFG", "text": "...chunk..."}, ... ]
    """
    print("✂️ Splitting PDF text into entity chunks...")
    pattern = r"(?=Entity\s+\d+\b)"
    parts = re.split(pattern, text)
    entities = []

    for chunk in parts:
        chunk = chunk.strip()
        if not chunk:
            continue
        if not chunk.lower().startswith("entity"):
            # skip intro text before first entity
            continue

        # Detect programme code
        prog_m = re.search(r"Programme\s*[:\-]\s*([A-Za-z0-9]+)", chunk, flags=re.IGNORECASE)
        programme = prog_m.group(1).upper() if prog_m else "GEN"

        entities.append({
            "programme": programme,
            "text": chunk
        })

    print(f"🧩 Extracted {len(entities)} entity text chunks from PDF.")
    return entities


# --------- Save PDF text chunks as PROGRAMME_entityN.txt ----------
def save_text_entities(entities_list, output_folder):
    print("💾 Saving entity text chunks to files...")
    outdir = Path(output_folder)
    outdir.mkdir(parents=True, exist_ok=True)

    # Clear old txt files
    for old in outdir.glob("*.txt"):
        try:
            old.unlink()
        except Exception:
            pass

    for idx, ent in enumerate(entities_list, start=1):
        programme = ent["programme"] or "GEN"
        # sanitize programme for filename
        safe_prog = re.sub(r"[^A-Za-z0-9]+", "_", programme).strip("_") or "GEN"
        fname = f"{safe_prog}_entity{idx}.txt"
        fpath = outdir / fname
        with open(fpath, "w", encoding="utf-8") as f:
            f.write(ent["text"])
        print(f" - Saved {fpath}")


# ---------------- Main Flow ----------------
def run_all():
    try:
        with sync_playwright() as pw:
            print("▶ Launching browser (Playwright)...")
            browser = pw.chromium.launch(headless=False, slow_mo=120)
            context = browser.new_context()
            page = context.new_page()

            # Download XML
            xml_file = None
            try:
                xml_file = find_and_download_xml(page)
            except Exception as e:
                print("⚠️ Warning: XML download failed:", str(e))

            # Download PDF
            pdf_file = None
            try:
                pdf_file = find_and_download_pdf(page)
            except Exception as e:
                print("⚠️ Warning: PDF download failed:", str(e))

            try:
                browser.close()
            except Exception:
                pass

        # If XML downloaded, split into entity*.xml and count
        entity_count = 0
        if xml_file and Path(xml_file).exists():
            try:
                entity_count = split_xml_entities(xml_file, xml_chunks_folder)
            except Exception as e:
                print("❌ Error while splitting XML entities:", str(e))
                entity_count = 0
        else:
            print("⚠️ No XML file to split.")

        # Create Excel based on entity count
        create_xlsx_with_entity_rows(entity_count, xlsx_path)

        # If PDF downloaded, extract text and split into programme_entityN.txt
        if pdf_file and Path(pdf_file).exists():
            try:
                pdf_text = extract_text_from_pdf(pdf_file)
                entities = split_entities_from_text(pdf_text)
                save_text_entities(entities, pdf_text_chunks_folder)
            except Exception as e:
                print("❌ Error processing PDF:", str(e))
        else:
            print("⚠️ No PDF file to process.")

        print("\n🎉 All done.")
        print(f"Main folder: {parent_dir}")
        print(f"- XML file: {xml_file if xml_file else 'none'}")
        print(f"- XML chunks folder: {xml_chunks_folder}")
        print(f"- Excel: {xlsx_path}")
        print(f"- PDF: {pdf_file if pdf_file else 'none'}")
        print(f"- PDF text chunks: {pdf_text_chunks_folder}")

    except Exception as e:
        print("Fatal error:", str(e))
        sys.exit(1)


if __name__ == "__main__":
    run_all()
