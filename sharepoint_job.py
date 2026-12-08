# from flask import Flask, jsonify, request
# from concurrent.futures import ThreadPoolExecutor
# import uuid, time

# app = Flask(__name__)
# executor = ThreadPoolExecutor(max_workers=1)
# runs = {}

# def _run_and_store(run_id: str):
#     try:
#         runs[run_id]["status"] = "running"

#         # IMPORTANT: call your batch logic
#         main()

#         runs[run_id]["status"] = "completed"
#         runs[run_id]["finished"] = time.time()

#     except Exception as e:
#         runs[run_id]["status"] = "failed"
#         runs[run_id]["error"] = str(e)
#         runs[run_id]["finished"] = time.time()

# @app.get("/health")
# def health():
#     return jsonify(ok=True), 200,

# @app.post("/run")
# def run():
#     run_id = str(uuid.uuid4())
#     runs[run_id] = {"status": "queued", "started": time.time()}
#     executor.submit(_run_and_store, run_id)
#     return jsonify(run_id=run_id, status="queued"), 202

import os
import logging
import hashlib
import uuid
import time
import requests
import msal
from urllib.parse import quote, urlparse
import html as html_lib
import zipfile
from lxml import etree
from pypdf import PdfReader
import socket
import sys
import re
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import base64
from PIL import Image
import numpy as np
import subprocess
from io import BytesIO
import tempfile
import shutil
from typing import List, Dict, Any
from dotenv import load_dotenv
from office365.sharepoint.client_context import ClientContext
from office365.sharepoint.listitems.caml.query import CamlQuery
from pathlib import Path
from collections import defaultdict
from xml.sax.saxutils import escape as xml_escape
from bs4 import BeautifulSoup, NavigableString, Tag
from docxtpl import RichText

BASE_DIR = Path(__file__).resolve().parent

TEMPLATE_PATH = (
    BASE_DIR
    / "Dachcheck-Inhaltsverzeichnis.docx"
)

UNO_SCRIPT_PATH = (
    BASE_DIR
    / "scripts"
    / "update_toc_uno.py"
)

CHAPTER_MAPPING = {
    "Dachprobenanalyse":
        "paragraphs_dachprobenanalyse",

    "Begutachtungsziel":
        "paragraphs_begutachtungsziel",

    "Dachproben & Sichtbegutachtung":
        "paragraphs_dachproben_sichtbegutachtung",

    "Dachflächen Aufmaß":
        "paragraphs_dachflaechen_aufmass",

    "Dachsichtbegutachtung":
        "paragraphs_dachsichtbegutachtung",

    "Gesamtbewertung":
        "paragraphs_gesamtbewertung",

    "Dachaufbau & Analyse":
        "paragraphs_dachaufbau_analyse",

    "U-Wert Berechnung":
        "paragraphs_u_wert_berechnung",

    "Effizienz Beurteilung":
        "paragraphs_effizienz_beurteilung",

    "Energiebilanz & Empfehlungen":
        "paragraphs_energiebilanz_empfehlungen",

    "Statikprüfung":
        "paragraphs_statikpruefung",

    "Wärmedämmung & Druckfestigkeit":
        "paragraphs_waermedaemmung_druckfestigkeit",

    "Gebäudegeometrie":
        "paragraphs_gebaeudegeometrie",

    "Brandschutz":
        "paragraphs_brandschutz",

    "Gesamtbewertung Dachsubstanz":
        "paragraphs_gesamtbewertung_ds_pv",

    "Handlungsempfehlungen":
        "paragraphs_handlungsempfehlungen",
    "Tragfähigkeit Dachkonstruktion":
        "paragraphs_dachkonstruktion_ueberpruefung",
    "Untersuchung Druckfestigkeit":
        "paragraphs_untersuchung_waermedaemmung",
    "Schwachstellen Dämmung":
        "paragraphs_feststellung_schwachstellen",
    "Belastbarkeit PV-Anlage":
        "paragraphs_empfehlungen_belastbarkeit",
    "Bestandspläne":
        "paragraphs_bestandsplaene",
    "Gesamtübersicht Dachflächen":
        "paragraphs_gesamtuebersicht",
    "Lastannahmen PV-Anlage":
        "paragraphs_lastannahmen",
    "Verstärkungsmaßnahmen":
        "paragraphs_verstaerkungsmassnahmen",
}

TABLE_CHAPTER_MAPPING = {
    "Dachprobenanalyse": "table_rows_dachprobenanalyse",
    "Dachsichtbegutachtung": "table_rows_dachsichtbegutachtung",
}

LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()
logging.basicConfig(
    level=getattr(logging, LOG_LEVEL, logging.INFO),
    format="%(asctime)s | %(levelname)s | %(message)s",
)
logger = logging.getLogger(__name__)

def enable_update_fields_on_open(docx_path: str) -> None:
    temporary_docx = docx_path + ".fields.tmp"

    namespaces = {
        "w": (
            "http://schemas.openxmlformats.org/"
            "wordprocessingml/2006/main"
        )
    }

    with zipfile.ZipFile(docx_path, "r") as source_archive:
        settings_xml = source_archive.read("word/settings.xml")
        root = etree.fromstring(settings_xml)

        update_fields = root.find(
            "w:updateFields",
            namespaces,
        )

        if update_fields is None:
            update_fields = etree.SubElement(
                root,
                (
                    "{http://schemas.openxmlformats.org/"
                    "wordprocessingml/2006/main}"
                    "updateFields"
                ),
            )

        update_fields.set(
            (
                "{http://schemas.openxmlformats.org/"
                "wordprocessingml/2006/main}"
                "val"
            ),
            "true",
        )

        updated_settings = etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

        with zipfile.ZipFile(
            temporary_docx,
            "w",
            compression=zipfile.ZIP_DEFLATED,
        ) as target_archive:
            for item in source_archive.infolist():
                content = source_archive.read(item.filename)

                if item.filename == "word/settings.xml":
                    content = updated_settings

                target_archive.writestr(item, content)

    os.replace(temporary_docx, docx_path)

def html_to_word_richtext(html: str) -> RichText:
    """
    Wandelt unterstütztes SharePoint-Rich-Text-HTML in
    echtes docxtpl-RichText um.

    Unterstützt:
    - Fett
    - Kursiv
    - Unterstrichen
    - Durchgestrichen
    - Absätze und Zeilenumbrüche
    - einfache Aufzählungen

    Tabellen und eingebettete Bilder werden bewusst abgelehnt.
    """

    rt = RichText()
    soup = BeautifulSoup(html or "", "html.parser")

    unsupported = soup.find(["table", "img"])

    if unsupported:
        raise ValueError(
            "Nicht unterstütztes Element in der SharePoint-Spalte "
            f"'Data': <{unsupported.name}>. "
            "Rich Text darf aktuell Textformatierung, Absätze und "
            "Aufzählungen enthalten, aber keine Tabellen oder Bilder."
        )

    def walk(node, *, bold=False, italic=False, underline=False,
             strike=False, prefix=""):

        if isinstance(node, NavigableString):
            text = str(node)

            if text:
                rt.add(
                    prefix + text,
                    bold=bold,
                    italic=italic,
                    underline=underline,
                    strike=strike,
                )

            return

        if not isinstance(node, Tag):
            return

        tag = node.name.lower()

        next_bold = bold or tag in {"b", "strong"}
        next_italic = italic or tag in {"i", "em"}
        next_underline = underline or tag == "u"
        next_strike = strike or tag in {"s", "strike", "del"}

        if tag == "br":
            rt.add("\n")
            return

        if tag == "li":
            rt.add("• ")

        for child in node.children:
            walk(
                child,
                bold=next_bold,
                italic=next_italic,
                underline=next_underline,
                strike=next_strike,
            )

        if tag in {"p", "div", "li"}:
            rt.add("\n")

    for child in soup.contents:
        walk(child)

    return rt

def find_free_local_port() -> int:
    with socket.socket(
        socket.AF_INET,
        socket.SOCK_STREAM,
    ) as sock:
        sock.bind(("127.0.0.1", 0))
        return sock.getsockname()[1]

def log_document_runtime_environment() -> None:
    """
    Protokolliert die für die DOCX-/TOC-Verarbeitung relevante
    Serverumgebung, jedoch keine geheimen Application Settings.
    """

    import platform

    print("=== Dokument-Runtime-Diagnose ===")
    print(f"Python: {sys.version}")
    print(f"Python executable: {sys.executable}")
    print(f"Platform: {platform.platform()}")
    print(f"Machine: {platform.machine()}")
    print(f"Working directory: {os.getcwd()}")
    print(f"Script directory: {BASE_DIR}")
    print(f"Temp directory: {tempfile.gettempdir()}")
    print(f"Template vorhanden: {TEMPLATE_PATH.is_file()}")
    print(f"Template-Pfad: {TEMPLATE_PATH}")

    candidates = [
        shutil.which("libreoffice"),
        shutil.which("soffice"),
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ]

    for candidate in candidates:
        if not candidate:
            continue

        print(
            f"LibreOffice-Kandidat: {candidate}; "
            f"vorhanden={os.path.isfile(candidate)}"
        )

    try:
        soffice_path = find_libreoffice_executable()

        print(
            f"LibreOffice gefunden: {soffice_path}"
        )

        version_result = subprocess.run(
            [soffice_path, "--version"],
            capture_output=True,
            text=True,
            timeout=30,
            check=False,
        )

        print(
            f"LibreOffice Exitcode: "
            f"{version_result.returncode}"
        )
        print(
            f"LibreOffice Version: "
            f"{version_result.stdout.strip()}"
        )

        if version_result.stderr:
            print(
                f"LibreOffice STDERR: "
                f"{version_result.stderr.strip()}"
            )

    except Exception as exc:
        print(
            f"LibreOffice nicht verwendbar: "
            f"{type(exc).__name__}: {exc}"
        )

    try:
        import lxml

        print(
            f"lxml importiert: "
            f"{lxml.__version__}"
        )
    except Exception as exc:
        print(
            f"lxml nicht importierbar: "
            f"{type(exc).__name__}: {exc}"
        )

    try:
        import pypdf

        print(
            f"pypdf importiert: "
            f"{pypdf.__version__}"
        )
    except Exception as exc:
        print(
            f"pypdf nicht importierbar: "
            f"{type(exc).__name__}: {exc}"
        )

    print("=== Ende Dokument-Runtime-Diagnose ===")

def render_docx_to_pdf_with_libreoffice(
    docx_path: str,
    output_directory: str,
    timeout_seconds: int = 180,
) -> str:
    """
    Rendert ein DOCX über LibreOffice als PDF.

    Das ursprüngliche DOCX wird nicht geöffnet und gespeichert,
    sondern ausschließlich gelesen und als PDF ausgegeben.
    """

    docx_path = os.path.abspath(docx_path)
    output_directory = os.path.abspath(output_directory)

    if not os.path.isfile(docx_path):
        raise FileNotFoundError(
            f"DOCX-Datei nicht gefunden: {docx_path}"
        )

    os.makedirs(
        output_directory,
        exist_ok=True,
    )

    soffice_path = find_libreoffice_executable()

    profile_directory = tempfile.mkdtemp(
        prefix="libreoffice_render_profile_"
    )

    profile_url = (
        Path(profile_directory)
        .resolve()
        .as_uri()
    )

    command = [
        soffice_path,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        "--norestore",
        f"-env:UserInstallation={profile_url}",
        "--convert-to",
        "pdf",
        "--outdir",
        output_directory,
        docx_path,
    ]

    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
            check=False,
        )

        expected_pdf_path = os.path.join(
            output_directory,
            Path(docx_path).stem + ".pdf",
        )

        if result.returncode != 0:
            raise RuntimeError(
                "LibreOffice-PDF-Rendering fehlgeschlagen.\n"
                f"Exitcode: {result.returncode}\n"
                f"STDOUT:\n{result.stdout}\n"
                f"STDERR:\n{result.stderr}"
            )

        if not os.path.isfile(expected_pdf_path):
            raise FileNotFoundError(
                "LibreOffice meldete keinen Fehler, "
                "aber die PDF-Datei wurde nicht gefunden: "
                f"{expected_pdf_path}\n"
                f"STDOUT:\n{result.stdout}\n"
                f"STDERR:\n{result.stderr}"
            )

        if os.path.getsize(expected_pdf_path) == 0:
            raise RuntimeError(
                f"Die erzeugte PDF-Datei ist leer: "
                f"{expected_pdf_path}"
            )

        return expected_pdf_path

    finally:
        shutil.rmtree(
            profile_directory,
            ignore_errors=True,
        )

def normalize_match_text(value: str) -> str:
    if not value:
        return ""

    value = value.replace("\u00ad", "")
    value = value.replace("\u00a0", " ")
    value = value.replace("–", "-")
    value = value.replace("—", "-")

    value = re.sub(
        r"\s+",
        " ",
        value,
    )

    return value.strip().casefold()

def normalize_compact_match_text(value: str) -> str:
    """
    Erstellt eine besonders tolerante Vergleichsform.

    Entfernt unter anderem:
    - Leerzeichen
    - Zeilenumbrüche
    - Trennstriche
    - Satzzeichen
    - Soft-Hyphens

    Beispiele:

    "W ÄRMEDÄMMUNG"
        -> "wärmedämmung"

    "PV-\nANLAGE"
        -> "pvanlage"

    "PV-Anlage"
        -> "pvanlage"
    """

    if not value:
        return ""

    value = value.replace("\u00ad", "")
    value = value.replace("\u00a0", " ")
    value = value.casefold()

    # Nur Buchstaben und Ziffern behalten.
    value = "".join(
        character
        for character in value
        if character.isalnum()
    )

    return value

def extract_pageref_entries(
    docx_path: str,
) -> list[dict]:
    """
    Liest sämtliche PAGEREF-Felder des vorhandenen
    Inhaltsverzeichnisses aus.

    Verwendet den sichtbaren TOC-Eintrag statt des Ziel-Bookmarks.
    Dadurch funktionieren auch fehlende oder falsch platzierte
    _Toc-Bookmarks.

    Rückgabe:
        [
            {
                "bookmark": "_Toc123456",
                "title": "Einleitung",
                "display_text": "1 Einleitung"
            },
            ...
        ]
    """

    docx_path = os.path.abspath(docx_path)

    if not os.path.isfile(docx_path):
        raise FileNotFoundError(
            f"DOCX-Datei nicht gefunden: {docx_path}"
        )

    namespaces = {
        "w": (
            "http://schemas.openxmlformats.org/"
            "wordprocessingml/2006/main"
        )
    }

    w_namespace = namespaces["w"]

    with zipfile.ZipFile(
        docx_path,
        "r",
    ) as archive:
        document_xml = archive.read(
            "word/document.xml"
        )

    parser = etree.XMLParser(
        remove_blank_text=False,
        resolve_entities=False,
    )

    root = etree.fromstring(
        document_xml,
        parser=parser,
    )

    entries = []
    seen_bookmarks = set()

    instruction_elements = root.xpath(
        "//w:instrText["
        "contains("
        "translate(., 'pageref', 'PAGEREF'), "
        "'PAGEREF'"
        ")"
        "]",
        namespaces=namespaces,
    )

    for instruction_element in instruction_elements:
        instruction = instruction_element.text or ""

        match = re.search(
            r"\bPAGEREF\s+([^\s\\]+)",
            instruction,
            flags=re.IGNORECASE,
        )

        if not match:
            continue

        bookmark_name = match.group(1)

        if bookmark_name in seen_bookmarks:
            continue

        seen_bookmarks.add(bookmark_name)

        # TOC-Einträge mit \h liegen normalerweise in einem
        # Hyperlink. Falls nicht, verwenden wir den Absatz.
        hyperlink_ancestors = instruction_element.xpath(
            "ancestor::w:hyperlink[1]",
            namespaces=namespaces,
        )

        if hyperlink_ancestors:
            entry_container = hyperlink_ancestors[0]
        else:
            paragraph_ancestors = instruction_element.xpath(
                "ancestor::w:p[1]",
                namespaces=namespaces,
            )

            if not paragraph_ancestors:
                raise RuntimeError(
                    "PAGEREF-Feld liegt weder in einem Hyperlink "
                    "noch in einem Absatz: "
                    f"{bookmark_name}"
                )

            entry_container = paragraph_ancestors[0]

        # Alle sichtbaren Texte vor dem PAGEREF-Feld ergeben:
        # Kapitelnummer + Überschrift.
        text_parts = []

        for element in entry_container.iter():
            if element is instruction_element:
                break

            if (
                etree.QName(element).namespace == w_namespace
                and etree.QName(element).localname == "t"
                and element.text
            ):
                text_parts.append(element.text)

        display_text = "".join(text_parts).strip()

        # Führende Word-Kapitelnummer entfernen:
        #
        # 1 Einleitung             -> Einleitung
        # 2.3 Gesamtbewertung     -> Gesamtbewertung
        # 5.1 Untersuchung ...    -> Untersuchung ...
        title = re.sub(
            r"^\s*\d+(?:\.\d+)*"
            r"(?:[.)])?"
            r"\s*",
            "",
            display_text,
        ).strip()

        if not title:
            raise RuntimeError(
                "Aus dem TOC-Eintrag konnte keine Überschrift "
                f"ermittelt werden: {bookmark_name}; "
                f"Anzeigetext={display_text!r}"
            )

        entries.append(
            {
                "bookmark": bookmark_name,
                "title": title,
                "display_text": display_text,
            }
        )

    if not entries:
        raise RuntimeError(
            "Im DOCX wurden keine PAGEREF-Einträge gefunden."
        )

    return entries

def find_pageref_pages_in_pdf(
    pdf_path: str,
    pageref_entries: list[dict],
    first_content_page: int = 3,
) -> dict[str, int]:
    """
    Ermittelt die PDF-Seite jedes sichtbaren TOC-Eintrags.

    Suchstufen:

    1. Normalisierter Textvergleich
    2. Kompakter Vergleich ohne Leerzeichen, Trennstriche
       und Satzzeichen

    Die TOC-Einträge werden in ihrer natürlichen Reihenfolge
    verarbeitet. Eine folgende Überschrift darf nur auf derselben
    oder einer späteren Seite liegen.
    """

    pdf_path = os.path.abspath(pdf_path)

    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(
            f"PDF-Datei nicht gefunden: {pdf_path}"
        )

    reader = PdfReader(pdf_path)

    page_texts = []

    for page_number, page in enumerate(
        reader.pages,
        start=1,
    ):
        original_text = page.extract_text() or ""

        page_texts.append(
            {
                "page_number": page_number,
                "original_text": original_text,
                "normalized_text": normalize_match_text(
                    original_text
                ),
                "compact_text": normalize_compact_match_text(
                    original_text
                ),
            }
        )

    result = {}
    unresolved_entries = []

    # Die erste Überschrift darf frühestens auf der ersten
    # eigentlichen Inhaltsseite liegen.
    minimum_page = first_content_page

    for entry in pageref_entries:
        bookmark_name = entry["bookmark"]
        title = entry["title"]

        normalized_title = normalize_match_text(title)
        compact_title = normalize_compact_match_text(title)

        selected_page = None
        selected_method = None

        # -----------------------------------------------------
        # Suchstufe 1:
        # Normalisierter, aber weiterhin lesbarer Volltext
        # -----------------------------------------------------
        for page_data in page_texts:
            page_number = page_data["page_number"]

            if page_number < minimum_page:
                continue

            if (
                normalized_title
                and normalized_title
                in page_data["normalized_text"]
            ):
                selected_page = page_number
                selected_method = "normalisiert"
                break

        # -----------------------------------------------------
        # Suchstufe 2:
        # Kompakte Suche ohne Leerzeichen und Bindestriche
        #
        # Beispiele:
        # W ÄRMEDÄMMUNG -> wärmedämmung
        # PV-\nANLAGE   -> pvanlage
        # -----------------------------------------------------
        if selected_page is None:
            for page_data in page_texts:
                page_number = page_data["page_number"]

                if page_number < minimum_page:
                    continue

                if (
                    compact_title
                    and compact_title
                    in page_data["compact_text"]
                ):
                    selected_page = page_number
                    selected_method = "kompakt"
                    break

        if selected_page is None:
            unresolved_entries.append(entry)

            print(
                f"TOC-Seite nicht gefunden: "
                f"{entry['display_text']}"
            )

            continue

        result[bookmark_name] = selected_page

        # Die nächste Überschrift darf auf derselben Seite stehen,
        # aber nicht auf einer davorliegenden Seite.
        minimum_page = selected_page

        print(
            f"TOC-Seite ermittelt: "
            f"{entry['display_text']} "
            f"-> {selected_page} "
            f"[{selected_method}]"
        )

    if unresolved_entries:
        formatted_missing = "\n".join(
            (
                f"- {entry['bookmark']}: "
                f"{entry['display_text']!r}"
            )
            for entry in unresolved_entries
        )

        raise RuntimeError(
            "Nicht alle TOC-Einträge wurden im PDF gefunden:\n"
            f"{formatted_missing}"
        )

    return result

def patch_pageref_results(
    docx_path: str,
    bookmark_page_numbers: dict[str, int],
) -> None:
    """
    Aktualisiert ausschließlich die sichtbaren Ergebnisse der
    vorhandenen PAGEREF-Felder im Word-Inhaltsverzeichnis.

    Die Funktion unterstützt:
    - PAGEREF-Felder innerhalb von w:hyperlink
    - verschachtelte Word-Felder
    - das äußere TOC-Feld
    - mehrere PAGEREF-Felder im Dokument

    Alle anderen DOCX-Bestandteile bleiben unverändert.
    """

    docx_path = os.path.abspath(docx_path)

    if not os.path.isfile(docx_path):
        raise FileNotFoundError(
            f"DOCX-Datei nicht gefunden: {docx_path}"
        )

    namespaces = {
        "w": (
            "http://schemas.openxmlformats.org/"
            "wordprocessingml/2006/main"
        )
    }

    w_namespace = namespaces["w"]

    temporary_docx = docx_path + ".toc-update.tmp"

    updated_fields = 0
    found_pageref_fields = 0
    unresolved_bookmarks = []
    fields_without_result = []

    with zipfile.ZipFile(
        docx_path,
        "r",
    ) as source_archive:

        document_xml = source_archive.read(
            "word/document.xml"
        )

        xml_parser = etree.XMLParser(
            remove_blank_text=False,
            resolve_entities=False,
        )

        root = etree.fromstring(
            document_xml,
            parser=xml_parser,
        )

        paragraphs = root.xpath(
            "//w:p[.//w:instrText[contains("
            "translate(., 'pageref', 'PAGEREF'), "
            "'PAGEREF'"
            ")]]",
            namespaces=namespaces,
        )

        for paragraph in paragraphs:
            # Stack für verschachtelte Word-Felder.
            field_stack = []

            # iter() durchläuft auch Runs innerhalb von w:hyperlink.
            for element in paragraph.iter():
                local_name = etree.QName(element).localname
                namespace = etree.QName(element).namespace

                if namespace != w_namespace:
                    continue

                if local_name == "fldChar":
                    field_type = element.get(
                        f"{{{w_namespace}}}fldCharType"
                    )

                    if field_type == "begin":
                        field_stack.append(
                            {
                                "instruction_parts": [],
                                "result_text_elements": [],
                                "phase": "instruction",
                            }
                        )

                    elif field_type == "separate":
                        if field_stack:
                            field_stack[-1]["phase"] = "result"

                    elif field_type == "end":
                        if not field_stack:
                            continue

                        completed_field = field_stack.pop()

                        instruction = "".join(
                            completed_field["instruction_parts"]
                        ).strip()

                        match = re.search(
                            r"\bPAGEREF\s+([^\s\\]+)",
                            instruction,
                            flags=re.IGNORECASE,
                        )

                        if not match:
                            continue

                        found_pageref_fields += 1

                        bookmark_name = match.group(1)

                        if bookmark_name not in bookmark_page_numbers:
                            unresolved_bookmarks.append(
                                bookmark_name
                            )
                            continue

                        result_text_elements = completed_field[
                            "result_text_elements"
                        ]

                        if not result_text_elements:
                            fields_without_result.append(
                                bookmark_name
                            )
                            continue

                        page_number = str(
                            bookmark_page_numbers[bookmark_name]
                        )

                        # Nur das erste sichtbare Ergebnis erhält
                        # die neue Seitenzahl.
                        result_text_elements[0].text = page_number

                        # Eventuell vorhandene weitere Textfragmente
                        # desselben Feldergebnisses leeren.
                        for text_element in result_text_elements[1:]:
                            text_element.text = ""

                        updated_fields += 1

                elif local_name == "instrText":
                    if (
                        field_stack
                        and field_stack[-1]["phase"]
                        == "instruction"
                    ):
                        field_stack[-1][
                            "instruction_parts"
                        ].append(
                            element.text or ""
                        )

                elif local_name == "t":
                    if (
                        field_stack
                        and field_stack[-1]["phase"]
                        == "result"
                    ):
                        field_stack[-1][
                            "result_text_elements"
                        ].append(element)

        print(
            f"PAGEREF-Felder im DOCX gefunden: "
            f"{found_pageref_fields}"
        )

        print(
            f"PAGEREF-Felder aktualisiert: "
            f"{updated_fields}"
        )

        if unresolved_bookmarks:
            unresolved_string = ", ".join(
                sorted(set(unresolved_bookmarks))
            )

            raise RuntimeError(
                "Für folgende PAGEREF-Bookmarks wurde keine "
                f"Seite ermittelt: {unresolved_string}"
            )

        if fields_without_result:
            missing_result_string = ", ".join(
                sorted(set(fields_without_result))
            )

            raise RuntimeError(
                "Folgende PAGEREF-Felder besitzen kein sichtbares "
                f"Ergebnis: {missing_result_string}"
            )

        if found_pageref_fields == 0:
            raise RuntimeError(
                "Im DOCX wurden keine PAGEREF-Felder gefunden."
            )

        if updated_fields != found_pageref_fields:
            raise RuntimeError(
                "Nicht alle PAGEREF-Felder konnten aktualisiert werden. "
                f"Gefunden: {found_pageref_fields}, "
                f"aktualisiert: {updated_fields}."
            )

        updated_document_xml = etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

        try:
            with zipfile.ZipFile(
                temporary_docx,
                "w",
                compression=zipfile.ZIP_DEFLATED,
            ) as target_archive:

                for source_item in source_archive.infolist():
                    item_data = source_archive.read(
                        source_item.filename
                    )

                    if (
                        source_item.filename
                        == "word/document.xml"
                    ):
                        item_data = updated_document_xml

                    target_archive.writestr(
                        source_item,
                        item_data,
                    )

        except Exception:
            if os.path.exists(temporary_docx):
                os.remove(temporary_docx)
            raise

    os.replace(
        temporary_docx,
        docx_path,
    )

    print(
        f"{updated_fields} TOC-Seitenzahlen "
        "erfolgreich in das DOCX geschrieben."
    )


def acquire_graph_access_token(
    tenant_id: str,
    client_id: str,
    thumbprint: str,
    cert_path: Path,
) -> str:
    """Holt ein app-only Microsoft-Graph-Token per Zertifikat."""
    private_key = cert_path.read_text(encoding="utf-8")
    app = msal.ConfidentialClientApplication(
        client_id=client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential={
            "private_key": private_key,
            "thumbprint": thumbprint.replace(" ", ""),
        },
    )
    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )
    token = result.get("access_token")
    if not token:
        raise RuntimeError(
            "Microsoft-Graph-Authentifizierung fehlgeschlagen: "
            f"{result.get('error_description') or result}"
        )
    return token


def graph_request_json(method: str, url: str, token: str):
    response = requests.request(
        method,
        url,
        headers={"Authorization": f"Bearer {token}"},
        timeout=120,
    )
    if not response.ok:
        raise RuntimeError(
            f"Microsoft Graph {method} {url} fehlgeschlagen: "
            f"HTTP {response.status_code}: {response.text[:1000]}"
        )
    return response.json()


def resolve_graph_site_and_drive(
    site_url: str,
    drive_name: str,
    token: str,
) -> tuple[str, str]:
    parsed = urlparse(site_url)
    site_path = parsed.path.rstrip("/")
    site = graph_request_json(
        "GET",
        "https://graph.microsoft.com/v1.0/sites/"
        f"{parsed.netloc}:{quote(site_path, safe='/')}?%24select=id",
        token,
    )
    site_id = site["id"]
    drives = graph_request_json(
        "GET",
        f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"
        "?%24select=id,name,webUrl",
        token,
    )["value"]
    matches = [d for d in drives if d.get("name") == drive_name]
    if len(matches) != 1:
        available = [d.get("name") for d in drives]
        raise RuntimeError(
            f"Graph-Laufwerk {drive_name!r} nicht eindeutig gefunden. "
            f"Verfügbar: {available}"
        )
    return site_id, matches[0]["id"]


def download_sharepoint_docx_as_pdf_via_graph(
    drive_id: str,
    drive_relative_path: str,
    token: str,
    output_pdf_path: str,
) -> str:
    encoded_path = quote(drive_relative_path.strip("/"), safe="/")
    url = (
        f"https://graph.microsoft.com/v1.0/drives/{drive_id}/root:/{encoded_path}"
        ":/content?format=pdf"
    )
    response = None
    for attempt in range(1, 6):
        response = requests.get(
            url,
            headers={"Authorization": f"Bearer {token}"},
            timeout=300,
            allow_redirects=True,
        )
        if response.ok:
            break
        if response.status_code not in {404, 409, 423, 429, 500, 502, 503, 504}:
            break
        wait_seconds = min(2 ** attempt, 20)
        logger.warning(
            "Graph-Rendering noch nicht verfügbar (HTTP %s), Versuch %d/5 in %ss.",
            response.status_code,
            attempt,
            wait_seconds,
        )
        time.sleep(wait_seconds)
    if response is None or not response.ok:
        status = response.status_code if response is not None else "unbekannt"
        details = response.text[:1000] if response is not None else "keine Antwort"
        raise RuntimeError(
            "Graph-DOCX-zu-PDF-Konvertierung fehlgeschlagen: "
            f"HTTP {status}: {details}"
        )
    content_type = response.headers.get("Content-Type", "").lower()
    if "pdf" not in content_type and not response.content.startswith(b"%PDF"):
        raise RuntimeError(
            f"Graph lieferte keine PDF-Datei, Content-Type={content_type!r}."
        )
    Path(output_pdf_path).write_bytes(response.content)
    return output_pdf_path


def clear_automatic_field_update_flags(docx_path: str) -> None:
    """Verhindert, dass Word Online korrekte gecachte PAGEREF-Werte überschreibt."""
    temp_path = docx_path + ".fieldflags.tmp"
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": w_ns}
    with zipfile.ZipFile(docx_path, "r") as source:
        with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                content = source.read(item.filename)
                if item.filename == "word/settings.xml":
                    root = etree.fromstring(content)
                    for node in root.xpath("//w:updateFields", namespaces=ns):
                        node.getparent().remove(node)
                    content = etree.tostring(
                        root, xml_declaration=True, encoding="UTF-8", standalone=True
                    )
                elif item.filename == "word/document.xml":
                    root = etree.fromstring(content)
                    for node in root.xpath("//w:fldChar[@w:dirty]", namespaces=ns):
                        node.attrib.pop(f"{{{w_ns}}}dirty", None)
                    content = etree.tostring(
                        root, xml_declaration=True, encoding="UTF-8", standalone=True
                    )
                target.writestr(item, content)
    os.replace(temp_path, docx_path)


def update_toc_page_numbers_from_pdf(
    docx_path: str,
    pdf_path: str,
    first_content_page: int = 3,
) -> str:
    """Ermittelt Seiten im gerenderten PDF und schreibt PAGEREF-Ergebnisse ins DOCX."""
    pageref_entries = extract_pageref_entries(docx_path)
    if not pageref_entries:
        raise RuntimeError("Keine PAGEREF-Felder im Inhaltsverzeichnis gefunden.")
    bookmark_pages = find_pageref_pages_in_pdf(
        pdf_path=pdf_path,
        pageref_entries=pageref_entries,
        first_content_page=first_content_page,
    )
    if len(bookmark_pages) != len(pageref_entries):
        missing = [
            entry["bookmark"] for entry in pageref_entries
            if entry["bookmark"] not in bookmark_pages
        ]
        raise RuntimeError(
            "Nicht für alle TOC-Einträge wurde eine Seite ermittelt. "
            f"Fehlend: {missing}"
        )
    patch_pageref_results(
        docx_path=docx_path,
        bookmark_page_numbers=bookmark_pages,
    )
    clear_automatic_field_update_flags(docx_path)
    logger.info("%d TOC-Seitenzahlen aus Graph-PDF übernommen.", len(bookmark_pages))
    return docx_path


def update_toc_page_numbers_without_roundtrip(
    docx_path: str,
    first_content_page: int = 3,
) -> str:
    """
    Aktualisiert ausschließlich die sichtbaren Seitenzahlen des
    vorhandenen Word-Inhaltsverzeichnisses.

    Ablauf:
    1. Sichtbare TOC-Einträge und PAGEREF-Felder lesen.
    2. DOCX mit LibreOffice nur als temporäre PDF rendern.
    3. Seiten der Überschriften im PDF ermitteln.
    4. Nur die PAGEREF-Ergebnisse im DOCX aktualisieren.

    LibreOffice speichert das DOCX zu keinem Zeitpunkt.
    """

    docx_path = os.path.abspath(docx_path)

    if not os.path.isfile(docx_path):
        raise FileNotFoundError(
            f"DOCX-Datei nicht gefunden: {docx_path}"
        )

    work_directory = tempfile.mkdtemp(
        prefix="toc_page_calculation_"
    )

    try:
        print(
            "Ermittle TOC-Einträge aus dem DOCX."
        )

        pageref_entries = extract_pageref_entries(
            docx_path
        )

        print(
            f"{len(pageref_entries)} TOC-Einträge gefunden."
        )

        for entry in pageref_entries:
            print(
                f"  {entry['bookmark']}: "
                f"{entry['display_text']}"
            )

        print(
            "Rendere temporäre PDF-Datei zur "
            "Seitenermittlung."
        )

        pdf_path = render_docx_to_pdf_with_libreoffice(
            docx_path=docx_path,
            output_directory=work_directory,
        )

        bookmark_pages = find_pageref_pages_in_pdf(
            pdf_path=pdf_path,
            pageref_entries=pageref_entries,
            first_content_page=first_content_page,
        )

        print(
            f"Für {len(bookmark_pages)} TOC-Einträge "
            "wurden Seiten ermittelt."
        )

        if len(bookmark_pages) != len(pageref_entries):
            raise RuntimeError(
                "Die Anzahl der ermittelten Seiten stimmt nicht "
                "mit der Anzahl der TOC-Einträge überein. "
                f"TOC-Einträge: {len(pageref_entries)}, "
                f"Seiten: {len(bookmark_pages)}."
            )

        patch_pageref_results(
            docx_path=docx_path,
            bookmark_page_numbers=bookmark_pages,
        )

        print(
            f"TOC-Seitenzahlen erfolgreich aktualisiert: "
            f"{docx_path}"
        )

        return docx_path

    finally:
        shutil.rmtree(
            work_directory,
            ignore_errors=True,
        )

def find_libreoffice_executable() -> str:
    configured_path = os.getenv("LIBREOFFICE_PATH")

    candidates = [
        configured_path,
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
    ]

    for candidate in candidates:
        if not candidate:
            continue

        candidate_path = Path(candidate)

        if candidate_path.is_file():
            return str(candidate_path.resolve())

    raise FileNotFoundError(
        "LibreOffice wurde nicht gefunden. "
        "Installiere LibreOffice oder setze LIBREOFFICE_PATH."
    )

def find_uno_python() -> str:
    configured_path = os.getenv("UNO_PYTHON_PATH")

    candidates = [
        configured_path,
        r"C:\Program Files\LibreOffice\program\python.exe",
        r"C:\Program Files (x86)\LibreOffice\program\python.exe",
        "/usr/bin/python3",
        sys.executable,
    ]

    for candidate in candidates:
        if not candidate:
            continue

        candidate_path = Path(candidate)

        if not candidate_path.is_file():
            continue

        test_result = subprocess.run(
            [
                str(candidate_path),
                "-c",
                "import uno; print('UNO_OK')",
            ],
            capture_output=True,
            text=True,
            timeout=20,
            check=False,
        )

        if (
            test_result.returncode == 0
            and "UNO_OK" in test_result.stdout
        ):
            return str(candidate_path.resolve())

    raise RuntimeError(
        "Kein Python-Interpreter mit LibreOffice-UNO-Unterstützung "
        "gefunden. Setze UNO_PYTHON_PATH auf einen Interpreter, "
        "bei dem 'import uno' funktioniert."
    )

def update_toc_with_libreoffice(
    docx_path: str,
    timeout_seconds: int = 120,
) -> str:
    """
    Öffnet das DOCX headless in LibreOffice, aktualisiert
    alle Dokumentindizes und speichert es wieder.

    Pro Aufruf wird ein eigenes LibreOffice-Benutzerprofil
    verwendet, damit parallele oder hängende lokale Sitzungen
    den Job nicht blockieren.
    """

    docx_path = os.path.abspath(docx_path)

    if not os.path.isfile(docx_path):
        raise FileNotFoundError(
            f"DOCX-Datei nicht gefunden: {docx_path}"
        )

    if not UNO_SCRIPT_PATH.is_file():
        raise FileNotFoundError(
            f"UNO-Skript nicht gefunden: {UNO_SCRIPT_PATH}"
        )

    soffice_path = find_libreoffice_executable()
    uno_python_path = find_uno_python()
    port = find_free_local_port()

    profile_directory = tempfile.mkdtemp(
        prefix="libreoffice_profile_"
    )

    profile_url = (
        Path(profile_directory)
        .resolve()
        .as_uri()
    )

    libreoffice_command = [
        soffice_path,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nofirststartwizard",
        "--norestore",
        f"-env:UserInstallation={profile_url}",
        (
            f"--accept=socket,host=127.0.0.1,port={port};"
            "urp;StarOffice.ServiceManager"
        ),
    ]

    office_process = None

    try:
        print(
            f"Starte LibreOffice für TOC-Aktualisierung "
            f"auf Port {port}."
        )

        office_process = subprocess.Popen(
            libreoffice_command,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )

        uno_command = [
            uno_python_path,
            str(UNO_SCRIPT_PATH),
            docx_path,
            str(port),
        ]

        result = subprocess.run(
            uno_command,
            capture_output=True,
            text=True,
            timeout=timeout_seconds,
            check=False,
        )

        if result.stdout:
            print(result.stdout.strip())

        if result.returncode != 0:
            raise RuntimeError(
                "LibreOffice-UNO-Aktualisierung fehlgeschlagen.\n"
                f"Exitcode: {result.returncode}\n"
                f"STDOUT:\n{result.stdout}\n"
                f"STDERR:\n{result.stderr}"
            )

        if not os.path.isfile(docx_path):
            raise FileNotFoundError(
                "Nach der LibreOffice-Verarbeitung fehlt die Datei: "
                f"{docx_path}"
            )

        print(
            f"Inhaltsverzeichnis wurde aktualisiert: "
            f"{docx_path}"
        )

        return docx_path

    finally:
        if office_process is not None:
            office_process.terminate()

            try:
                office_process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                office_process.kill()
                office_process.wait(timeout=5)

        shutil.rmtree(
            profile_directory,
            ignore_errors=True,
        )

def upload_file_to_sharepoint_folder(
    ctx,
    local_file_path: str,
    folder_server_relative_url: str,
    target_file_name: str | None = None,
    status_list_title: str = None,
    status_item_id: int = None,
    status_field_internal_name: str = "field_1",
    status_value: str = "Gutachten erstellt",
):
    if not os.path.isfile(local_file_path):
        raise FileNotFoundError(f"File not found: {local_file_path}")

    file_name = target_file_name or os.path.basename(local_file_path)

    with open(local_file_path, "rb") as f:
        file_content = f.read()

    target_folder = ctx.web.get_folder_by_server_relative_url(folder_server_relative_url)
    uploaded_file = target_folder.upload_file(file_name, file_content).execute_query()

    if uploaded_file and status_list_title and status_item_id is not None:
        sp_list = ctx.web.lists.get_by_title(status_list_title)
        sp_item = sp_list.items.get_by_id(status_item_id)
        sp_item.set_property(status_field_internal_name, status_value)
        sp_item.update()
        ctx.execute_query()

    return uploaded_file

def extract_from_sharepoint(gutachten_texte_filtered_items, texts) -> Dict[str, List]:
    result = {
    "paragraphs_begutachtungsziel": [],
    "paragraphs_bestandsplaene": [],
    "paragraphs_gesamtuebersicht": [],
    "paragraphs_lastannahmen": [],
    "paragraphs_verstaerkungsmassnahmen": [],
    "paragraphs_dachproben_sichtbegutachtung": [],
    "paragraphs_dachflaechen_aufmass": [],
    "paragraphs_dachprobenanalyse": [],
    "paragraphs_dachsichtbegutachtung": [],
    "paragraphs_gesamtbewertung": [],
    "paragraphs_dachaufbau_analyse": [],
    "paragraphs_u_wert_berechnung": [],
    "paragraphs_effizienz_beurteilung": [],
    "paragraphs_energiebilanz_empfehlungen": [],
    "paragraphs_statikpruefung": [],
    "paragraphs_dachkonstruktion_ueberpruefung": [],
    "paragraphs_waermedaemmung_druckfestigkeit": [],
    "paragraphs_untersuchung_waermedaemmung": [],
    "paragraphs_feststellung_schwachstellen": [],
    "paragraphs_empfehlungen_belastbarkeit": [],
    "paragraphs_gebaeudegeometrie": [],
    "paragraphs_brandschutz": [],
    "paragraphs_gesamtbewertung_ds_pv": [],
    "paragraphs_handlungsempfehlungen": [],
    "table_rows_dachprobenanalyse": [],
    "table_rows_dachsichtbegutachtung": [],
    }
    
    def item_sort_key(item):
        props = item.properties
        try:
            index_value = int(str(props.get("field_1") or "").strip())
        except (TypeError, ValueError):
            index_value = 10**9
        return (
            str(props.get("field_5") or "").casefold(),
            index_value,
            int(props.get("ID") or 0),
        )

    # Innerhalb jedes Kapitels numerisch nach der SharePoint-Spalte Index.
    for item in sorted(gutachten_texte_filtered_items, key=item_sort_key):
        props       = item.properties
        level       = props.get("field_2", "")
        data        = props.get("field_4", "")
        data_type   = props.get("field_3", "text").lower()
        chapter = props.get("field_5", "")

        #print(f"Level: {level}, Data: {data}, Type: {data_type}, Chapter: {chapter}")

        # Build a safe, type-specific data structure.
        if data_type == "image":
            para_dict = {"level": 0, "type": "image", "src": data}

        elif data_type == "table":
            table_target = TABLE_CHAPTER_MAPPING.get(chapter)
            if not table_target:
                raise ValueError(
                    f"Kein Tabellen-Mapping für Kapitel {chapter!r} vorhanden."
                )

            table_rows = extract_table_rows_from_data_field(data)
            result[table_target].extend(table_rows)

            logger.debug(
                "Tabelle Dach=%r Kapitel=%r Zeilen=%d",
                props.get("Dach_ID"), chapter, len(table_rows),
            )
            # Table rows must never enter a paragraph/RichText list.
            continue

        else:
            para_dict = {
                "level": level,
                "type": "rich_text",
                "html": data or "",
            }

        target = CHAPTER_MAPPING.get(chapter)
        if target:
            result[target].append(para_dict)
        else:
            raise ValueError(f"Unbekanntes Kapitel ohne Mapping: {chapter!r}")

    logger.debug(
        "Kapitelbelegung: %s",
        {key: len(value) for key, value in result.items() if isinstance(value, list)},
    )
    result["texts"] = texts
    return result

def extract_table_rows_from_data_field(raw_data: str) -> List[Dict[str, Any]]:
    """Decode SharePoint rich-text HTML and parse table triplets safely."""
    if not raw_data:
        return []

    decoded_html = html_lib.unescape(str(raw_data))
    soup = BeautifulSoup(decoded_html, "html.parser")
    for unwanted in soup(["script", "style"]):
        unwanted.decompose()

    plain_text = soup.get_text(separator="\n")
    plain_text = (
        plain_text.replace("\u200b", "").replace("\xa0", " ").strip()
    )

    parts = [
    part.strip()
    for part in re.split(r"_\|_", plain_text)
    ]

    # Leere Felder bleiben erhalten.
    # Falls der letzte Datensatz ohne abschließendes leeres Bildfeld endet,
    # bis zur vollständigen Dreiergruppe ergänzen.
    missing_fields = (-len(parts)) % 3

    if missing_fields:
        logger.warning(
            "Tabellendaten werden um %d leere Felder ergänzt.",
            missing_fields,
        )
        parts.extend([""] * missing_fields)

    rows: List[Dict[str, Any]] = []

    for index in range(0, len(parts), 3):
        nr, description, image_src = parts[index:index + 3]
        nr = nr.strip()
        description = description.strip()

        image_src = (
            image_src
            .replace("\r", "")
            .replace("\n", "")
            .replace("\t", "")
            .replace("\u200b", "")
            .replace("\u200c", "")
            .replace("\u200d", "")
            .replace("\ufeff", "")
            .strip()
        )

        if not nr and not description and not image_src:
            continue

        rows.append({
            "nr": nr,
            "description": description,
            "image_src": image_src,
            "image": "",
        })

    return rows

def build_report(
    data: dict,
    template_path: str,
    output_path: str,
    export_pdf: bool,
    _temp_img_dir: str,
    ctx
):
    tpl = DocxTemplate(template_path)

    # texts fallback (avoid KeyError used later with **texts)
    texts = data.get("texts", {})

    # Helper to normalize newlines in all string fields of a paragraph
    def normalize_newlines(paragraphs: List[Dict[str, Any]]):
        out = []
        for p in (paragraphs or []):
            if not isinstance(p, dict):
                out.append(p)
                continue
            p2 = {}
            for k, v in p.items():
                if isinstance(v, str):
                    # convert escaped newline tokens to real newline
                    p2[k] = v.replace("\\n", "\n").replace("\\n", "\n")
                else:
                    p2[k] = v
            out.append(p2)
        return out

    def convert_rich_text(paragraphs):
        result = []

        for paragraph in paragraphs or []:
            if (
                isinstance(paragraph, dict)
                and paragraph.get("type") == "rich_text"
            ):
                paragraph = dict(paragraph)
                paragraph["rich_text"] = html_to_word_richtext(
                    paragraph.get("html", "")
                )

            result.append(paragraph)

        return result

    # make one temp folder per build
    _image_cache = {}

    def make_image(img_src: str, *, force_width_cm: float = None, max_height_cm: float = np.inf, _temp_img_dir: str):
        """
        Fetch image from SharePoint (using ctx.web...), cache as PIL,
        save locally to temp dir and return an InlineImage sized appropriately.
        """
        if not img_src:
            return None

        # SharePoint-Rich-Text dekodieren und HTML entfernen
        decoded_src = html_lib.unescape(str(img_src))
        src_soup = BeautifulSoup(decoded_src, "html.parser")

        clean_src = src_soup.get_text("", strip=True)

        # SharePoint-Rich-Text kann unsichtbare Zeilenumbrüche,
        # Tabs, Zero-Width-Zeichen und geschützte Leerzeichen enthalten.
        clean_src = (
            clean_src
            .replace("\\", "/")
            .replace("\r", "")
            .replace("\n", "")
            .replace("\t", "")
            .replace("\u200b", "")
            .replace("\u200c", "")
            .replace("\u200d", "")
            .replace("\ufeff", "")
            .replace("\xa0", " ")
            .strip()
            .lstrip("/")
        )

        # Mehrfache Schrägstriche normalisieren.
        clean_src = re.sub(r"/{2,}", "/", clean_src)

        if not clean_src:
            return None

        # Serverrelativen Pfad zur Bibliothek "Projektdaten" bilden
        if clean_src.startswith("sites/Norproof/"):
            server_path = "/" + clean_src
        elif clean_src.startswith("Projektdaten/"):
            server_path = "/sites/Norproof/" + clean_src
        else:
            server_path = "/sites/Norproof/Projektdaten/" + clean_src

        print(f"Lade Bild aus SharePoint: {server_path}")
        # print(f"Fetching image from {server_path}")

        # 2) Download once into PIL
        if server_path not in _image_cache:
            buffer = BytesIO()
            try:
                ctx.web \
                   .get_file_by_server_relative_url(server_path) \
                   .download(buffer) \
                   .execute_query()
            except Exception as e:
                # don't crash the whole build — return None so caller can provide placeholder text
                print(f"Warning: Cannot fetch {server_path}: {e}")
                return None

            buffer.seek(0)
            try:
                pil_img = Image.open(buffer).convert("RGB")
            except Exception as e:
                print(f"Warning: failed to open image buffer for {server_path}: {e}")
                return None
            _image_cache[server_path] = pil_img
        else:
            pil_img = _image_cache[server_path]

        # Save locally under temp dir
        extension = Path(clean_src).suffix.lower() or ".jpg"
        if extension not in {".jpg", ".jpeg", ".png"}:
            extension = ".jpg"
        path_hash = hashlib.sha256(server_path.encode("utf-8")).hexdigest()[:20]
        local_filename = f"image_{path_hash}{extension}"

        # ensure unique file name in temp dir to avoid collisions
        local_path = os.path.join(_temp_img_dir, local_filename)
        try:
            pil_img.save(local_path, format="JPEG", quality=90)
        except Exception:
            # fallback to PNG if JPEG fails
            pil_img.save(local_path, format="PNG")

        # Compute dimensions in mm to pass to InlineImage
        width_px, height_px = pil_img.size
        aspect = width_px / height_px if height_px != 0 else 1.0

        if force_width_cm is not None:
            w_mm = float(force_width_cm) * 10.0
            h_mm = w_mm / aspect
            if (h_mm / 10.0) > max_height_cm:
                h_mm = float(max_height_cm) * 10.0
                w_mm = h_mm * aspect
        else:
            # convert px -> mm (empirical). Then clamp to reasonable limits.
            PX_TO_MM = 1.759047619047619
            w_mm = float(np.round((width_px * PX_TO_MM), 2))
            h_mm = float(np.round((height_px * PX_TO_MM), 2))
            # clamp to page-friendly maxima (in mm)
            MAX_W_MM = 173.6
            MAX_H_MM = 200.0
            if w_mm > MAX_W_MM:
                w_mm = MAX_W_MM
                h_mm = float(np.round(w_mm / aspect, 2))
            if h_mm > MAX_H_MM:
                h_mm = MAX_H_MM
                w_mm = float(np.round(h_mm * aspect, 2))

        # docx InlineImage expects Length; pass Mm
        return InlineImage(tpl, local_path, width=Mm(w_mm), height=Mm(h_mm))

    table_rows_dachprobenanalyse = list(
        data.get("table_rows_dachprobenanalyse", [])
    )
    table_rows_dachsichtbegutachtung = list(
        data.get("table_rows_dachsichtbegutachtung", [])
    )

    # Normalize paragraphs (existing keys in your original code)
    paragraphs_begutachtungsziel = convert_rich_text(
        normalize_newlines(data.get("paragraphs_begutachtungsziel", []))
    )
    paragraphs_bestandsplaene = convert_rich_text(
        normalize_newlines(data.get("paragraphs_bestandsplaene", []))
    )
    paragraphs_gesamtuebersicht = convert_rich_text(
        normalize_newlines(data.get("paragraphs_gesamtuebersicht", []))
    )
    paragraphs_lastannahmen = convert_rich_text(
        normalize_newlines(data.get("paragraphs_lastannahmen", []))
    )
    paragraphs_verstaerkungsmassnahmen = convert_rich_text(
        normalize_newlines(data.get("paragraphs_verstaerkungsmassnahmen", []))
    )
    paragraphs_dachproben_sichtbegutachtung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_dachproben_sichtbegutachtung", []))
    )
    paragraphs_dachflaechen_aufmass = convert_rich_text(
        normalize_newlines(data.get("paragraphs_dachflaechen_aufmass", []))
    )
    paragraphs_dachprobenanalyse = convert_rich_text(
        normalize_newlines(data.get("paragraphs_dachprobenanalyse", []))
    )
    paragraphs_dachsichtbegutachtung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_dachsichtbegutachtung", []))
    )
    paragraphs_gesamtbewertung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_gesamtbewertung", []))
    )
    paragraphs_dachaufbau_analyse = convert_rich_text(
        normalize_newlines(data.get("paragraphs_dachaufbau_analyse", []))
    )
    paragraphs_u_wert_berechnung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_u_wert_berechnung", []))
    )
    paragraphs_effizienz_beurteilung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_effizienz_beurteilung", []))
    )
    paragraphs_energiebilanz_empfehlungen = convert_rich_text(
        normalize_newlines(data.get("paragraphs_energiebilanz_empfehlungen", []))
    )
    paragraphs_statikpruefung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_statikpruefung", []))
    )
    paragraphs_dachkonstruktion_ueberpruefung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_dachkonstruktion_ueberpruefung", []))
    )
    paragraphs_waermedaemmung_druckfestigkeit = convert_rich_text(
        normalize_newlines(data.get("paragraphs_waermedaemmung_druckfestigkeit", []))
    )
    paragraphs_untersuchung_waermedaemmung = convert_rich_text(
        normalize_newlines(data.get("paragraphs_untersuchung_waermedaemmung", []))
    )
    paragraphs_feststellung_schwachstellen = convert_rich_text(
        normalize_newlines(data.get("paragraphs_feststellung_schwachstellen", []))
    )
    paragraphs_empfehlungen_belastbarkeit = convert_rich_text(
        normalize_newlines(data.get("paragraphs_empfehlungen_belastbarkeit", []))
    )
    paragraphs_gebaeudegeometrie = convert_rich_text(
        normalize_newlines(data.get("paragraphs_gebaeudegeometrie", []))
    )
    paragraphs_brandschutz = convert_rich_text(
        normalize_newlines(data.get("paragraphs_brandschutz", []))
    )
    paragraphs_gesamtbewertung_ds_pv = convert_rich_text(
        normalize_newlines(data.get("paragraphs_gesamtbewertung_ds_pv", []))
    )
    paragraphs_handlungsempfehlungen = convert_rich_text(
        normalize_newlines(data.get("paragraphs_handlungsempfehlungen", []))
    )

    # Build images inside generic paragraph lists if type == image
    all_paragraphs = (paragraphs_begutachtungsziel + paragraphs_bestandsplaene +
                      paragraphs_gesamtuebersicht + paragraphs_lastannahmen +
                      paragraphs_verstaerkungsmassnahmen + paragraphs_dachproben_sichtbegutachtung +
                      paragraphs_dachflaechen_aufmass + paragraphs_dachprobenanalyse + paragraphs_dachsichtbegutachtung + paragraphs_gesamtbewertung +
                      paragraphs_dachaufbau_analyse + paragraphs_u_wert_berechnung +
                      paragraphs_effizienz_beurteilung + paragraphs_energiebilanz_empfehlungen +
                      paragraphs_statikpruefung + paragraphs_dachkonstruktion_ueberpruefung +
                      paragraphs_waermedaemmung_druckfestigkeit + paragraphs_untersuchung_waermedaemmung +
                      paragraphs_feststellung_schwachstellen + paragraphs_empfehlungen_belastbarkeit +
                      paragraphs_gebaeudegeometrie + paragraphs_brandschutz + paragraphs_gesamtbewertung_ds_pv + paragraphs_handlungsempfehlungen)

    for p in all_paragraphs:
        #print(f"Processing paragraph: {p}")
        if isinstance(p, dict):
            if p.get("type") == "image" and "src" in p:
                p["image"] = make_image(p.pop("src"), force_width_cm=16.0, max_height_cm=8.0, _temp_img_dir=_temp_img_dir) or "Bild nicht verfügbar"
            elif "cols" in p and isinstance(p["cols"], list) and len(p["cols"]) > 2:
                # Check if the last column is an image source
                image_src = p["cols"][-1]
                if isinstance(image_src, str) and image_src.lower().endswith(('.png', '.jpg', '.jpeg')):
                    p["cols"][-1] = make_image(image_src, force_width_cm=6.0, max_height_cm=8.0, _temp_img_dir=_temp_img_dir) or "Bild nicht verfügbar"

    # -----------------------------
    # New: process tables from data.get("tables_by_chapter")
    # Expect: data["tables_by_chapter"] = { chapter_name: [ {nr, description, image_src}, ... ], ... }
    # Convert image_src -> InlineImage (or text placeholder) and expose as context['tables']
    # -----------------------------

    for table_name, table_rows in (
        ("Dachprobenanalyse", table_rows_dachprobenanalyse),
        ("Dachsichtbegutachtung", table_rows_dachsichtbegutachtung),
    ):
        for row_index, row in enumerate(table_rows, start=1):
            image_src = row.get("image_src", "").strip()
            if not image_src:
                continue
            image = make_image(
                image_src,
                force_width_cm=6.0,
                max_height_cm=8.0,
                _temp_img_dir=_temp_img_dir,
            )
            if image is None:
                raise ValueError(
                    f"Bild für Tabelle {table_name}, Zeile {row_index} "
                    f"nicht verfügbar: {image_src!r}"
                )
            row["image"] = image

    print(
        "TABLES READY | Dachprobenanalyse="
        f"{len(table_rows_dachprobenanalyse)} | "
        "Dachsichtbegutachtung="
        f"{len(table_rows_dachsichtbegutachtung)}"
    )

    # 3. Build context and render
    context = {
        "page_break": "\f",  # Word’s page-break marker
        "paragraphs_begutachtungsziel": paragraphs_begutachtungsziel,
        "paragraphs_bestandsplaene": paragraphs_bestandsplaene,
        "paragraphs_gesamtuebersicht": paragraphs_gesamtuebersicht,
        "paragraphs_lastannahmen": paragraphs_lastannahmen,
        "paragraphs_verstaerkungsmassnahmen": paragraphs_verstaerkungsmassnahmen,
        "paragraphs_dachproben_sichtbegutachtung": paragraphs_dachproben_sichtbegutachtung,
        "paragraphs_dachflaechen_aufmass": paragraphs_dachflaechen_aufmass,
        "paragraphs_dachprobenanalyse": paragraphs_dachprobenanalyse,
        "paragraphs_dachsichtbegutachtung": paragraphs_dachsichtbegutachtung,
        "paragraphs_gesamtbewertung": paragraphs_gesamtbewertung,
        "paragraphs_dachaufbau_analyse": paragraphs_dachaufbau_analyse,
        "paragraphs_u_wert_berechnung": paragraphs_u_wert_berechnung,
        "paragraphs_effizienz_beurteilung": paragraphs_effizienz_beurteilung,
        "paragraphs_energiebilanz_empfehlungen": paragraphs_energiebilanz_empfehlungen,
        "paragraphs_statikpruefung": paragraphs_statikpruefung,
        "paragraphs_dachkonstruktion_ueberpruefung": paragraphs_dachkonstruktion_ueberpruefung,
        "paragraphs_waermedaemmung_druckfestigkeit": paragraphs_waermedaemmung_druckfestigkeit,
        "paragraphs_untersuchung_waermedaemmung": paragraphs_untersuchung_waermedaemmung,
        "paragraphs_feststellung_schwachstellen": paragraphs_feststellung_schwachstellen,
        "paragraphs_empfehlungen_belastbarkeit": paragraphs_empfehlungen_belastbarkeit,
        "paragraphs_gebaeudegeometrie": paragraphs_gebaeudegeometrie,
        "paragraphs_brandschutz": paragraphs_brandschutz,
        "paragraphs_gesamtbewertung_ds_pv": paragraphs_gesamtbewertung_ds_pv,
        "paragraphs_handlungsempfehlungen": paragraphs_handlungsempfehlungen,
        "table_rows_dachprobenanalyse": table_rows_dachprobenanalyse,
        "table_rows_dachsichtbegutachtung": table_rows_dachsichtbegutachtung,
        **texts
    }
    if "normen_und_richtlinien" in context:
        context["normen_lines"] = context["normen_und_richtlinien"].splitlines()

    tpl.render(context, autoescape=True)

    temp_rendered = output_path + ".rendered.docx"
    tpl.save(temp_rendered)

    doc = Document(temp_rendered)

    first = True
    for para in doc.paragraphs:
        text = para.text.strip()
        if text.startswith("2.3.1 "):
            if first:
                first = False
            else:
                para.paragraph_format.page_break_before = True

    doc.save(output_path)
    try:
        os.remove(temp_rendered)
    except OSError:
        logger.warning("Temporäre Renderdatei konnte nicht gelöscht werden: %s", temp_rendered)

    logger.info(
        f"DOCX aus Template erzeugt: {output_path}"
    )

    # Die TOC-Seitenzahlen werden nach dem vorläufigen SharePoint-Upload
    # über Microsoft Graph aus einer serverseitig gerenderten PDF ermittelt.

    if not export_pdf:
        return
    pdf_output = os.path.splitext(output_path)[0] + ".pdf"
    try:
        result = subprocess.run([
            "soffice", "--headless", "--convert-to", "pdf", "--outdir",
            os.path.dirname(os.path.abspath(output_path)) or ".", output_path
        ], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        if os.path.exists(pdf_output):
            print(f"PDF exported: {pdf_output}")
        else:
            print("PDF export failed: Output file not found.")
    except Exception as e:
        print("PDF export failed. Please ensure LibreOffice is installed and 'soffice' is in your PATH.")
        print(f"Error: {e}")

def update_project_status(ctx, project_list, project_item_id: int, value: str) -> None:
    item = project_list.items.get_by_id(project_item_id)
    item.set_property("Status", value)
    item.update()
    ctx.execute_query()


def main(project_id: str | None = None):
    requested_project_id = (
        str(project_id).strip()
        if project_id is not None
        else None
    )

    if project_id is not None and not requested_project_id:
        raise ValueError(
            "project_id wurde übergeben, ist aber leer."
        )
    if not TEMPLATE_PATH.is_file():
        raise FileNotFoundError(f"Template nicht gefunden: {TEMPLATE_PATH}")

    load_dotenv()
    site_url = os.getenv("SITE_URL")
    tenant_id = os.getenv("TENANT_ID")
    client_id = os.getenv("CLIENT_ID")
    thumbprint = os.getenv("THUMBPRINT")
    cert_b64 = os.getenv("CERT_BASE64")
    cert_path_env = os.getenv("CERT_PATH")

    required = {
        "SITE_URL": site_url,
        "TENANT_ID": tenant_id,
        "CLIENT_ID": client_id,
        "THUMBPRINT": thumbprint,
    }
    missing = [name for name, value in required.items() if not value]
    if missing:
        raise ValueError(f"Fehlende Umgebungsvariablen: {', '.join(missing)}")

    generated_cert_path = None
    if cert_b64:
        generated_cert_path = Path(tempfile.gettempdir()) / f"norproof_cert_{uuid.uuid4().hex}.pem"
        try:
            generated_cert_path.write_bytes(base64.b64decode(cert_b64, validate=True))
        except Exception as exc:
            generated_cert_path.unlink(missing_ok=True)
            raise ValueError("CERT_BASE64 enthält keine gültigen Base64-Daten.") from exc
        cert_path = generated_cert_path
    elif cert_path_env:
        cert_path = Path(cert_path_env)
        if not cert_path.is_file():
            raise FileNotFoundError(f"Zertifikat nicht gefunden: {cert_path}")
    else:
        raise ValueError("CERT_BASE64 oder CERT_PATH fehlt.")

    try:
        ctx = ClientContext(base_url=site_url).with_client_certificate(
            tenant=tenant_id,
            client_id=client_id,
            thumbprint=thumbprint,
            cert_path=cert_path,
        )
        graph_token = acquire_graph_access_token(
            tenant_id=tenant_id,
            client_id=client_id,
            thumbprint=thumbprint,
            cert_path=cert_path,
        )
        _, graph_drive_id = resolve_graph_site_and_drive(
            site_url=site_url,
            drive_name=os.getenv("GRAPH_DRIVE_NAME", "Projektdaten"),
            token=graph_token,
        )
        project_list = ctx.web.lists.get_by_title(
            "Tab_Projekte"
        )

        project_query = CamlQuery()

        if requested_project_id:
            escaped_project_id = xml_escape(
                requested_project_id
            )

            project_query.ViewXml = f"""
            <View>
            <Query>
                <Where>
                <And>
                    <Eq>
                    <FieldRef Name="Projekt_ID" />
                    <Value Type="Text">{escaped_project_id}</Value>
                    </Eq>
                    <Eq>
                    <FieldRef Name="Status" />
                    <Value Type="Text">Dachbegutachtung eingereicht</Value>
                    </Eq>
                </And>
                </Where>
            </Query>
            <RowLimit>1</RowLimit>
            </View>
            """
        else:
            project_query.ViewXml = """
            <View>
            <Query>
                <Where>
                <Eq>
                    <FieldRef Name="Status" />
                    <Value Type="Text">Dachbegutachtung eingereicht</Value>
                </Eq>
                </Where>
            </Query>
            </View>
            """

        projects = (
            project_list
            .get_items(project_query)
            .execute_query()
        )

        if requested_project_id and not projects:
            logger.info(
                "Projekt %s wird nicht verarbeitet: "
                "nicht gefunden oder Status ist nicht "
                "'Dachbegutachtung eingereicht'.",
                requested_project_id,
            )
            return

        logger.info(
            "Zu verarbeitende Projekte: %d%s",
            len(projects),
            (
                f" | Filter: {requested_project_id}"
                if requested_project_id
                else " | Fallback-Suche"
            ),
        )

        from datetime import datetime
        for project in projects:
            props = project.properties
            project_item_id = int(props["ID"])
            project_id = str(props["Projekt_ID"])
            customer_title = str(props["Title"])
            image_temp_dir = tempfile.mkdtemp(
                prefix="report_images_"
            )
            local_outputs = []

            logger.info(
                "Projekt wird übernommen: %s | Listenelement-ID: %d",
                project_id,
                project_item_id,
            )

            update_project_status(
                ctx=ctx,
                project_list=project_list,
                project_item_id=project_item_id,
                value="Gutachten wird erstellt",
            )

            logger.info(
                "Projektstatus gesetzt: %s → Gutachten wird erstellt",
                project_id,
            )

            try:
                customer_query = CamlQuery()
                customer_query.ViewXml = f"""
                <View><Query><Where><Eq>
                  <FieldRef Name='Title' />
                  <Value Type='Text'>{xml_escape(customer_title)}</Value>
                </Eq></Where></Query></View>
                """
                customer_list = ctx.web.lists.get_by_title("Dev_VC_Kunde")
                customers = customer_list.get_items(customer_query).execute_query()
                if len(customers) != 1:
                    raise ValueError(
                        f"Erwartet genau einen Kunden für {customer_title!r}, gefunden: {len(customers)}"
                    )
                customer = customers[0].properties
                texts = {
                    "stand": datetime.now().strftime("%d.%m.%Y"),
                    "projektnummer": project_id,
                    "projekt_titel": customer_title,
                    "projekt_strasse": f"{props['Stra_x00df_e']} {props['Hausnummer']}",
                    "projekt_plz": f"{props['PLZ']} {props['Stadt']}",
                    "auftraggeber_name": customer["Title"],
                    "auftraggeber_strasse": f"{customer['field_4']} {customer['field_5']}",
                    "auftraggeber_plz": f"{customer['field_3']} {customer['field_2']}",
                    "aufstellungs_ort": os.getenv("AUFSTELLUNGS_ORT", "58089 Hagen"),
                    "aufstellungs_datum": datetime.now().strftime("%d.%m.%Y"),
                }

                report_query = CamlQuery()
                report_query.ViewXml = f"""
                <View><Query><Where><Eq>
                  <FieldRef Name='Projekt_ID' />
                  <Value Type='Text'>{xml_escape(project_id)}</Value>
                </Eq></Where></Query></View>
                """
                report_list = ctx.web.lists.get_by_title("Dev_VC_Gutachten-Texte")
                report_items = report_list.get_items(report_query).execute_query()
                if not report_items:
                    raise ValueError(f"Keine Gutachten-Texte für {project_id} gefunden.")

                items_by_roof = defaultdict(list)
                for item in report_items:
                    roof_id = str(item.properties.get("Dach_ID") or "").strip()
                    if roof_id:
                        items_by_roof[roof_id].append(item)
                if not items_by_roof:
                    raise ValueError(f"Keine Dachzuordnung für {project_id} gefunden.")

                for roof_id in sorted(items_by_roof):
                    with tempfile.NamedTemporaryFile(
                        prefix=f"{project_id}_{roof_id}_", suffix=".docx", delete=False
                    ) as handle:
                        output_docx = handle.name
                    local_outputs.append(output_docx)
                    report_data = extract_from_sharepoint(items_by_roof[roof_id], texts)
                    build_report(
                        data=report_data,
                        template_path=str(TEMPLATE_PATH),
                        output_path=output_docx,
                        export_pdf=False,
                        _temp_img_dir=image_temp_dir,
                        ctx=ctx,
                    )
                    target_folder = (
                        f"/sites/Norproof/Projektdaten/{project_id}/Dächer/{roof_id}"
                    )
                    target_name = "Gutachten.docx"

                    # 1. Vorläufig hochladen, damit Microsoft 365 das Dokument rendert.
                    upload_file_to_sharepoint_folder(
                        ctx=ctx,
                        local_file_path=output_docx,
                        folder_server_relative_url=target_folder,
                        target_file_name=target_name,
                    )

                    with tempfile.NamedTemporaryFile(
                        prefix=f"{project_id}_{roof_id}_", suffix=".pdf", delete=False
                    ) as pdf_handle:
                        graph_pdf_path = pdf_handle.name
                    local_outputs.append(graph_pdf_path)

                    # Pfad relativ zur Dokumentbibliothek "Projektdaten".
                    drive_relative_path = (
                        f"{project_id}/Dächer/{roof_id}/{target_name}"
                    )
                    download_sharepoint_docx_as_pdf_via_graph(
                        drive_id=graph_drive_id,
                        drive_relative_path=drive_relative_path,
                        token=graph_token,
                        output_pdf_path=graph_pdf_path,
                    )
                    update_toc_page_numbers_from_pdf(
                        docx_path=output_docx,
                        pdf_path=graph_pdf_path,
                        first_content_page=3,
                    )

                    # 2. Finale DOCX-Datei mit korrekten sichtbaren TOC-Seitenzahlen überschreiben.
                    upload_file_to_sharepoint_folder(
                        ctx=ctx,
                        local_file_path=output_docx,
                        folder_server_relative_url=target_folder,
                        target_file_name=target_name,
                    )
                    logger.info(
                        "Gutachten final mit TOC hochgeladen: %s / %s",
                        project_id,
                        roof_id,
                    )

                update_project_status(
                    ctx=ctx,
                    project_list=project_list,
                    project_item_id=project_item_id,
                    value="Gutachten erstellt",
                )

                logger.info(
                    "Projekt vollständig verarbeitet: %s",
                    project_id,
                )

            except Exception:
                logger.exception(
                    "Gutachtenerstellung fehlgeschlagen: %s",
                    project_id,
                )

                try:
                    update_project_status(
                        ctx=ctx,
                        project_list=project_list,
                        project_item_id=project_item_id,
                        value="Gutachtenerstellung fehlgeschlagen",
                    )

                    logger.info(
                        "Fehlerstatus in SharePoint gesetzt: %s",
                        project_id,
                    )

                except Exception:
                    logger.exception(
                        "Fehlerstatus konnte nicht gesetzt werden: %s",
                        project_id,
                    )

                raise

            finally:
                for output in local_outputs:
                    try:
                        os.remove(output)
                    except OSError:
                        logger.warning("Temporäre Datei konnte nicht gelöscht werden: %s", output)
                shutil.rmtree(image_temp_dir, ignore_errors=True)
    finally:
        if generated_cert_path is not None:
            try:
                generated_cert_path.unlink(missing_ok=True)
            except OSError:
                logger.warning("Temporäres Zertifikat konnte nicht gelöscht werden: %s", generated_cert_path)


if __name__ == "__main__":
    try:
        main()
    except Exception:
        logger.exception("Job fehlgeschlagen")
        raise
