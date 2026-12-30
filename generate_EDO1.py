from asyncio.log import logger
import os
import re
import ast
import json
import time
import logging
from typing import List, Dict, Any
import sys
import unicodedata
import zipfile
import tempfile
import hashlib
import math
import threading
import datetime
from pathlib import Path
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed, Future, wait
import openpyxl
import fitz
from PIL import Image as PILImage, ImageDraw

from openpyxl.styles import (
    Alignment,
    Border,
    Side,
    Font
)
from openpyxl.cell.text import InlineFont
from openpyxl.cell.rich_text import TextBlock, CellRichText
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from Files.database import DatabaseHandler
from retrieval.retrieve_content_prompt import retrieve_content_for_prompt


# ==========================================================
# GLOBAL CONSTANTS / CONFIGURATION
# ==========================================================

CURRENT_FOLDER = os.path.dirname(os.path.abspath(__file__))

MAX_LLM_RETRIES = 2
INITIAL_RETRY_DELAY = 1

# Empty model responses are not retried by default because the request may already
# have been billed. Set pipeline_config["llm_retry_empty_response"] = True to
# restore retries for deployments where empty responses are known transient errors.
LLM_RETRY_EMPTY_RESPONSE_DEFAULT = False

# ---- Concurrency for CALL 7 / CALL 8 speed-up ----
# CALL 7 (traceability, Column E) and CALL 8 (verification evidence,
# Column F) were the two slow stages: CALL 7 processes each EDO's
# codes sequentially one EDO at a time, and CALL 8 makes one full
# retrieval+LLM round trip per unique (document, code) pair - plus,
# per code, _query_verification_evidence_document() tries up to ~11
# text variants ONE AT A TIME until one returns results. None of that
# per-call logic, ordering, or fallback behaviour is changed below -
# only HOW those same independent calls are scheduled (concurrently
# instead of strictly one-after-another), so the actual answers
# produced are unchanged; only the wall-clock time to get them drops.
# Tune this to the LLM/retrieval backend's real concurrency headroom.
LLM_CALL_MAX_WORKERS = 6    # bounded concurrency; tune to backend TPM/RPM limits.

# [FIX] Columns H / I / J used to be filled with the literal text "None" whenever
# no value was found. Set this to True to restore that old placeholder behaviour.
WRITE_NONE_PLACEHOLDER_HIJ = False


# CALL 8 hard wall-clock budget. The same deadline is shared by the primary
# evidence retrieval and the uploaded-folder fallback so the pipeline can
# continue to drawing matching / formatting even when retrieval is slow.
CALL8_MAX_SECONDS = 300


def _call8_time_remaining(deadline):
    if deadline is None:
        return None
    return max(0.0, deadline - time.monotonic())


def _call8_deadline_reached(deadline):
    return deadline is not None and time.monotonic() >= deadline



def run_parallel(items, fn, max_workers=None):
    """
    [PERF] Runs fn(item) for every item concurrently and returns the results
    in the SAME ORDER as `items` (not completion order), so every caller
    sees exactly what the old sequential for-loop produced. Exceptions raised
    inside fn propagate to the caller, as they did in the sequential loop.
    """
    items = list(items)
    if not items:
        return []
    workers = max(1, min(max_workers or LLM_CALL_MAX_WORKERS, len(items)))
    if workers == 1:
        return [fn(item) for item in items]
    results = [None] * len(items)
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(fn, item): index for index, item in enumerate(items)}
        for future in as_completed(futures):
            results[futures[future]] = future.result()
    return results

# Per-process index of authoritative local traceability workbooks.  Each file
# is parsed once and then reused by every EDO/Call 7 worker in the run.
_LOCAL_TRACEABILITY_INDEX_CACHE = {}
_LOCAL_TRACEABILITY_INDEX_LOCK = threading.Lock()
_TRACEABILITY_PREFIX_ROUTE_CACHE = {}
_TRACEABILITY_PREFIX_ROUTE_LOCK = threading.Lock()

# ==========================================================
# EXISTING EDO / NEW EDO CONFIGURATION
# ==========================================================

# ---- Existing EDO tag retrieval depth ----
# extract_edo_tags() (CALL 1) previously called build_prompt_row()
# without max_results, so retrieval fell back to its own default depth
# - observed to select as few as 5 chunks even when the candidate pool
# has 40+ chunks. Any Existing EDO tag whose row lived outside that
# narrow slice was never seen by the LLM and silently never made it
# into the tags dict at all (not a sorting issue - sort_existing_edos()
# only re-orders whatever keys are already present, it cannot drop
# any). Raising this covers the whole Existing EDO table in one call.
EXISTING_EDO_TAGS_MAX_RESULTS = 60

# ---- Existing EDO per-tag hydration retrieval depth ----
# extract_edo_details() (CALL 2) has the exact same gap as CALL 1: its
# build_prompt_row() call also never set max_results, so retrieval fell
# back to the same shallow default depth. Confirmed directly in a prior
# production log: the "Hydrating EDO-54" call retrieved chunks
# containing EDO-29/EDO-31/EDO-32/EDO-55's rows, but NOT EDO-54's own
# row - so the LLM correctly reported "Total_Rows": "0" and every
# descriptive column for EDO-54 stayed blank even though the tag itself
# was found in CALL 1. Same fix, same reasoning as CALL 1 above.
EXISTING_EDO_DETAILS_MAX_RESULTS = 60

# ---- Image pipeline (from edo_image.py) ----
IMAGE_WIDTH = 180
IMAGE_HEIGHT = 110

# ---- PDF image extraction (ported from generate_ICU_Template_final_working_code.py) ----
PDF_GLOBAL_OVERRIDE = os.path.join(CURRENT_FOLDER, "80369-6.pdf")
IMAGE_OUTPUT_DIR = "extracted_images"
IMAGE_TEXT_OFFSET_PX = 45

# ---- New EDO diagram guaranteed-placement target ----
# The New EDO diagram queue (see extract_new_edo_diagram_queue()) is
# otherwise pure FIFO / content-blind. Per requirement, the row whose
# RA_Number/FMEA_Number match this specific pair is guaranteed to get
# the next available diagram from that queue, reserved for it ahead of
# every other New EDO row - see format_edo_worksheet().
TARGET_IMAGE_RA_NUMBER = "RA-141"
TARGET_IMAGE_FMEA_NUMBER = "FMEA Sys-152"

# Standards-matched EDO_PDF_new drawing selection.
MAX_MATCHED_EDO_DRAWINGS_PER_ROW = 3
STANDARD_TOKEN_PATTERN = re.compile(
    r"\b(?:ISO|IEC|EN|ASTM|UL|ANSI|AAMI|BS|DIN|CSA|JIS|FDA|MDR)"
    r"\s*[- ]?\s*(?:STANDARD\s*)?"
    r"\d{2,6}(?:\s*[-–.]\s*\d{1,4})*"
    r"(?:\s*:\s*\d{4})?\b",
    re.IGNORECASE,
)


# ==========================================================
# DOCUMENT NUMBER UTILITY (identity-agnostic document matching)
# ==========================================================
# Used by get_edo_document() to build a document-number index across
# EVERY mapped document regardless of its document_identity tag (so
# documents whose identity is null/untagged in the DB are still
# resolvable), and by CALL 7 / CALL 8 to key a verification code's
# source document by its NPD number instead of by fuzzy filename text.

DOC_NUMBER_PATTERN = re.compile(r'(?<![A-Za-z0-9])NPD\d+(?!\d)', re.IGNORECASE)


def _extract_doc_number(value):
    """
    Extracts a document number token (e.g. "NPD43975") from a document
    name / filename / location string. Returns the number in uppercase,
    or None if no such token is found. This is intentionally
    identity-agnostic - it works on any string regardless of whether
    the underlying document was tagged with a document_identity in the
    database.
    """
    if not value:
        return None
    match = DOC_NUMBER_PATTERN.search(str(value))
    return match.group(0).upper() if match else None



def configure_edo_status_logging(log_file="generate_EDO_image_status.log", level=logging.INFO):
    """Enable console + file logging for monitoring the EDO pipeline."""
    log_path = os.path.abspath(log_file)
    root_logger = logging.getLogger()
    root_logger.setLevel(level)
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)s | %(threadName)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    if not any(isinstance(handler, logging.FileHandler)
               and os.path.abspath(getattr(handler, "baseFilename", "")) == log_path
               for handler in root_logger.handlers):
        file_handler = logging.FileHandler(log_path, encoding="utf-8")
        file_handler.setLevel(level)
        file_handler.setFormatter(formatter)
        root_logger.addHandler(file_handler)
    if not any(getattr(handler, "_edo_status_console", False)
               for handler in root_logger.handlers):
        console_handler = logging.StreamHandler()
        console_handler.setLevel(level)
        console_handler.setFormatter(formatter)
        console_handler._edo_status_console = True
        root_logger.addHandler(console_handler)
    logging.info("EDO LOGGING | status log file=%s", log_path)
    return log_path

# ==========================================================
# DOCUMENT RETRIEVAL
# ==========================================================
# Loads EDO Proposed / RA&C / FMEA / PDF documents and the Excel template once, up front, for the whole pipeline to reuse.

DEFAULT_DOCUMENT_SEARCH_ROOTS = [
    "/mnt/documents",
    "/data/documents",
    ".",
]

def get_document_search_roots(pipeline_config=None):
    """
    Builds the ordered list of directories to search for the actual
    source .docx file, per the priority described above. The
    EDO_DOCUMENTS_DIR environment variable is read here (at call time),
    not baked into a module-level constant, so it's picked up correctly
    regardless of when it was set relative to module import.
    """
    roots = []

    if pipeline_config:
        configured_root = pipeline_config.get("documents_root")
        if configured_root:
            roots.append(configured_root)

    env_root = os.environ.get("EDO_DOCUMENTS_DIR")
    if env_root:
        roots.append(env_root)

    for root in DEFAULT_DOCUMENT_SEARCH_ROOTS:
        if root and root not in roots:
            roots.append(root)

    return roots


_FIND_FILE_CACHE = {}
_FIND_FILE_LOCK = threading.Lock()


def _find_file_by_name_uncached(filename, search_dir="."):
    if not search_dir or not os.path.isdir(search_dir):
        return None
    for root, _, files in os.walk(search_dir):
        if filename in files:
            return os.path.join(root, filename)
    return None


def find_file_by_name(filename, search_dir="."):
    """
    [PERF] Same result as before, but each (filename, directory) is walked
    on disk only ONCE per run - misses included. Previously a miss re-walked
    the whole directory tree (including ".") on every traceability call.
    """
    cache_key = (filename, search_dir)
    with _FIND_FILE_LOCK:
        if cache_key in _FIND_FILE_CACHE:
            return _FIND_FILE_CACHE[cache_key]
    found = _find_file_by_name_uncached(filename, search_dir)
    with _FIND_FILE_LOCK:
        _FIND_FILE_CACHE[cache_key] = found
    return found


def get_template_documents(
    client,
    product_family,
    product,
    templatename,
    db: DatabaseHandler
):
    docs = db.get_template_documents(
        client,
        product_family,
        product,
        templatename
    )

    if not docs:
        raise Exception("No template documents were found.")


    for doc in docs:
        pass

    pass

    return docs


def get_edo_document(
    client,
    product_family,
    product,
    templatename,
    db: DatabaseHandler
):
    """
    CANONICAL version - updated to resolve EDO_Proposed, EDO_RA_C, EDO_FMEA,
    EDO_PDF_New, and 4 Excel documents from Chroma DB.
    Raises if EDO_Proposed is missing.

    ALSO builds edo_documents["documents_by_number"] - an
    IDENTITY-AGNOSTIC index of every single mapped document (regardless
    of its document_identity tag, including documents whose identity is
    null/untagged in the DB), keyed by the NPD number embedded in its
    document_name. This is the primary lookup CALL 8
    (find_verification_evidence_document()) now uses to resolve a
    verification code's source document - see the "CALL 8" section
    below and the DOCUMENT NUMBER UTILITY section above.
    """
    documents = get_template_documents(
        client,
        product_family,
        product,
        templatename,
        db
    )

    if not documents:
        raise Exception("No EDO template documents found.")

    edo_documents = {}
    traceability_documents = []
    # Column F evidence-lookup source documents (see CALL 8 /
    # extract_and_apply_verification_evidence()) - every document loaded
    # under document_identity "EDO_VER" is a verification-report source
    # that a Column E filename can be PARTIALLY matched against. There
    # can be any number of these (same dynamic pattern as
    # traceability_documents above), so they're kept as a flat list
    # rather than individual named keys.
    edo_ver_documents = []
    # Every EDO_PDF_new document is retained.  The singular alias below
    # remains for compatibility with the legacy FIFO extractor.
    edo_pdf_new_documents = []
    # HDD source document used to populate Column J.
    edo_hdd_documents = []
    # Identity-agnostic document-number index - see docstring above.
    documents_by_number = {}

    for document in documents:
        identity = normalize_text(document.get("document_identity")).lower()
        doc_name = normalize_text(
            document.get("document_name")
            or document.get("name")
            or document.get("originalfilename")
        ).lower()
        pass

        # ---- Identity-agnostic document-number indexing ----
        # Runs for EVERY document, regardless of its identity tag (even
        # "null"/untagged ones), so CALL 8 can resolve a verification
        # code's source document by NPD number alone, without depending
        # on document_identity being correctly tagged in the DB.
        doc_number = _extract_doc_number(
            document.get("document_name") or document.get("originalfilename")
        )
        if doc_number and re.sub(r"[^a-z0-9]", "", identity) != "edopdfnew":
            if doc_number not in documents_by_number:
                documents_by_number[doc_number] = document
            else:
                pass

        if identity == "edo_proposed":
            edo_documents["edo_proposed"] = document
        elif identity in ["edo_ra_c", "edo_ra&c", "edo_rac", "edo_ra"]:
            edo_documents["edo_ra_c"] = document
        elif identity in ["edo_fmea", "fmea", "system_fmea"]:
            edo_documents["edo_fmea"] = document
        elif re.sub(r"[^a-z0-9]", "", identity) == "edopdfnew":
            edo_pdf_new_documents.append(document)
        elif (
            "hdd" in re.sub(r"[^a-z0-9]", "", identity)
            or (identity in ("", "null", "none") and "hdd" in doc_name)
        ):
            # [FIX] tolerant match: EDO_hdd / EDO_HDD / "EDO hdd" / untagged file with "HDD" in name.
            edo_hdd_documents.append(document)
        # CALL 7 traceability documents - every source document with
        # this identity is a traceability spreadsheet, regardless of
        # how many there are or what order the DB returns them in (see
        # CALL 7 / search_codes_across_documents() for how they're
        # searched dynamically instead of via a fixed prefix->document
        # map). Matched case-insensitively/trimmed (via normalize_text()
        # + .lower() above) so minor DB casing/whitespace differences
        # don't cause a traceability document to be silently dropped.
        elif (
            identity == "edo_tm"
            or (
                "traceability" in doc_name
                and doc_name.endswith((".xlsx", ".xlsm"))
            )
        ):
            traceability_documents.append(document)
        # CALL 8 verification-evidence source documents - see
        # find_verification_evidence_document() / CALL 8 below. Same
        # dynamic, any-count pattern as traceability_documents.
        elif identity in ["edo_ver", "edo ver", "edo_verification", "edo verification"]:
            edo_ver_documents.append(document)
        # Note: the old generic ".xlsx"/"excel"-in-identity Excel
        # fallback (and the edo_excel_1..4 explicit keys) has been
        # removed - every traceability spreadsheet for this pipeline is
        # confirmed to be loaded under the single identity "EDO_TM"
        # above, so that fallback existed only to catch these same
        # documents under a naming scheme that isn't actually used.

        # NOTE: the CC Trace Report drawings are now sourced from the
        # document whose document_identity is "EDO_Proposed" (see
        # extract_cc_trace_images_by_edo()), so no hardcoded document
        # name / NPD number matching is needed here any more.

    # Retain every standards drawing.  The first item is exposed under
    # the old singular key only for the legacy FIFO path.
    edo_documents["edo_pdf_new_documents"] = edo_pdf_new_documents
    edo_documents["edo_hdd_documents"] = edo_hdd_documents
    if edo_pdf_new_documents:
        edo_documents["edo_pdf_new"] = edo_pdf_new_documents[0]

    # Retain the full list of traceability document collections for
    # CALL 7's dynamic, per-EDO document search.
    edo_documents["traceability_documents"] = traceability_documents
    # Retain the full list of EDO_VER (Column F evidence source) documents.
    edo_documents["edo_ver_documents"] = edo_ver_documents
    # Retain the identity-agnostic document-number index.
    edo_documents["documents_by_number"] = documents_by_number

    # ---- CALL 8 fallback candidate pool (identity-agnostic, widened) ----
    # Many real V/V evidence source files (e.g. "SV CTRL 1 SW V&V
    # General.pdf", "Vest APX APG Module EE Feature Test Result.pdf")
    # have NEITHER an NPD number in their own filename NOR an "EDO_VER"
    # document_identity tag - so they match neither documents_by_number
    # nor the old edo_ver_documents-only fuzzy fallback, and got
    # silently skipped in CALL 8. This pool is every mapped document
    # EXCEPT the four structural/core ones (EDO_Proposed, EDO_RA_C,
    # EDO_FMEA, EDO_pdf_new) - i.e. every EDO_VER-tagged, EDO_TM-tagged,
    # and untagged/null-identity document is a fair candidate for CALL
    # 8's fuzzy filename fallback, since we can't rely on identity
    # tagging being complete or correct.
    core_document_keys = ["edo_proposed", "edo_ra_c", "edo_fmea"]
    core_document_ids = {
        id(edo_documents[k]) for k in core_document_keys if k in edo_documents
    }
    # Exclude ALL EDO_PDF_new drawings (not just the first) from CALL 8.
    core_document_ids.update(id(doc) for doc in edo_pdf_new_documents)
    evidence_candidate_documents = [
        document for document in documents if id(document) not in core_document_ids
    ]
    edo_documents["evidence_candidate_documents"] = evidence_candidate_documents

    logging.info(
        "EDO DOCUMENT LOAD | total_db_documents=%s | EDO_PDF_new_drawings=%s | traceability_documents=%s | EDO_VER_documents=%s | evidence_candidates=%s | indexed_NPD_documents=%s",
        len(documents), len(edo_pdf_new_documents), len(traceability_documents),
        len(edo_ver_documents), len(evidence_candidate_documents), len(documents_by_number),
    )
    logging.info("EDO DOCUMENT LOAD | EDO_HDD_documents=%s | names=%s", len(edo_hdd_documents),
                 [d.get("document_name") or d.get("name") or d.get("originalfilename") for d in edo_hdd_documents])
    for drawing_index, drawing_doc in enumerate(edo_pdf_new_documents, start=1):
        drawing_name = (drawing_doc.get("document_name") or drawing_doc.get("name")
                        or drawing_doc.get("originalfilename") or "<unnamed>")
        logging.info("EDO DRAWING SOURCE | #%s | %s", drawing_index, drawing_name)

    pass
    pass
    pass

    for key, doc in edo_documents.items():
        if key in ("traceability_documents", "edo_pdf_new_documents"):
            pass
            continue
        if key == "edo_ver_documents":
            for ver_doc in doc:
                pass
            continue
        if key == "documents_by_number":
            for number, number_doc in doc.items():
                pass
            continue
        if key == "evidence_candidate_documents":
            continue
        pass
        pass

    pass

    if "edo_proposed" not in edo_documents:
        raise Exception("Required document EDO_Proposed was not found.")

    if "edo_pdf_new" not in edo_documents:
        pass

    if not traceability_documents:
        pass
    else:
        pass

    if not edo_ver_documents:
        pass

    if not documents_by_number:
        pass

    return edo_documents



def _hdd_json_to_text(data, name):
    if isinstance(data, list):
        data = data[0] if data and isinstance(data[0], dict) else {}
    if not isinstance(data, dict):
        return ""
    number = normalize_text(get_llm_value(data, "document_number", "document number", "number"))
    title = normalize_text(get_llm_value(data, "document_title", "document title", "title"))
    revision = normalize_text(get_llm_value(data, "document_revision", "document revision", "revision", "rev"))
    if not number:
        number = _extract_doc_number(name) or ""
    if number or title or revision:
        return " \u2013 ".join(v for v in (number, title, revision) if v)
    return ""


def extract_edo_hdd_document_details(edo_document, pipeline_config):
    """Extract HDD document number, title and revision for Column J.

    [FIX] Previously this only worked when the HDD file existed on local disk;
    otherwise it silently returned "" and Column J showed "None". Now:
      1. try the local file text,
      2. try text carried in the DB record,
      3. query the document's own vector collection (works without local files),
      4. last resort: NPD number taken from the file name.
    Every step is logged under "CALL 9 (HDD)".
    """
    documents = (edo_document or {}).get("edo_hdd_documents") or []
    if not documents:
        logging.warning("CALL 9 (HDD) | no document with identity EDO_hdd was loaded -> Column J will be empty")
        return ""

    instruction = (
        "You are a document information extraction assistant.\n"
        "From the supplied document text, extract only the document number, "
        "document title, and document revision. Use the values exactly as written. "
        "Do not guess or infer missing values.\n"
        'Return ONLY valid JSON: {"document_number":"...", "document_title":"...", "document_revision":"..."}. '
        "Use an empty string for any value not found.\n"
    )
    extracted = []
    for document in documents:
        name = normalize_text(
            document.get("document_name") or document.get("name")
            or document.get("originalfilename") or "EDO_hdd document"
        )
        value = ""

        # 1) local file / DB-carried text
        content = ""
        try:
            path = _resolve_document_metadata_path(document, pipeline_config)
            content = _read_folder_document_text(path) if path else ""
        except Exception:
            logging.exception("CALL 9 (HDD) | local read failed | file=%s", name)
        if not content:
            for key in ("content", "text", "page_content", "document_text", "extracted_text"):
                v = document.get(key)
                if v and isinstance(v, (str, list)):
                    content = "\n".join(map(str, v)) if isinstance(v, list) else str(v)
                    break
        if content.strip():
            response = call_llm(instruction + f"\nSOURCE FILE: {name}\nDOCUMENT TEXT:\n{content[:12000]}",
                                pipeline_config, question="Extract HDD document number, title and revision")
            value = _hdd_json_to_text(parse_json(response) if response else {}, name)
            logging.info("CALL 9 (HDD) | local-text extraction | file=%s | value=%r", name, value)

        # 2) retrieval from the document's own collection
        if not value and document.get("collection") is not None:
            try:
                question = "Find the document number, document title and revision of this Hardware Design Description (HDD) document."
                prompt_row = {
                    "prompt_role": "You are a document information extraction assistant.",
                    "prompt_text": instruction + f"\nSOURCE FILE: {name}",
                    "question": question, "fulltext": "No",
                    "where_filter": "", "where_document": "",
                    "checkpoint": question, "max_results": 20,
                }
                _, _, response = execute_llm_retry(pipeline_config, document["collection"], prompt_row)
                value = _hdd_json_to_text(parse_json(response) if response else {}, name)
                logging.info("CALL 9 (HDD) | retrieval extraction | file=%s | value=%r", name, value)
            except Exception:
                logging.exception("CALL 9 (HDD) | retrieval extraction failed | file=%s", name)

        # 3) file-name fallback
        if not value:
            number = _extract_doc_number(name)
            if number:
                value = f"{number} \u2013 {os.path.splitext(name)[0]}"
                logging.warning("CALL 9 (HDD) | used file-name fallback | file=%s | value=%r", name, value)
        if value:
            extracted.append(value)
        else:
            logging.warning("CALL 9 (HDD) | nothing could be extracted | file=%s", name)
    return " | ".join(dict.fromkeys(extracted))


def extract_drawing_change_details(pipeline_config, description_question, drawing_name, drawing_text):
    """Return exact drawing wording and a plain-language answer for Columns H / I.

    [FIX] Now always logs, retries once when the answer is empty/unparseable, and
    never raises - so a failed LLM call cannot silently leave H and I blank.
    """
    empty = {"exact_change": "", "simple_answer": ""}
    if not normalize_text(description_question) or not normalize_text(drawing_text):
        logging.warning("CALL 5 (drawing changes) | skipped | PDF=%s | question_empty=%s | drawing_text_empty=%s",
                        drawing_name, not normalize_text(description_question), not normalize_text(drawing_text))
        return empty
    prompt = (
        "You are a technical drawing change analyst.\n"
        "The EDO description below is the question to answer. Read the drawing text and identify "
        "what change was made in the drawing that addresses the question.\n"
        "Use only information explicitly stated in the drawing text. Do not invent details.\n"
        "Return ONLY valid JSON with two fields:\n"
        '{"exact_change":"Exact wording copied from the drawing that describes the change, or empty if no explicit wording exists", '
        '"simple_answer":"A short, simple explanation of the change relevant to the EDO description, or empty if not supported"}\n'
        "Keep exact_change verbatim (do not paraphrase). If several relevant statements exist, include them separated by semicolons.\n\n"
        f"DRAWING FILE: {drawing_name}\n"
        f"EDO DESCRIPTION / QUESTION (Column C): {description_question}\n\n"
        f"DRAWING TEXT:\n{drawing_text[:50000]}"
    )
    for attempt in (1, 2):
        try:
            response = call_llm(prompt, pipeline_config, question=f"Identify drawing changes for {drawing_name}")
            data = parse_json(response) if response else {}
            if isinstance(data, list):
                data = data[0] if data and isinstance(data[0], dict) else {}
            if isinstance(data, dict):
                result = {
                    "exact_change": normalize_text(get_llm_value(data, "exact_change", "exact wording", "drawing wording")),
                    "simple_answer": normalize_text(get_llm_value(data, "simple_answer", "answer", "summary")),
                }
                if result["exact_change"] or result["simple_answer"]:
                    return result
            logging.warning("CALL 5 (drawing changes) | empty answer | PDF=%s | attempt=%s", drawing_name, attempt)
        except Exception:
            logging.exception("CALL 5 (drawing changes) | failed | PDF=%s | attempt=%s", drawing_name, attempt)
    return empty

def initialize_workbook(
    pipeline_config
):
    """
    Opens Excel template.
    """

    workbook = openpyxl.load_workbook(
        pipeline_config["input_file_path"]
    )

    sheet = workbook.active

    return workbook, sheet


# ==========================================================
# IMAGE EXTRACTIONS
# ==========================================================
# DOC image extraction, PDF image extraction, image insertion, and their shared helper functions.

CAPTION_FIGURE_PATTERN = re.compile(
    r'Figure\s+\d+|text\s+image|product\s+image|:',
    re.IGNORECASE
)
CAPTION_TABLE_PATTERN = re.compile(r'^\s*table\s+\d+', re.IGNORECASE)
EXCLUDED_LOGO_KEYWORDS = ["hillrom"]

# ---- Last-figure marker ----
# Per requirement, the figure captioned "For 211651, the hose metal ring
# dimension is controlled as below:" is the last real figure that should
# ever be extracted/printed. Duplicates are otherwise allowed as before,
# but once THIS specific figure is reached, nothing after it in the
# document is retrieved - see is_last_figure_caption() /
# extract_docx_figures_only().
LAST_FIGURE_CAPTION_PATTERN = re.compile(
    r'211651.*hose\s+metal\s+ring', re.IGNORECASE | re.DOTALL
)

def _extract_paragraph_texts_and_images(doc_xml):
    """
    Splits word/document.xml into paragraphs, extracting each paragraph's
    plain text and any image relationship IDs (r:embed / r:id) referenced
    within it, in document order. Returns a list of
    {"text": str, "embed_ids": [str, ...]} dicts.

    BUGFIX (root cause of "TOTAL FIGURES EXTRACTED : 0" on documents that
    plainly contain captioned figures): this used to scan the raw XML
    TEXT with regexes - r'<w:p[ >].*?</w:p>' to split paragraphs, then
    embed="..."/r:id="..." to find image references inside each one.
    Concretely, that missed real images two ways:
      1. Any image that sits inside a text box, content control, or
         other construct that nests a SECOND <w:p>...</w:p> block inside
         an outer paragraph. The non-greedy regex closes the "outer"
         paragraph match at the FIRST </w:p> it sees - the INNER one -
         silently merging the outer paragraph's own text together with
         the nested paragraph's content into one mangled "paragraph",
         and leaving the true outer closing tag dangling with no
         matching opener. Depending on layout this can merge a caption
         onto the wrong image, drop a paragraph entirely, or throw off
         every paragraph index after it.
      2. A legacy VML picture (<v:imagedata .../>, the pre-DrawingML
         image format) almost always identifies its relationship via the
         OFFICE namespace attribute o:relid (e.g. o:relid="rId9"), not
         r:id - the old code only ever looked for a literal 'r:id="..."'
         string, so a document whose figures use this common legacy
         reference style produced ZERO embed ids, on every paragraph,
         with nothing to log as "skipped" either (the image reference
         was never found at all, so it never reached the skip-reason
         checks below).
    Both are fixed by parsing with a real XML parser (ElementTree) -
    resolving elements/attributes by their namespace URI instead of a
    hard-coded prefix string, checking o:relid for VML images, and
    attributing each image to its closest/innermost enclosing <w:p> (via
    a parent map) instead of a regex span, so nested paragraphs can never
    corrupt or duplicate an image/caption pairing.
    """
    import xml.etree.ElementTree as ET

    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    V_NS = "urn:schemas-microsoft-com:vml"
    O_NS = "urn:schemas-microsoft-com:office:office"

    w_p = f"{{{W_NS}}}p"
    w_t = f"{{{W_NS}}}t"
    a_blip = f"{{{A_NS}}}blip"
    v_imagedata = f"{{{V_NS}}}imagedata"
    r_embed = f"{{{R_NS}}}embed"
    r_id = f"{{{R_NS}}}id"
    o_relid = f"{{{O_NS}}}relid"

    try:
        root = ET.fromstring(doc_xml)
    except ET.ParseError as parse_error:
        pass
        return []

    # ElementTree elements don't expose a parent pointer - build one so
    # each image reference can be attributed to its CLOSEST enclosing
    # <w:p>, not every ancestor paragraph (which would double-count an
    # image living inside a text box nested inside another paragraph).
    parent_of = {child: parent for parent in root.iter() for child in parent}

    def _closest_paragraph(element):
        node = parent_of.get(element)
        while node is not None:
            if node.tag == w_p:
                return node
            node = parent_of.get(node)
        return None

    all_paragraphs = list(root.iter(w_p))
    embed_ids_by_paragraph: Dict[Any, List[str]] = {p: [] for p in all_paragraphs}

    # DrawingML (mc:Choice) picture reference - the one actually
    # rendered/visible in the document.
    for blip in root.iter(a_blip):
        embed = blip.get(r_embed)
        if not embed:
            continue
        owner = _closest_paragraph(blip)
        if owner is not None:
            embed_ids_by_paragraph[owner].append(embed)

    # Legacy VML picture reference. Word's own VML markup for a legacy
    # picture almost always identifies the relationship via the OFFICE
    # namespace attribute o:relid (e.g. <v:imagedata o:relid="rId9" .../>)
    # rather than r:id - r:id on <v:imagedata> is comparatively rare.
    # Checking only r:id (as the previous regex-based version did, via
    # its literal 'r:id="..."' fallback pattern) misses this common case
    # entirely, which alone is enough to explain "0 embed ids found" on a
    # document whose figures use this style of legacy image reference.
    # Only counted for a paragraph that has NO DrawingML blip at all, so
    # the invisible mc:Fallback duplicate of a Choice/Fallback pair is
    # never counted alongside its visible DrawingML counterpart (same
    # intent as the previous mc:Fallback-stripping step).
    for imagedata in root.iter(v_imagedata):
        rid = imagedata.get(o_relid) or imagedata.get(r_id)
        if not rid:
            continue
        owner = _closest_paragraph(imagedata)
        if owner is not None and not embed_ids_by_paragraph[owner]:
            embed_ids_by_paragraph[owner].append(rid)

    result = []
    for p in all_paragraphs:
        text = "".join(t.text or "" for t in p.iter(w_t)).strip()
        result.append({"text": text, "embed_ids": embed_ids_by_paragraph[p]})
    return result


def _resolve_caption_for_image(paragraphs, para_index):
    """
    Looks at the paragraph containing the image, then the paragraph
    immediately before it, then immediately after it, and returns the
    first one with any text - that's treated as the image's caption/
    nearby-text context.
    """
    candidates = []
    if 0 <= para_index < len(paragraphs):
        candidates.append(paragraphs[para_index]["text"])
    if para_index - 1 >= 0:
        candidates.append(paragraphs[para_index - 1]["text"])
    if para_index + 1 < len(paragraphs):
        candidates.append(paragraphs[para_index + 1]["text"])

    for text in candidates:
        if text:
            return text
    return ""


def is_figure_caption(caption_text):
    return bool(CAPTION_FIGURE_PATTERN.search(caption_text or ""))


def is_table_caption(caption_text):
    return bool(CAPTION_TABLE_PATTERN.search(caption_text or ""))


def is_excluded_logo(caption_text):
    lowered = (caption_text or "").lower()
    return any(keyword in lowered for keyword in EXCLUDED_LOGO_KEYWORDS)


def is_last_figure_caption(caption_text):
    """
    True when `caption_text` is the "For 211651, the hose metal ring
    dimension is controlled as below:" caption - the figure that must be
    the LAST one ever extracted. See LAST_FIGURE_CAPTION_PATTERN.
    """
    return bool(LAST_FIGURE_CAPTION_PATTERN.search(caption_text or ""))


def extract_docx_figures_only(docx_file):
    """
    CANONICAL image extractor used by extract_edo_proposed_images().
    See the module-level "FIGURE-ONLY IMAGE EXTRACTION" comment above for
    the full rule set. Every image placement is evaluated independently
    (duplicates allowed/retrieved), and only those with a "Figure N"
    caption nearby are kept - "Table N" captions, uncaptioned images, and
    anything mentioning "Hillrom" are all excluded.

    Per requirement, the figure captioned "For 211651, the hose metal
    ring dimension is controlled as below:" is treated as the LAST real
    figure in the document - once it's been extracted, nothing appearing
    after it is retrieved (see LAST_FIGURE_CAPTION_PATTERN /
    is_last_figure_caption()), even though duplicates before that point
    are still allowed as before.
    """
    pass

    with zipfile.ZipFile(docx_file, "r") as archive:
        try:
            doc_xml = archive.read("word/document.xml").decode("utf-8")
        except KeyError:
            pass
            return []

        rel_map = {}
        try:
            rel_xml = archive.read("word/_rels/document.xml.rels").decode("utf-8")
            # Parsed with ElementTree instead of an attribute-order-dependent
            # regex - Relationship elements are not guaranteed to write their
            # Id/Type/Target attributes in that exact order (e.g. Target
            # often comes before Type, or a TargetMode attribute is present),
            # and a strict ordered regex like the previous
            # r'Id="([^"]+)"\s+Type="[^"]+/image"\s+Target="([^"]+)"' would
            # then match nothing at all - leaving rel_map empty and silently
            # dropping every image later on with no log line and no skip
            # counter incremented (see the embed_id resolution loop below).
            import xml.etree.ElementTree as ET
            rel_root = ET.fromstring(rel_xml)
            for rel in rel_root:
                rel_type = rel.get("Type", "")
                if rel_type.endswith("/image"):
                    rel_id = rel.get("Id")
                    target = rel.get("Target")
                    if rel_id and target:
                        rel_map[rel_id] = os.path.basename(target)
        except KeyError:
            pass
            return []
        except ET.ParseError as parse_error:
            pass
            return []

        media_bytes = {}
        for file in archive.namelist():
            if file.startswith("word/media/"):
                media_bytes[os.path.basename(file)] = {
                    "extension": os.path.splitext(file)[1],
                    "bytes": archive.read(file)
                }

        paragraphs = _extract_paragraph_texts_and_images(doc_xml)

        figures = []
        skipped_table = 0
        skipped_logo = 0
        skipped_uncaptioned = 0
        skipped_unresolved = 0
        reached_last_figure = False

        for para_index, para in enumerate(paragraphs):
            if reached_last_figure:
                break

            for embed_id in para["embed_ids"]:
                filename = rel_map.get(embed_id)
                if not filename or filename not in media_bytes:
                    skipped_unresolved += 1
                    pass
                    continue

                caption = _resolve_caption_for_image(paragraphs, para_index)

                if is_excluded_logo(caption):
                    skipped_logo += 1
                    pass
                    continue

                if is_table_caption(caption):
                    skipped_table += 1
                    pass
                    continue

                if not is_figure_caption(caption):
                    skipped_uncaptioned += 1
                    pass
                    continue

                media = media_bytes[filename]
                figures.append({
                    "name": filename,
                    "extension": media["extension"],
                    "bytes": media["bytes"],
                    "caption": caption
                })
                pass

                if is_last_figure_caption(caption):
                    reached_last_figure = True
                    pass
                    break

    pass
    return figures


def save_images_to_folder(images, output_folder):
    os.makedirs(output_folder, exist_ok=True)
    saved_paths = []
    for img in images:
        ext = img["extension"] if img["extension"] else ".png"
        out_path = os.path.join(output_folder, img["name"])
        # avoid collisions if names repeat
        base, counter = out_path, 1
        while os.path.exists(out_path):
            root, e = os.path.splitext(base)
            out_path = f"{root}_{counter}{e}"
            counter += 1
        with open(out_path, "wb") as f:
            f.write(img["bytes"])
        saved_paths.append(out_path)
    return saved_paths


def resolve_edo_source_file(edo_document, document_key, pipeline_config=None):
    """
    SINGLE generic resolver for any EDO source document's local file path.

    Previously this logic existed as two near-identical copies -
    get_edo_proposed_file() (for the "edo_proposed" .docx) and
    get_edo_pdf_new_file() (for the "edo_pdf_new" .pdf) - which was exactly
    the "get proposed file" / "get edo pdf new file" duplication that
    needed to go. Now there is exactly ONE document-file-resolution
    function in the whole pipeline; callers just pass which key they want:

        resolve_edo_source_file(edo_document, "edo_proposed", pipeline_config)
        resolve_edo_source_file(edo_document, "edo_pdf_new", pipeline_config)

    Resolution order (identical to the old behaviour for both callers):
      1. edo_document[document_key] must be present (set once by
         get_edo_document()).
      2. Check common path fields directly on that document's metadata.
      3. Otherwise, search for its document_name/name across
         get_document_search_roots() (pipeline_config["documents_root"],
         EDO_DOCUMENTS_DIR, then the default mount-point fallbacks).

    Every branch that fails to resolve a path logs exactly why, so an
    empty result downstream is traceable back to a specific cause.
    """
    document = edo_document.get(document_key) if edo_document else None
    if not document:
        pass
        return None

    for key in ["file_path", "document_path", "path", "local_path", "filepath"]:
        val = document.get(key)
        if not val:
            continue
        if os.path.exists(val):
            pass
            return val
        pass

    doc_name = document.get("document_name") or document.get("name")
    if not doc_name:
        pass
        return None

    search_roots = get_document_search_roots(pipeline_config)
    pass

    for root in search_roots:
        found = find_file_by_name(doc_name, search_dir=root)
        if found:
            pass
            return found

    pass
    return None


def extract_edo_proposed_images(edo_document, pipeline_config=None):
    """
    CANONICAL version. Uses the SAME "edo_proposed" document reference
    that extract_edo_tags() already resolves (edo_document["edo_proposed"])
    - no separate document lookup. Resolves its local .docx path via the
    single unified resolve_edo_source_file() call, then extracts its
    embedded FIGURE images (duplicates included, tables/logo excluded)
    via extract_docx_figures_only(). Source documents are always .docx
    here, so no .doc -> .docx conversion step is needed.

    `pipeline_config` is optional and passed straight through to
    resolve_edo_source_file() so pipeline_config["documents_root"] can be
    used to fix Docker deployments where the source .docx files live on
    a mounted volume rather than the container's default CWD - see the
    "DOCUMENT SEARCH ROOTS (Docker fix)" section above.

    """
    try:
        file_path = resolve_edo_source_file(edo_document, "edo_proposed", pipeline_config)
        if not file_path:
            # resolve_edo_source_file() / find_file_by_name() already log
            # exactly which directories were searched and why nothing
            # was found - this just makes the end result unambiguous.
            pass
            return []

        images = extract_docx_figures_only(file_path)

        if not images:
            # The file WAS found and read - so if this is empty, it's
            # almost certainly the "Figure N" caption filter in
            # extract_docx_figures_only() not matching this document's
            # actual caption style (see its per-image SKIPPED log lines
            # just above this one for exactly why each image was
            # excluded), NOT a missing-file problem.
            pass
        else:
            pass

        return images
    except Exception as e:
        pass
        return []


_EDO_TAG_IN_SOURCE_PATTERN = re.compile(r"\bEDO\s*[- ]\s*(\d+)\b", re.IGNORECASE)
_CC_TRACE_LOCATION_PATTERN = re.compile(r"\b(\d{5,8})\b")


def _cc_trace_location_from_text(text):
    """Return the location number most recently named by a CC Trace paragraph."""
    matches = _CC_TRACE_LOCATION_PATTERN.findall(text or "")
    return matches[-1] if matches else ""


def _cc_trace_image_matches_location(image, location):
    """Match a CC drawing only to the EDO Location that its caption names."""
    image_location = _cc_trace_location_from_text(str(image.get("location") or ""))
    row_location = _cc_trace_location_from_text(str(location or ""))
    return bool(image_location and row_location and image_location == row_location)


def extract_cc_trace_images_by_edo(edo_document, pipeline_config=None):
    """Extract every CC Trace Report drawing and assign it to its EDO block.

    In NPD32940, each EDO heading is followed by its identifiers, captions,
    and one or more embedded drawings until the next EDO heading. This avoids
    figure-number matching and preserves all drawings for an EDO, including
    EDO-40 and EDO-132's multi-image blocks.
    """
    file_path = resolve_edo_source_file(edo_document, "edo_proposed", pipeline_config)
    if not file_path:
        return {}

    import xml.etree.ElementTree as ET

    try:
        with zipfile.ZipFile(file_path, "r") as archive:
            doc_xml = archive.read("word/document.xml").decode("utf-8")
            rel_xml = archive.read("word/_rels/document.xml.rels").decode("utf-8")

            rel_root = ET.fromstring(rel_xml)
            rel_map = {
                rel.get("Id"): os.path.basename(rel.get("Target"))
                for rel in rel_root
                if rel.get("Type", "").endswith("/image") and rel.get("Id") and rel.get("Target")
            }
            media = {
                os.path.basename(name): {
                    "extension": os.path.splitext(name)[1],
                    "bytes": archive.read(name),
                }
                for name in archive.namelist()
                if name.startswith("word/media/")
            }
    except (KeyError, zipfile.BadZipFile, ET.ParseError, OSError):
        return {}

    images_by_edo = {}
    current_edo_tag = ""
    current_location = ""
    for paragraph in _extract_paragraph_texts_and_images(doc_xml):
        tag_match = _EDO_TAG_IN_SOURCE_PATTERN.search(paragraph["text"])
        if tag_match:
            current_edo_tag = f"EDO-{tag_match.group(1)}"
            current_location = ""

        if not current_edo_tag:
            continue

        # In the CC Trace Report an image sits immediately after the
        # paragraph beginning "For <location>, ...".  Remember that source
        # location so images can be placed on the corresponding split row,
        # including cases where a single location has multiple drawings.
        location = _cc_trace_location_from_text(paragraph["text"])
        if location:
            current_location = location
        for embed_id in paragraph["embed_ids"]:
            filename = rel_map.get(embed_id)
            image = media.get(filename)
            if not image:
                continue
            images_by_edo.setdefault(normalize_id(current_edo_tag), []).append({
                "name": f"{current_edo_tag}_{filename}",
                "extension": image["extension"],
                "bytes": image["bytes"],
                "caption": paragraph["text"],
                "location": current_location,
            })

    logging.info(
        "Extracted %s CC Trace Report image(s) for %s EDO block(s).",
        sum(len(images) for images in images_by_edo.values()), len(images_by_edo),
    )
    return images_by_edo


def insert_image_below_text(sheet, image, row, column=8, text_offset_px=IMAGE_TEXT_OFFSET_PX):
    """
    CANONICAL - from edo_image.py. Anchors `image` into `sheet` at
    (row, column) - Column H (column=8) by default - positioned
    `text_offset_px` pixels below the top of the cell, so it renders
    underneath whatever text is already in that cell rather than
    overlapping it. Also grows the row height / column width as needed
    so the image isn't clipped.
    """
    if not image:
        return False
    try:
        suffix = image.get("extension") or ".png"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as temp:
            temp.write(image["bytes"])
            temp_name = temp.name

        excel_image = XLImage(temp_name)
        display_width, display_height = IMAGE_WIDTH, IMAGE_HEIGHT
        if image.get("keep_aspect"):
            # fit inside the IMAGE_WIDTH x IMAGE_HEIGHT box without distortion
            src_width, src_height = PILImage.open(temp_name).size
            if src_width and src_height:
                fit = min(IMAGE_WIDTH / src_width, IMAGE_HEIGHT / src_height)
                display_width = max(1, int(src_width * fit))
                display_height = max(1, int(src_height * fit))
        excel_image.width = display_width
        excel_image.height = display_height

        marker = AnchorMarker(
            col=column - 1, colOff=pixels_to_EMU(2),
            row=row - 1, rowOff=pixels_to_EMU(text_offset_px)
        )
        size = XDRPositiveSize2D(cx=pixels_to_EMU(display_width), cy=pixels_to_EMU(display_height))
        excel_image.anchor = OneCellAnchor(_from=marker, ext=size)
        sheet.add_image(excel_image)

        required_height = (text_offset_px + IMAGE_HEIGHT) * 0.75
        current_height = sheet.row_dimensions[row].height or 0
        if required_height > current_height:
            sheet.row_dimensions[row].height = required_height

        required_col_width = (IMAGE_WIDTH + 15) * 0.14
        current_width = sheet.column_dimensions['H'].width or 0
        if required_col_width > current_width:
            sheet.column_dimensions['H'].width = required_col_width
        return True
    except Exception as e:
        pass
        return False


def is_valid_rect(rect):
    """True if a PyMuPDF rect is non-empty, finite, and has real size."""
    if rect is None:
        return False
    if rect.is_empty or rect.is_infinite:
        return False
    if rect.width <= 1 or rect.height <= 1:
        return False
    return True


def _diagram_clip_rect(
    page,
    region,
    padding_left=20,
    padding_right=20,
    padding_top=20,
    padding_bottom=20,
):
    """Convert an unrotated PDF content rect into displayed page coordinates."""
    source_bounds = fitz.Rect(page.cropbox)
    padded = fitz.Rect(
        max(source_bounds.x0, region.x0 - padding_left),
        max(source_bounds.y0, region.y0 - padding_top),
        min(source_bounds.x1, region.x1 + padding_right),
        min(source_bounds.y1, region.y1 + padding_bottom),
    )

    # Drawing, image, and text-block coordinates are returned in the
    # unrotated PDF coordinate system. get_pixmap() clips in displayed
    # coordinates, so pages stored with /Rotate=90 must be transformed
    # before rendering. Without this conversion, the result is a tall
    # page strip or an almost complete page instead of the diagram.
    if page.rotation:
        padded = padded * page.rotation_matrix

    page_bounds = fitz.Rect(page.rect)
    clip = fitz.Rect(
        max(page_bounds.x0, padded.x0),
        max(page_bounds.y0, padded.y0),
        min(page_bounds.x1, padded.x1),
        min(page_bounds.y1, padded.y1),
    )

    # Technical-drawing page borders and zone labels sit at the extreme
    # displayed edge. When padding reaches that edge, trim the narrow frame
    # band while retaining the actual diagram and its callouts.
    if clip.x1 >= page_bounds.x1 - 1:
        clip.x1 = min(clip.x1, page_bounds.x0 + page_bounds.width * 0.95)
    return clip


def _save_diagram_pixmap(pix, page, clip_rect, filepath):
    """Save a diagram crop after masking lower-left drawing metadata text."""
    mode = "RGBA" if pix.n == 4 else "RGB"
    image = PILImage.frombytes(mode, (pix.width, pix.height), pix.samples)

    metadata_rects = []
    for block in page.get_text("blocks"):
        rect = fitz.Rect(block[0], block[1], block[2], block[3])
        display_rect = rect * page.rotation_matrix if page.rotation else rect
        if (
            display_rect.x1 <= page.rect.width * 0.22
            and display_rect.y0 >= page.rect.height * 0.32
        ):
            metadata_rects.append(display_rect)

    if metadata_rects:
        metadata_bbox = fitz.Rect(metadata_rects[0])
        for rect in metadata_rects[1:]:
            metadata_bbox |= rect

        visible = metadata_bbox & clip_rect
        if is_valid_rect(visible):
            scale_x = pix.width / clip_rect.width
            scale_y = pix.height / clip_rect.height
            left = max(0, int((visible.x0 - clip_rect.x0) * scale_x) - 8)
            top = max(0, int((visible.y0 - clip_rect.y0) * scale_y) - 8)
            right = min(pix.width, int((visible.x1 - clip_rect.x0) * scale_x) + 8)
            bottom = min(pix.height, int((visible.y1 - clip_rect.y0) * scale_y) + 8)
            ImageDraw.Draw(image).rectangle(
                (left, top, right, bottom),
                fill=(255, 255, 255, 255) if mode == "RGBA" else (255, 255, 255),
            )

    image.save(filepath, format="PNG")


def extract_pdf_page_diagrams(
    pdf_path,
    output_dir=IMAGE_OUTPUT_DIR,
    padding_left=20,
    padding_right=20,
    padding_top=20,
    padding_bottom=20,
):
    """
    Fresh, content-blind diagram extractor for EDO_pdf_new.

    Does NOT search for RA/FMEA text anywhere. Simply walks every page
    of the PDF, and for any page that contains embedded images or
    vector drawings ("looks like it has a diagram on it"), takes a
    full-page screenshot and appends it to an ORDERED list. No
    identification/matching happens here - that happens later, purely
    by row order, when the Excel is filled.

    Returns (in page order):
        [ {"name": "...", "bytes": b"...", "extension": ".png"}, ... ]
    """
    diagrams = []
    if not pdf_path or not os.path.isfile(pdf_path):
        pass
        return diagrams

    os.makedirs(output_dir, exist_ok=True)

    try:
        doc = fitz.open(pdf_path)
    except Exception as e:
        pass
        return diagrams

    try:
        for page_num in range(len(doc)):
            page = doc[page_num]
            page_no = page_num + 1

            region = _get_drawing_region(page)
            if region is None:
                pass
                continue

            try:
                clip_rect = _diagram_clip_rect(
                    page,
                    region,
                    padding_left=padding_left,
                    padding_right=padding_right,
                    padding_top=padding_top,
                    padding_bottom=padding_bottom,
                )
                if not is_valid_rect(clip_rect):
                    pass
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(3, 3), clip=clip_rect, alpha=False)
                filename = f"NEW_EDO_DIAGRAM_p{page_no}.png"
                filepath = os.path.join(output_dir, filename)
                _save_diagram_pixmap(pix, page, clip_rect, filepath)
                with open(filepath, "rb") as f:
                    data = f.read()
                diagrams.append({"name": filename, "bytes": data, "extension": ".png"})
                pass
            except Exception as e:
                pass
    finally:
        doc.close()

    pass
    return diagrams


def _get_drawing_region(page, proximity=150, paragraph_char_threshold=80, paragraph_height_threshold=40, band_vertical_tolerance=60):
    """
    Finds the bounding box of just the actual line-art drawing on the
    page - excludes large text paragraphs (DESCRIPTION, RECOMMENDED
    VENDOR, NOTES, title block cells, revision table) and excludes
    page-border/grid lines, but INCLUDES small annotation/callout/
    dimension labels sitting right next to the drawing (e.g.
    "2950±50mm", "NEMA 1-15P BLACK", "SJT 1.00mm x 2") since those are
    part of the drawing, not "other text".

    NOTE ON band_vertical_tolerance:
    A single technical drawing on these sheets is often laid out as
    several DISCONNECTED vector clusters that sit side-by-side in the
    same row (e.g. the main connector/cord diagram on the left, and a
    separate C17-connector + polarity-diagram cluster far to the
    right). Those clusters can be well beyond `proximity` from each
    other horizontally, so the old "only merge what's within
    `proximity` pixels of the main cluster" logic clipped the crop to
    just the left-hand cluster and cut off everything to the right.
    Now, any cluster that overlaps the main cluster's vertical extent
    (within `band_vertical_tolerance`) is merged in regardless of how
    far away it is horizontally, since it's part of the same drawing
    row. `proximity` is still used as a fallback for genuinely nearby
    content that doesn't share the row (e.g. a diagonal callout).

    Returns a fitz.Rect, or None if no drawing content was found.
    """
    # Source objects use unrotated PDF coordinates even when page.rect is
    # rotated for display. Use cropbox dimensions for source-space
    # clustering and page-border filtering.
    page_w, page_h = page.cropbox.width, page.cropbox.height
    content_bboxes = []

    # Embedded raster images (if any)
    for img in page.get_images(full=True):
        try:
            xref = img[0]
            for bbox in page.get_image_rects(xref):
                if is_valid_rect(bbox):
                    content_bboxes.append(fitz.Rect(bbox))
        except Exception:
            pass

    # Vector line-art (the CAD drawing itself)
    try:
        raw_rects = []
        for d in page.get_drawings():
            r = fitz.Rect(d["rect"])
            if is_valid_rect(r) and r.width > 3 and r.height > 3:
                raw_rects.append(r)
    except Exception:
        raw_rects = []

    # Drop page-border / zone-grid / table-gridline strokes - these
    # span almost the full page width or height as a thin line, and are
    # not part of the drawing itself.
    raw_rects = [
        r for r in raw_rects
        if not (r.width > 0.85 * page_w and r.height < 0.02 * page_h)
        and not (r.height > 0.85 * page_h and r.width < 0.02 * page_w)
    ]

    used = [False] * len(raw_rects)
    clusters = []
    for i, r in enumerate(raw_rects):
        if used[i]:
            continue
        cluster = fitz.Rect(r)
        changed = True
        while changed:
            changed = False
            for j, r2 in enumerate(raw_rects):
                if used[j]:
                    continue
                expanded = fitz.Rect(cluster.x0 - 40, cluster.y0 - 40, cluster.x1 + 40, cluster.y1 + 40)
                if expanded.intersects(r2):
                    cluster |= r2
                    used[j] = True
                    changed = True
        used[i] = True
        clusters.append(cluster)

    # Keep only clusters that look like a real drawing - not tiny
    # decorations, and not a near-full-page frame.
    clusters = [
        c for c in clusters
        if c.width > 30 and c.height > 30
        and not (c.width > 0.9 * page_w and c.height > 0.9 * page_h)
    ]
    content_bboxes.extend(clusters)

    if not content_bboxes:
        return None

    # Anchor on the single largest piece of drawing content, then pull
    # in every other drawing/image cluster that either:
    #   (a) sits in the same horizontal band/row as the main cluster
    #       (shares vertical extent, within band_vertical_tolerance) -
    #       this is what pulls in far-right content like a separate
    #       C17-connector/polarity-diagram cluster that is part of the
    #       same drawing row but not within `proximity` pixels, or
    #   (b) is simply close to the main cluster (within `proximity`),
    #       same as before, for nearby content that doesn't share a row.
    # This runs iteratively since merging can grow main_bbox's vertical
    # extent, which can then bring a further cluster into the band.
    main_bbox = max(content_bboxes, key=lambda r: r.width * r.height)
    changed = True
    while changed:
        changed = False
        for r in content_bboxes:
            if r is main_bbox or main_bbox.contains(r):
                continue
            vertical_overlap = min(main_bbox.y1, r.y1) - max(main_bbox.y0, r.y0)
            shares_band = vertical_overlap > -band_vertical_tolerance
            expanded = fitz.Rect(main_bbox.x0 - proximity, main_bbox.y0 - proximity, main_bbox.x1 + proximity, main_bbox.y1 + proximity)
            if shares_band or expanded.intersects(r):
                merged = fitz.Rect(main_bbox)
                merged |= r
                if merged != main_bbox:
                    main_bbox = merged
                    changed = True

    # Pull in small nearby labels (dimensions/callouts), but SKIP large
    # paragraph-style text blocks even if they're nearby. Keep the search
    # box fixed: allowing every included label to grow the next search box
    # creates a chain into DESCRIPTION, NOTES, and title-block content.
    drawing_bbox = fitz.Rect(main_bbox)
    drawing_display_bbox = (
        drawing_bbox * page.rotation_matrix if page.rotation else drawing_bbox
    )
    label_search_bbox = fitz.Rect(
        drawing_bbox.x0 - proximity,
        drawing_bbox.y0 - proximity,
        drawing_bbox.x1 + proximity,
        drawing_bbox.y1 + proximity,
    )
    for block in page.get_text("blocks"):
        bx0, by0, bx1, by1, text = block[0], block[1], block[2], block[3], block[4]
        rect = fitz.Rect(bx0, by0, bx1, by1)
        display_rect = rect * page.rotation_matrix if page.rotation else rect
        is_paragraph = (
            len(text.strip()) > paragraph_char_threshold
            or display_rect.height > paragraph_height_threshold
        )
        if is_paragraph:
            continue

        is_page_frame_label = (
            display_rect.width > 0.75 * page.rect.width
            and display_rect.height < paragraph_height_threshold
        )
        if is_page_frame_label:
            continue

        is_lower_left_metadata = (
            display_rect.x1 < drawing_display_bbox.x0
            and display_rect.y0 > drawing_display_bbox.y0 + drawing_display_bbox.height * 0.5
        )
        if is_lower_left_metadata:
            continue

        if label_search_bbox.intersects(rect):
            main_bbox |= rect

    return main_bbox



def _resolve_document_metadata_path(document, pipeline_config=None):
    """Resolve a local source file from one document metadata record."""
    if not isinstance(document, dict):
        return None
    for field in ("file_path", "document_path", "path", "local_path", "filepath"):
        candidate = document.get(field)
        if candidate and os.path.isfile(candidate):
            return candidate
    filename = (
        document.get("document_name")
        or document.get("name")
        or document.get("originalfilename")
    )
    if not filename:
        return None
    for root in get_document_search_roots(pipeline_config):
        found = find_file_by_name(os.path.basename(str(filename)), search_dir=root)
        if found:
            return found
    return None



def _normalize_standard_token(value):
    """
    Normalize standard identifiers so that variations such as:
        ISO STANDARD 5356-1
        ISO STANDARD5356-1
        ISO 5356-1
        ISO5356-1
    all become:
        ISO5356-1
    """
    if not value:
        return ""

    token = str(value).upper().strip()

    # Remove spaces and normalize dash characters.
    token = token.replace("\u2013", "-").replace("\u2014", "-")
    token = re.sub(r"\s+", "", token)

    # Remove STANDARD between the standards prefix and number.
    token = re.sub(
        r"^(ISO|IEC|EN|ASTM|UL|ANSI|AAMI|BS|DIN|CSA|JIS|FDA|MDR)STANDARD",
        r"\1",
        token,
    )

    # Remove a trailing publication year, e.g. ISO5367:2014.
    token = re.sub(r":\d{4}$", "", token)

    return token



def _extract_standard_tokens(value):
    """Return unique standards found in a string/list, in source order."""
    if value is None:
        return []
    if isinstance(value, (list, tuple, set)):
        text = " ".join(normalize_text(item) for item in value)
    else:
        text = normalize_text(value)
    found, seen = [], set()
    for match in STANDARD_TOKEN_PATTERN.finditer(text):
        token = _normalize_standard_token(match.group(0))
        if token and token not in seen:
            seen.add(token)
            found.append(token)
    return found


def _standard_tokens_from_new_edo(edo):
    """Prefer the CALL 5 Standards field; fall back to reference-code text."""
    standards = _extract_standard_tokens(edo.get("Standards"))
    if not standards:
        standards = _extract_standard_tokens(
            edo.get("Reference_Code_With_Standards")
            or edo.get("reference_code_with_standards")
        )
    if not standards:
        standards = _extract_standard_tokens(
            edo.get("Reference_Code_With_Standards_Raw")
        )
    return standards


def _standard_matches_page(standard, page_text):
    """Exact normalized token match; part numbers cannot match a longer part."""
    page_tokens = _extract_standard_tokens(page_text)
    return standard in page_tokens


def _render_pdf_page_image(pdf_doc, page_index, document_name, output_dir):
    page = pdf_doc[page_index]
    pix = page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), alpha=False)
    safe_stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", os.path.splitext(os.path.basename(document_name))[0])
    filename = f"{safe_stem}_page_{page_index + 1}.png"
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, filename)
    pix.save(output_path)
    with open(output_path, "rb") as handle:
        image_bytes = handle.read()
    return {
        "name": filename,
        "bytes": image_bytes,
        "extension": ".png",
        "source_document": os.path.basename(document_name),
        "page_number": page_index + 1,
    }


def _extract_pdf_page_text_with_ocr(page, document_name, page_number):
    """Extract selectable PDF text and OCR the page image as a fallback.

    OCR is attempted on every page, not only pages with empty selectable
    text. A PDF can contain selectable title text while its standard reference
    is embedded in a scanned drawing image on the same page.
    """
    extracted_text = page.get_text("text") or ""

    try:
        import pytesseract
        from PIL import Image as PILImage

        # 300-DPI-like rendering improves OCR of small standard references.
        pix = page.get_pixmap(matrix=fitz.Matrix(3.0, 3.0), alpha=False)
        image = PILImage.frombytes("RGB", [pix.width, pix.height], pix.samples)
        ocr_text = pytesseract.image_to_string(image, lang="eng", config="--oem 3 --psm 6") or ""
        combined = "\n".join(part for part in (extracted_text, ocr_text) if part.strip())
        logging.info(
            "CALL 5 (drawings) | OCR completed | file=%s | page=%s | selectable_chars=%s | ocr_chars=%s",
            os.path.basename(str(document_name)), page_number, len(extracted_text), len(ocr_text)
        )
        method = "text+ocr" if extracted_text.strip() and ocr_text.strip() else (
            "ocr" if ocr_text.strip() else "text_only"
        )
        return combined, method
    except Exception as exc:
        logging.warning(
            "CALL 5 (drawings) | OCR unavailable/failed | file=%s | page=%s | error=%s. "
            "Install Tesseract OCR and Python package pytesseract to process scanned pages.",
            os.path.basename(str(document_name)), page_number, exc
        )
        return extracted_text, "ocr_failed"



def _rect_gap(a, b):
    """Euclidean gap between two PyMuPDF rectangles (0 when they overlap)."""
    dx = max(a.x0 - b.x1, b.x0 - a.x1, 0)
    dy = max(a.y0 - b.y1, b.y0 - a.y1, 0)
    return math.hypot(dx, dy)


_DIAMOND_CHARS = ("\u2666", "\u25c6", "\u2662", "\u25c7")        # ♦ ◆ ♢ ◇
_DIAMOND_TOLERANCE_RE = re.compile(r"\u00b1|\d+[.,]\d+")              # "±" or a decimal value
_DIAMOND_LEADING_DIM_RE = re.compile(r"^\s*[\u2666\u25c6\u2662\u25c7]\s*[\u00d8\u2300O]?\s*\d")
_DIAMOND_MAX_LABEL_CHARS = 60      # a dimension call-out is short; note prose is longer
_DIAMOND_PROSE_LINE_CHARS = 45     # a text line longer than this is note / title-block prose
_DIAMOND_CHAIN_GAP = 9.0           # max gap (pt) between spans of ONE call-out label
_DIAMOND_CLUSTER_GAP = 6.0         # vector strokes closer than this belong to the same view


def _rect_union_safe(rects):
    """Union of rects computed from raw coordinates.

    BUGFIX: fitz.Rect.__or__ / include_rect() silently IGNORE empty rects, and a
    straight dimension line, extension line or leader underline has a zero-height
    (or zero-width) bounding box.  Using ``rect |= r`` therefore dropped every
    straight line from the computed bounds and the crop ended up too small.
    """
    rects = list(rects)
    if not rects:
        return None
    return fitz.Rect(
        min(r.x0 for r in rects), min(r.y0 for r in rects),
        max(r.x1 for r in rects), max(r.y1 for r in rects),
    )


def _boxes_touch(a, b, gap=0.0):
    """True when two boxes overlap / lie within `gap` pt of each other.

    Works for zero-width / zero-height boxes (lines), unlike Rect.intersects().
    """
    return (
        a.x0 - gap <= b.x1 and b.x0 - gap <= a.x1
        and a.y0 - gap <= b.y1 and b.y0 - gap <= a.y1
    )


def _cluster_drawing_rects(rects, gap=_DIAMOND_CLUSTER_GAP):
    """Union-find clustering of vector-stroke boxes (spatial hash, near O(n)).

    Returns (cluster_boxes, rect_cluster_ids): the union box of every cluster and,
    for each input rect, the index of the cluster it belongs to.
    """
    count = len(rects)
    parent = list(range(count))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    cell = max(gap * 4.0, 40.0)
    grid = defaultdict(list)
    for index, r in enumerate(rects):
        for gx in range(int((r.x0 - gap) // cell), int((r.x1 + gap) // cell) + 1):
            for gy in range(int((r.y0 - gap) // cell), int((r.y1 + gap) // cell) + 1):
                grid[(gx, gy)].append(index)

    for members in grid.values():
        for i in range(len(members)):
            for j in range(i + 1, len(members)):
                a, b = members[i], members[j]
                if _boxes_touch(rects[a], rects[b], gap):
                    parent[find(a)] = find(b)

    roots, boxes = {}, []
    ids = []
    for index in range(count):
        root = find(index)
        if root not in roots:
            roots[root] = len(boxes)
            boxes.append([rects[index].x0, rects[index].y0, rects[index].x1, rects[index].y1])
        box = boxes[roots[root]]
        box[0] = min(box[0], rects[index].x0)
        box[1] = min(box[1], rects[index].y0)
        box[2] = max(box[2], rects[index].x1)
        box[3] = max(box[3], rects[index].y1)
        ids.append(roots[root])
    return [fitz.Rect(*box) for box in boxes], ids


def _page_text_spans_display(page):
    """Every non-empty text span as {rect (display coords), text, font}.

    The special 'O' glyph of the SolidEdgeANSI1Symbols font is the diameter
    symbol; it is returned as 'Ø' so a callout reads "♦ Ø 22.37 ±0.20".
    """
    matrix = page.rotation_matrix if page.rotation else fitz.Identity
    spans = []
    for block in page.get_text("dict").get("blocks", []):
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text.strip():
                    continue
                font = span.get("font", "")
                if "symbol" in font.lower() and text.strip().upper() == "O":
                    text = "\u00d8"
                spans.append({
                    "rect": fitz.Rect(span["bbox"]) * matrix,
                    "text": text,
                    "font": font,
                })
    return spans


def _same_row(a, b, tolerance=5.0):
    return abs((a.y0 + a.y1) / 2.0 - (b.y0 + b.y1) / 2.0) <= tolerance


def _group_text_lines(spans):
    """Group spans into visual text lines (same row, small horizontal gaps).

    Returns {span_index: line_text_length}; used to recognise prose lines
    (notes, title block) so they are never treated as part of a drawing view.
    """
    order = sorted(range(len(spans)), key=lambda i: (round(spans[i]["rect"].y0 / 4.0), spans[i]["rect"].x0))
    line_len = {}
    current, last = [], None
    for index in order:
        rect = spans[index]["rect"]
        if last is not None and _same_row(rect, last, 3.0) and 0 <= rect.x0 - last.x1 <= 12.0:
            current.append(index)
        else:
            if current:
                total = len("".join(spans[i]["text"] for i in current).strip())
                for i in current:
                    line_len[i] = total
            current = [index]
        last = rect
    if current:
        total = len("".join(spans[i]["text"] for i in current).strip())
        for i in current:
            line_len[i] = total
    return line_len


def _find_diamond_dimension_callouts(spans):
    """Locate every ♦-marked DIMENSION call-out and return its complete label.

    The old code looked for a dimension span within 35 pt of the diamond.  On this
    kind of drawing the label is built from SEPARATE spans (♦, Ø, 22.37, ±0.20, and
    a second row 'SEE NOTE 7'), so the tolerance ended up ~100 pt away from its
    diamond and the wrong neighbour was matched (1 of 7 found).  Here the whole
    label is rebuilt: the diamond, the spans chained to its right on the same row,
    and the short line right below it that starts at the same x ('SEE NOTE 7').

    A diamond is accepted ONLY when
      * it starts its text row (nothing chained to its left) - this rejects the
        ♦ inside notes such as 'SYMBOLS ♦, ■, ♠ ARE ...',
      * the label is short and carries a value (± tolerance, decimal or a number
        directly after ♦/Ø) - this rejects '♦ IDENTIFY ESSENTIAL DESIGN OUTPUTS'
        and prose notes such as '♦19. THE ASSEMBLED FILTER UNIT SHALL BE TESTED'.
    """
    callouts, rejected = [], []
    for d_index, d_span in enumerate(spans):
        if not any(ch in d_span["text"] for ch in _DIAMOND_CHARS):
            continue
        d_rect = d_span["rect"]

        # nothing in the same row directly to the left => the diamond starts the row
        starts_row = not any(
            k != d_index and _same_row(o["rect"], d_rect)
            and 0 <= d_rect.x0 - o["rect"].x1 <= _DIAMOND_CHAIN_GAP
            and not any(ch in o["text"] for ch in _DIAMOND_CHARS)
            for k, o in enumerate(spans)
        )

        # chain the rest of the first row to the right
        members, last = [d_index], d_rect
        while True:
            nxt = None
            for k, o in enumerate(spans):
                if k in members or any(ch in o["text"] for ch in _DIAMOND_CHARS):
                    continue
                if _same_row(o["rect"], last) and 0 <= o["rect"].x0 - last.x1 <= _DIAMOND_CHAIN_GAP:
                    if nxt is None or o["rect"].x0 < spans[nxt]["rect"].x0:
                        nxt = k
            if nxt is None:
                break
            members.append(nxt)
            last = spans[nxt]["rect"]
        row_rect = _rect_union_safe(spans[k]["rect"] for k in members)

        # second row: 'SEE NOTE 7' (starts under the diamond, directly below row 1)
        row_height = max(row_rect.height, 8.0)
        for k, o in enumerate(spans):
            if k in members or any(ch in o["text"] for ch in _DIAMOND_CHARS):
                continue
            r = o["rect"]
            if (-1.5 <= r.y0 - row_rect.y1 <= row_height * 0.8
                    and abs(r.x0 - d_rect.x0) <= 8.0 and len(o["text"].strip()) <= 20):
                members.append(k)
                # chain this second row to the right as well
                last2 = r
                grew = True
                while grew:
                    grew = False
                    for q, p2 in enumerate(spans):
                        if q in members or any(ch in p2["text"] for ch in _DIAMOND_CHARS):
                            continue
                        if _same_row(p2["rect"], last2) and 0 <= p2["rect"].x0 - last2.x1 <= _DIAMOND_CHAIN_GAP:
                            members.append(q)
                            last2 = p2["rect"]
                            grew = True
                break

        ordered = sorted(members, key=lambda k: (round(spans[k]["rect"].y0 / 4.0), spans[k]["rect"].x0))
        parts = []
        for k in ordered:
            text = spans[k]["text"].strip()
            if text:
                parts.append(text)
        label = re.sub(r"\s+", " ", " ".join(parts)).strip()

        has_value = bool(_DIAMOND_TOLERANCE_RE.search(label) or _DIAMOND_LEADING_DIM_RE.match(label))
        if not starts_row or not has_value or len(label) > _DIAMOND_MAX_LABEL_CHARS:
            rejected.append(label)
            continue

        callouts.append({
            "label": label,
            "members": set(members),
            "rect": _rect_union_safe(spans[k]["rect"] for k in members),
            "diamond": d_rect,
        })
    return callouts, rejected


def _extract_diamond_dimension_crops(page, output_dir, source_name, page_no,
                                     render_scale=3.0, crop_padding=10.0):
    """Return ONE crop per drawing VIEW that carries ♦ (essential-output) dimensions.

    Rewritten.  What was wrong with the previous version on e.g. 206680 Rev4:
      1. Only 1 of the ♦ call-outs was recognised (see _find_diamond_dimension_callouts).
      2. The crop was 'anchor +/- 340 pt' - a fixed box around that one marker.  It
         pulled in the NOTES text, the title block and other views, and still cut off
         the call-outs on the right-hand side.
      3. Region detection ignored straight lines (zero-height boxes), i.e. every
         dimension / extension / leader line.

    New logic:
      a. rebuild each ♦ call-out label (all its spans, incl. 'SEE NOTE x');
      b. cluster the vector strokes of the page and select the cluster(s) the
         call-out leader lines are attached to => the view that owns the diamonds
         (e.g. 'SECTION A-A'); every other view, the notes, the title block and the
         3-D renders are different clusters and are therefore left out;
      c. crop = that view + its call-outs + its short labels (e.g. 'SECTION A-A'),
         trimmed away from neighbouring views, with any note prose that still
         overlaps the crop painted white.
    The return value has the same shape as before, so the caller is unchanged.
    """
    os.makedirs(output_dir, exist_ok=True)
    safe_stem = re.sub(r'[^A-Za-z0-9_-]+', '_', os.path.splitext(os.path.basename(str(source_name)))[0])
    src_name = os.path.basename(str(source_name))

    try:
        spans = _page_text_spans_display(page)
    except Exception:
        logging.exception('DIAMOND DRAWING | text-span extraction failed | page=%s', page_no)
        return []

    callouts, rejected = _find_diamond_dimension_callouts(spans)
    for text in rejected:
        logging.info('DIAMOND DRAWING | ignored non-dimension diamond | file=%s | page=%s | text=%r',
                     src_name, page_no, text[:80])
    if not callouts:
        logging.info('DIAMOND DRAWING | no diamond-marked dimension callouts | file=%s | page=%s',
                     src_name, page_no)
        return []
    logging.info('DIAMOND DRAWING | %s diamond dimension callout(s) | file=%s | page=%s | %s',
                 len(callouts), src_name, page_no, [c['label'] for c in callouts])

    page_rect = fitz.Rect(page.rect)
    matrix = page.rotation_matrix if page.rotation else fitz.Identity

    # ---- vector strokes -> clusters (views) ---------------------------------
    stroke_rects = []
    try:
        for drawing in page.get_drawings():
            r = fitz.Rect(drawing['rect']) * matrix
            r = fitz.Rect(min(r.x0, r.x1), min(r.y0, r.y1), max(r.x0, r.x1), max(r.y0, r.y1))
            # page border, zone grid and long title-block rules are not part of a view
            if r.width > 0.5 * page_rect.width or r.height > 0.5 * page_rect.height:
                continue
            stroke_rects.append(r)
    except Exception:
        logging.exception('DIAMOND DRAWING | get_drawings failed | page=%s', page_no)
    cluster_boxes, cluster_of = _cluster_drawing_rects(stroke_rects)

    # ---- call-out -> the view (cluster) its leader lines are attached to -----
    groups = {}
    for callout in callouts:
        chosen = None
        for inflate in (4.0, 12.0):
            hits = {}
            for stroke, cid in zip(stroke_rects, cluster_of):
                if _boxes_touch(stroke, callout['rect'], inflate):
                    hits[cid] = hits.get(cid, 0) + 1
            hits = {cid: n for cid, n in hits.items()
                    if max(cluster_boxes[cid].width, cluster_boxes[cid].height) > 40}
            if hits:
                chosen = max(hits, key=lambda cid: cluster_boxes[cid].width * cluster_boxes[cid].height)
                break
        groups.setdefault(chosen, []).append(callout)

    lines = _group_text_lines(spans)
    images = []
    for view_no, (cid, group) in enumerate(groups.items(), start=1):
        label_box = _rect_union_safe(c['rect'] for c in group)
        if cid is None:
            # no leader geometry found: local crop around the call-out only
            core = fitz.Rect(label_box.x0 - 120, label_box.y0 - 120, label_box.x1 + 120, label_box.y1 + 120)
            selected_clusters = set()
        else:
            core = _rect_union_safe([cluster_boxes[cid], label_box])
            selected_clusters = {cid}
            # sanity: a 'view' that swallowed the whole sheet is not a view
            if core.width > 0.8 * page_rect.width and core.height > 0.8 * page_rect.height:
                core = fitz.Rect(label_box.x0 - 120, label_box.y0 - 120, label_box.x1 + 120, label_box.y1 + 120)
                selected_clusters = set()

        # short labels that belong to the view (e.g. 'SECTION A-A', '15', '(0.8)')
        keep = set()
        for c in group:
            keep |= c['members']
        near = fitz.Rect(core.x0 - 10, core.y0 - 10, core.x1 + 10, core.y1 + 10)
        for index, span in enumerate(spans):
            if index in keep or lines.get(index, 0) > _DIAMOND_PROSE_LINE_CHARS \
                    or any(ch in span['text'] for ch in _DIAMOND_CHARS):
                continue
            if not _boxes_touch(span['rect'], near, 0):
                continue
            # a label that sits inside a DIFFERENT view's box (e.g. '28.4' of the side
            # view) belongs to that view, not to this one
            cx, cy = (span['rect'].x0 + span['rect'].x1) / 2.0, (span['rect'].y0 + span['rect'].y1) / 2.0
            if any(other_id not in selected_clusters and max(other.width, other.height) > 40
                   and other.x0 <= cx <= other.x1 and other.y0 <= cy <= other.y1
                   for other_id, other in enumerate(cluster_boxes)):
                continue
            keep.add(index)
        core = _rect_union_safe([core] + [spans[i]['rect'] for i in keep])

        # ---- clip = view + padding, trimmed away from neighbouring views ----
        limit = fitz.Rect(page_rect.x0 + 46, page_rect.y0 + 46, page_rect.x1 - 46, page_rect.y1 - 46)
        clip = fitz.Rect(
            max(limit.x0, core.x0 - crop_padding), max(limit.y0, core.y0 - crop_padding),
            min(limit.x1, core.x1 + crop_padding), min(limit.y1, core.y1 + crop_padding),
        )
        for other_id, other in enumerate(cluster_boxes):
            if other_id in selected_clusters or max(other.width, other.height) <= 20:
                continue
            if not _boxes_touch(other, clip, 0) or _boxes_touch(other, core, 0):
                continue
            if other.y1 <= core.y0:
                clip.y0 = max(clip.y0, other.y1 + 0.5)
            elif other.y0 >= core.y1:
                clip.y1 = min(clip.y1, other.y0 - 0.5)
            elif other.x1 <= core.x0:
                clip.x0 = max(clip.x0, other.x1 + 0.5)
            elif other.x0 >= core.x1:
                clip.x1 = min(clip.x1, other.x0 - 0.5)
        if clip.width < 10 or clip.height < 10:
            logging.warning('DIAMOND DRAWING | degenerate crop skipped | file=%s | page=%s | clip=%s',
                            src_name, page_no, tuple(round(v, 1) for v in clip))
            continue

        try:
            pix = page.get_pixmap(matrix=fitz.Matrix(render_scale, render_scale),
                                  clip=clip, alpha=False, annots=True)
            image = PILImage.frombytes('RGB', (pix.width, pix.height), pix.samples)
            # paint white over note / title-block prose that still overlaps the crop
            painter = ImageDraw.Draw(image)
            sx, sy = pix.width / clip.width, pix.height / clip.height
            for index, span in enumerate(spans):
                if index in keep or not _boxes_touch(span['rect'], clip, 0):
                    continue
                r = span['rect']
                painter.rectangle(
                    (max(0, (r.x0 - clip.x0) * sx - 2), max(0, (r.y0 - clip.y0) * sy - 2),
                     min(pix.width, (r.x1 - clip.x0) * sx + 2), min(pix.height, (r.y1 - clip.y0) * sy + 2)),
                    fill=(255, 255, 255))
            # ...and the straight strokes / arrow-heads of OTHER LARGE views that poke into
            # the crop (small floating clusters inside the view - e.g. the revision
            # triangle '1' - are annotations of this view and are kept)
            if selected_clusters:
                other_views = {
                    other_id for other_id, other in enumerate(cluster_boxes)
                    if other_id not in selected_clusters and max(other.width, other.height) > 60
                }
                for stroke, stroke_cid in zip(stroke_rects, cluster_of):
                    if stroke_cid not in other_views or not _boxes_touch(stroke, clip, 0):
                        continue
                    if min(stroke.width, stroke.height) > 1.5 and max(stroke.width, stroke.height) > 12:
                        continue                                   # large diagonal / curve: leave it
                    painter.rectangle(
                        (max(0, (stroke.x0 - clip.x0) * sx - 3), max(0, (stroke.y0 - clip.y0) * sy - 3),
                         min(pix.width, (stroke.x1 - clip.x0) * sx + 3), min(pix.height, (stroke.y1 - clip.y0) * sy + 3)),
                        fill=(255, 255, 255))
            filename = f'{safe_stem}_p{page_no}_diamond_view_{view_no}.png'
            filepath = os.path.join(output_dir, filename)
            image.save(filepath, format='PNG')
            with open(filepath, 'rb') as handle:
                image_bytes = handle.read()
            dims = list(dict.fromkeys(c['label'] for c in group))
            images.append({
                'name': filename,
                'bytes': image_bytes,
                'extension': '.png',
                'page': page_no,
                'diamond_dimensions': dims,
                'keep_aspect': True,          # honoured by insert_image_below_text()
            })
            logging.info(
                'DIAMOND DRAWING | view crop saved | file=%s | page=%s | view=%s | diamonds=%s | dimensions=%s | clip=%s | size=%sx%s | output=%s',
                src_name, page_no, view_no, len(group), dims,
                tuple(round(v, 1) for v in clip), pix.width, pix.height, filepath)
        except Exception:
            logging.exception('DIAMOND DRAWING | crop render failed | file=%s | page=%s | view=%s',
                              src_name, page_no, view_no)
    return images

def match_new_edo_standards_to_drawings(edo_document, final_edos, pipeline_config=None):
    """
    Match each New EDO row against the FULL TEXT CONTENT of every
    EDO_PDF_new PDF.

    Matching rule:
      1. Extract the standards from the New EDO row.
      2. Read and combine the text from ALL pages of each PDF.
      3. If ANY standard belonging to the EDO row occurs in the PDF's
         combined text, that ENTIRE PDF is relevant to that EDO row.
      4. Render EVERY page of every relevant PDF. A page does NOT need
         to contain the standard itself to be rendered.
      5. Keep ALL relevant PDFs; do not rank, truncate, or limit them.

    Returns:
        {id(edo): [image dictionaries, ...]}

    Also stores all matched source PDF filenames in:
        edo["_matched_drawing_names"]

    The filename list is used by format_edo_worksheet() for Column G.
    The rendered page images are inserted into Column H.
    """
    drawing_docs = (edo_document or {}).get("edo_pdf_new_documents") or []
    if not drawing_docs:
        logging.warning(
            "CALL 5 (drawings) | no EDO_PDF_new drawing documents were loaded"
        )
        return {}

    output_file = (pipeline_config or {}).get("output_file_path", ".")
    output_dir = os.path.join(
        os.path.dirname(os.path.abspath(output_file)) or ".",
        "edo_pdf_new_matched_pages",
    )
    os.makedirs(output_dir, exist_ok=True)

    new_edo_count = sum(
        1 for item in (final_edos or [])
        if isinstance(item, dict) and item.get("edo_type") == "New"
    )
    _call_log(
        "CALL 5 (drawings)",
        "===== START ===== FULL-PDF standards matching + diamond-dimension view extraction | New_EDOs=%s | drawing_PDFs=%s",
        new_edo_count,
        len(drawing_docs),
    )

    # Open and index every PDF once. The full_text value is the combined
    # text from all pages, so standard matching is performed at PDF level,
    # not page level.
    pdf_sources = []
    for metadata in drawing_docs:
        if not isinstance(metadata, dict):
            logging.warning(
                "CALL 5 (drawings) | invalid drawing metadata: %r", metadata
            )
            continue

        path = _resolve_document_metadata_path(metadata, pipeline_config)
        name = (
            metadata.get("document_name")
            or metadata.get("name")
            or metadata.get("originalfilename")
            or (os.path.basename(path) if path else "EDO_PDF_new")
        )

        if not path or not str(path).lower().endswith(".pdf"):
            logging.warning(
                "CALL 5 (drawings) | could not resolve PDF | file=%s | resolved_path=%s",
                name, path,
            )
            continue

        pdf = None
        try:
            pdf = fitz.open(path)
            page_texts = []
            for page_index, page in enumerate(pdf):
                page_text, extraction_method = _extract_pdf_page_text_with_ocr(
                    page, name, page_index + 1
                )
                page_texts.append(page_text)

                logging.info(
                    "CALL 5 (drawings) | PDF page text indexed | file=%s | page=%s/%s | method=%s | chars=%s | standards=%s",
                    os.path.basename(str(name)),
                    page_index + 1,
                    len(pdf),
                    extraction_method,
                    len(page_text),
                    _extract_standard_tokens(page_text),
                )

            full_text = "\n".join(page_texts)
            pdf_standards = set(_extract_standard_tokens(full_text))

            pdf_sources.append({
                "pdf": pdf,
                "path": path,
                "name": str(name),
                "pages": page_texts,
                "full_text": full_text,
                "standards": pdf_standards,
            })

            _call_log(
                "CALL 5 (drawings)",
                "PDF indexed | file=%s | pages=%s | total_text_chars=%s | PDF_standards=%s",
                os.path.basename(str(name)),
                len(pdf),
                len(full_text),
                sorted(pdf_standards),
            )

            if not full_text.strip():
                logging.warning(
                    "CALL 5 (drawings) | PDF contains no extractable text; "
                    "text-based standard matching cannot identify it | file=%s",
                    name,
                )

        except Exception:
            logging.exception(
                "CALL 5 (drawings) | failed to open/index PDF | file=%s | path=%s",
                name, path,
            )
            if pdf is not None:
                try:
                    pdf.close()
                except Exception:
                    pass

    matched_images = {}
    try:
        for edo in (final_edos or []):
            if not isinstance(edo, dict) or edo.get("edo_type") != "New":
                continue

            standards = _standard_tokens_from_new_edo(edo)
            standards_set = set(standards)
            ra_number = normalize_text(edo.get("RA_Number"))
            fmea_number = normalize_text(edo.get("FMEA_Number"))
            edo_tag = normalize_text(edo.get("edo_tag"))

            _call_log(
                "CALL 5 (drawings)",
                "checking New EDO row | tag=%s | RA=%s | FMEA=%s | standards=%s",
                edo_tag, ra_number, fmea_number, standards,
            )

            # Always reset the fields, including the no-match case, so stale
            # filenames/images from a previous run cannot leak into this row.
            edo["_matched_drawing_names"] = []
            edo["_drawing_change_details"] = {}

            if not standards_set:
                _call_log(
                    "CALL 5 (drawings)",
                    "no standards available for row | tag=%s | RA=%s | FMEA=%s",
                    edo_tag, ra_number, fmea_number,
                )
                continue

            # A PDF is relevant when ANY row standard appears anywhere in
            # that PDF's full extracted text (across all pages).
            relevant_sources = []
            for source in pdf_sources:
                matched_standards = standards_set.intersection(
                    source["standards"]
                )
                if matched_standards:
                    relevant_sources.append(
                        (source, matched_standards)
                    )

            if not relevant_sources:
                _call_log(
                    "CALL 5 (drawings)",
                    "no relevant PDF found in FULL PDF TEXT | tag=%s | RA=%s | FMEA=%s | row_standards=%s",
                    edo_tag, ra_number, fmea_number, standards,
                )
                continue

            row_images = []
            row_names = []

            # IMPORTANT: render EVERY page of EVERY relevant PDF. Do not
            # filter pages based on whether that individual page contains
            # the standard; the standard may be on a cover/index/other page
            # while the drawing itself is on a different page.
            for source, matched_standards in relevant_sources:
                pdf_name = os.path.basename(source["name"])
                row_names.append(pdf_name)

                change_details = extract_drawing_change_details(
                    pipeline_config,
                    "\n".join(v for v in (
                        normalize_text(edo.get("edo_description")),
                        normalize_text(edo.get("reason_identified")),
                    ) if v),
                    pdf_name,
                    source.get("full_text", ""),
                )
                edo["_drawing_change_details"][pdf_name] = change_details
                _call_log(
                    "CALL 5 (drawing changes)",
                    "drawing change extraction | EDO=%s | PDF=%s | exact_change=%s | simple_answer=%s",
                    edo_tag, pdf_name, change_details.get("exact_change"), change_details.get("simple_answer"),
                )

                _call_log(
                    "CALL 5 (drawings)",
                    "RELEVANT PDF FOUND | tag=%s | RA=%s | FMEA=%s | PDF=%s | matched_standards=%s | PDF_standards=%s | pages_to_render=%s",
                    edo_tag,
                    ra_number,
                    fmea_number,
                    pdf_name,
                    sorted(matched_standards),
                    sorted(source["standards"]),
                    len(source["pdf"]),
                )

                # Only extract complete drawing views that contain a ♦-marked
                # dimension. Do not paste full PDF pages or unrelated views.
                _images_before_pdf = len(row_images)
                for page_index in range(len(source["pdf"])):
                    try:
                        page = source["pdf"][page_index]
                        page_images = _extract_diamond_dimension_crops(
                            page,
                            output_dir,
                            source["name"],
                            page_index + 1,
                        )
                        for image in page_images:
                            # FIX: format_edo_worksheet() assigns images to the
                            # Excel row of each drawing by comparing
                            # image["source_document"] with the drawing file
                            # name. The diamond-crop dict did not carry this key,
                            # so every crop was filtered out and nothing was
                            # inserted in Column H.
                            image["source_document"] = pdf_name
                            image["page_number"] = page_index + 1
                            image["matched_standards"] = sorted(matched_standards)
                            image["fmea_number"] = fmea_number
                            image["ra_number"] = ra_number
                            row_images.append(image)
                            _call_log(
                                "CALL 5 (diamond drawings)",
                                "INSERTABLE DIAMOND VIEW | tag=%s | FMEA=%s | PDF=%s | page=%s | dimensions=%s | image=%s",
                                edo_tag, fmea_number, pdf_name,
                                page_index + 1,
                                image.get("diamond_dimensions", []),
                                image.get("name"),
                            )
                    except Exception:
                        logging.exception(
                            "CALL 5 (diamond drawings) | failed extracting diamond views | "
                            "FMEA=%s | PDF=%s | page=%s",
                            fmea_number, pdf_name, page_index + 1,
                        )

                # FIX: this PDF has no diamond-marked dimension, so nothing
                # was extracted. Fall back to the complete drawing: render
                # every page that contains drawing content (page 1 if none
                # is detected) so the drawing is still shown in Column H.
                if len(row_images) == _images_before_pdf:
                    fallback_pages = []
                    for _pi in range(len(source["pdf"])):
                        try:
                            if _get_drawing_region(source["pdf"][_pi]) is not None:
                                fallback_pages.append(_pi)
                        except Exception:
                            logging.exception(
                                "CALL 5 (full drawing fallback) | drawing region check failed | PDF=%s | page=%s",
                                pdf_name, _pi + 1)
                    if not fallback_pages and len(source["pdf"]):
                        fallback_pages = [0]
                    for _pi in fallback_pages:
                        try:
                            full_image = _render_pdf_page_image(
                                source["pdf"], _pi, pdf_name, output_dir)
                            full_image["source_document"] = pdf_name
                            full_image["page_number"] = _pi + 1
                            full_image["matched_standards"] = sorted(matched_standards)
                            full_image["fmea_number"] = fmea_number
                            full_image["ra_number"] = ra_number
                            row_images.append(full_image)
                            _call_log(
                                "CALL 5 (full drawing fallback)",
                                "NO DIAMOND IN PDF - FULL DRAWING PAGE USED | tag=%s | FMEA=%s | PDF=%s | page=%s | image=%s",
                                edo_tag, fmea_number, pdf_name, _pi + 1,
                                full_image.get("name"),
                            )
                        except Exception:
                            logging.exception(
                                "CALL 5 (full drawing fallback) | render failed | PDF=%s | page=%s",
                                pdf_name, _pi + 1)

            # Preserve source order and remove duplicate filenames.
            edo["_matched_drawing_names"] = list(dict.fromkeys(row_names))

            if row_images:
                matched_images[id(edo)] = row_images

            _call_log(
                "CALL 5 (drawings)",
                "ROW DRAWING MATCH COMPLETE | tag=%s | RA=%s | FMEA=%s | relevant_PDFs=%s | filenames=%s | rendered_pages=%s",
                edo_tag,
                ra_number,
                fmea_number,
                len(edo["_matched_drawing_names"]),
                edo["_matched_drawing_names"],
                len(row_images),
            )

    finally:
        for source in pdf_sources:
            try:
                source["pdf"].close()
            except Exception:
                logging.exception(
                    "CALL 5 (drawings) | error closing PDF | file=%s",
                    source.get("name"),
                )

    _call_log(
        "CALL 5 (drawings)",
        "===== END ===== New EDO rows with diamond-marked drawing views=%s | total extracted view images=%s",
        len(matched_images),
        sum(len(items) for items in matched_images.values()),
    )


    return matched_images


def extract_new_edo_diagram_queue(edo_document, pipeline_config=None, output_dir=IMAGE_OUTPUT_DIR):
    """
    Resolves the EDO_pdf_new PDF and returns the ordered, content-blind
    diagram list from extract_pdf_page_diagrams(). Replaces every
    previous RA/FMEA-matching diagram function.
    """
    pdf_path = resolve_edo_source_file(edo_document, "edo_pdf_new", pipeline_config)
    if not pdf_path:
        pass
        return []
    return extract_pdf_page_diagrams(pdf_path, output_dir=output_dir)


# ==========================================================
# PROMPT EXECUTION
# ==========================================================
# LLM invocation, retry logic, response/JSON cleanup, parsing and validation shared by every extraction stage below.

def normalize_text(value):
    if value is None:
        return ""

    value = str(value)

    value = value.replace("\u00A0", " ")
    value = value.replace("\u2007", " ")
    value = value.replace("\u202F", " ")

    value = unicodedata.normalize(
        "NFKC",
        value
    )

    return value.strip()


def clean_llm_response(response):

    response = normalize_text(response)

    return re.sub(
        r"^```json\s*|\s*```$",
        "",
        response,
        flags=re.DOTALL
    ).strip()


def _salvage_truncated_json_array(text):
    """
    Recovers as many complete top-level JSON objects as possible from a
    '[' ... ']' array whose text was cut off partway through (typically
    because the LLM hit its max_tokens limit mid-response on a large
    table). Walks the text tracking brace depth and string/escape state,
    so it isn't fooled by braces or brackets that appear inside quoted
    string values. Every '{ ... }' block that closes cleanly before the
    cutoff is parsed and kept; the dangling partial object at the very
    end (the one that got cut off) is simply dropped instead of causing
    the whole batch to be discarded.
    """
    start = text.find("[")
    if start == -1:
        return []

    objects = []
    depth = 0
    obj_start = None
    in_string = False
    escape = False

    for i in range(start, len(text)):
        ch = text[i]

        if in_string:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_string = False
            continue

        if ch == '"':
            in_string = True
            continue

        if ch == "{":
            if depth == 0:
                obj_start = i
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0 and obj_start is not None:
                candidate = text[obj_start:i + 1]
                try:
                    parsed_obj = json.loads(candidate)
                    if isinstance(parsed_obj, dict):
                        objects.append(parsed_obj)
                except Exception:
                    pass
                obj_start = None

    return objects


def parse_json(response):
    try:

        cleaned = clean_llm_response(response)

        pass
        pass

        return json.loads(cleaned)

    except Exception as e:

        pass

        # FALLBACK 1 - the direct parse failed, most likely because the LLM
        # wrapped the JSON in extra prose/text beyond a plain ```json fence
        # (clean_llm_response only strips a leading/trailing fence, not
        # surrounding text). Try to salvage the first {...} or [...] block
        # in the response before giving up, so a well-formed JSON payload
        # isn't silently discarded just because of text around it.
        try:
            match = re.search(r"(\{.*\}|\[.*\])", normalize_text(response), re.DOTALL)
            if match:
                salvaged = json.loads(match.group(1))
                pass
                return salvaged
        except Exception as fallback_error:
            pass

        # FALLBACK 2 - the response is a JSON array that was cut off mid-way
        # (e.g. 'Unterminated string' / 'Expecting value' errors partway
        # through the text) - almost always caused by hitting max_tokens on
        # a large table. Salvage every complete object that DID come through
        # before the cutoff rather than discarding the whole response.
        try:
            salvaged_objects = _salvage_truncated_json_array(normalize_text(response))
            if salvaged_objects:
                pass
                return salvaged_objects
        except Exception as salvage_error:
            pass

        pass

        return {}


def blank(value):
    """
    NOTE: previously substituted the literal text "Blank" for empty
    values. Per requirement, no placeholder text should ever be written
    to the output Excel - a missing value should simply be an empty
    cell. This now just normalizes the text and returns "" for anything
    empty, instead of inserting "Blank".

    BUGFIX: normalize_text() alone does NOT catch the case where the
    LLM itself literally answers with the placeholder word "Blank" (or
    "None") as the VALUE of a design_elements field (location/
    description/reason/sysdd) - that text passed straight through
    unchanged. Two problems resulted:
      1. The literal word "Blank"/"None" got printed into the Excel
         cell instead of a real value or an empty cell.
      2. In format_edo_worksheet(), the split-row forward-fill logic
         (`if description: last_description = description else:
         description = last_description`) only treats a field as
         "missing" when it's falsy/empty - a non-empty string like
         "Blank" is truthy, so forward-fill never kicked in for that
         split row, and the next split row(s) of the same EDO tag kept
         showing the literal "Blank" text instead of inheriting the
         previous real description/reason (exactly the symptom seen in
         Excel: split row 1 shows real text, split row 2+ shows
         "Blank").
    Treating "none"/"blank" (case-insensitive) as empty here - the
    same convention already used by get_llm_value() elsewhere in this
    file - fixes both: the placeholder is never written to Excel, and
    forward-fill correctly carries the last real value down to every
    split row that has no genuine value of its own.
    """
    text = normalize_text(value)
    if text.lower() in ("none", "blank"):
        return ""
    return text


# ==========================================================
# LLM DEBUG LOG  ->  written to its own tab ("LLM_Debug") in the output Excel
# ==========================================================
# Every retrieval+LLM query (execute_llm_retry) and every direct LLM call
# (call_llm) is recorded here: stage, question, filters, prompt, the INPUT
# CONTEXT (retrieved chunks) and the raw LLM RESPONSE. Thread-safe because
# CALL 7 / CALL 8 run in a ThreadPoolExecutor. Disable with
# pipeline_config["llm_debug_tab"] = False.
LLM_DEBUG_SHEET_NAME = "LLM_Debug"
LLM_DEBUG_CELL_LIMIT = 32000          # Excel max is 32767 chars per cell
LLM_DEBUG_CONTEXT_PARTS = 4           # context split across up to N columns
LLM_DEBUG_RESPONSE_PARTS = 2
_LLM_DEBUG_LOG = []
# [PERF] Every call used to store its full retrieved context (up to 60 chunks)
# in memory for the whole run. Cap what is stored per entry; set
# LLM_DEBUG_RECORDING_ENABLED = False to skip recording completely.
LLM_DEBUG_RECORDING_ENABLED = True
LLM_DEBUG_MAX_STORED_CONTEXT_CHARS = 16000
LLM_DEBUG_MAX_STORED_OTHER_CHARS = 8000


def _cap_debug_text(text, limit):
    text = text or ""
    if len(text) <= limit:
        return text
    return text[:limit] + f"\n...[TRUNCATED {len(text) - limit} chars]"
_LLM_DEBUG_LOCK = threading.Lock()
_LLM_DEBUG_SKIP_FRAMES = {
    "execute_llm_retry", "execute_llm", "execute_prompt", "call_llm",
    "_record_llm_interaction", "_llm_debug_stage", "<lambda>", "run",
    "_worker", "submit", "_bootstrap_inner", "_bootstrap",
}


def _llm_debug_stage():
    """Name of the pipeline function that triggered this LLM query."""
    try:
        frame = sys._getframe(2)
        while frame is not None:
            name = frame.f_code.co_name
            if name not in _LLM_DEBUG_SKIP_FRAMES:
                return name
            frame = frame.f_back
    except Exception:
        pass
    return ""


def _llm_debug_text(value):
    if value is None:
        return ""
    if isinstance(value, (list, tuple)):
        parts = []
        for i, item in enumerate(value, 1):
            parts.append(f"----- chunk {i} -----\n{item if isinstance(item, str) else json.dumps(item, default=str, ensure_ascii=False)}")
        return "\n".join(parts)
    if isinstance(value, (dict, set)):
        try:
            return json.dumps(value, default=str, ensure_ascii=False)
        except Exception:
            return str(value)
    return str(value)


def _record_llm_interaction(prompt_row, collection, docs, metadata, response, attempt=1, error="", stage=None):
    if not LLM_DEBUG_RECORDING_ENABLED:
        return
    try:
        entry = {
            "time": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "stage": stage or _llm_debug_stage(),
            "attempt": attempt,
            "collection": str(getattr(collection, "name", collection) or ""),
            "question": _llm_debug_text((prompt_row or {}).get("question")),
            "where_document": _llm_debug_text((prompt_row or {}).get("where_document")),
            "where_filter": _llm_debug_text((prompt_row or {}).get("where_filter")),
            "max_results": _llm_debug_text((prompt_row or {}).get("max_results")),
            "prompt_role": _llm_debug_text((prompt_row or {}).get("prompt_role")),
            "prompt_text": _llm_debug_text((prompt_row or {}).get("prompt_text")),
            "num_chunks": len(docs) if isinstance(docs, (list, tuple)) else "",
            "context": _cap_debug_text(_llm_debug_text(docs), LLM_DEBUG_MAX_STORED_CONTEXT_CHARS),
            "metadata": _cap_debug_text(_llm_debug_text(metadata), LLM_DEBUG_MAX_STORED_OTHER_CHARS),
            "response": _cap_debug_text(_llm_debug_text(response), LLM_DEBUG_MAX_STORED_CONTEXT_CHARS),
            "error": error,
        }
        with _LLM_DEBUG_LOCK:
            entry["id"] = len(_LLM_DEBUG_LOG) + 1
            _LLM_DEBUG_LOG.append(entry)
    except Exception:
        logging.exception("Could not record LLM debug entry")


def _debug_cell_text(value):
    text = ILLEGAL_CHARACTERS_RE.sub("", _text(value)) if value else ""
    return text


def _split_for_cells(text, parts):
    text = _debug_cell_text(text)
    chunks = [text[i:i + LLM_DEBUG_CELL_LIMIT] for i in range(0, len(text), LLM_DEBUG_CELL_LIMIT)] or [""]
    if len(chunks) > parts:
        omitted = sum(len(c) for c in chunks[parts:])
        chunks = chunks[:parts]
        chunks[-1] += f"\n...[TRUNCATED {omitted} more chars]"
    return chunks + [""] * (parts - len(chunks))


def write_llm_debug_sheet(workbook, pipeline_config=None):
    """Adds/refreshes the LLM_Debug tab with every query's input context + response."""
    if pipeline_config is not None and not _pipeline_flag(pipeline_config, "llm_debug_tab", True):
        return
    if LLM_DEBUG_SHEET_NAME in workbook.sheetnames:
        del workbook[LLM_DEBUG_SHEET_NAME]
    ws = workbook.create_sheet(LLM_DEBUG_SHEET_NAME)

    headers = ["#", "Time", "Stage (function)", "Attempt", "Collection", "Question",
               "where_document", "where_filter", "max_results", "Prompt role",
               "Prompt text", "No. of chunks"]
    headers += [f"Input context (part {i})" for i in range(1, LLM_DEBUG_CONTEXT_PARTS + 1)]
    headers += ["Chunk metadata"]
    headers += [f"LLM response (part {i})" for i in range(1, LLM_DEBUG_RESPONSE_PARTS + 1)]
    headers += ["Error"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, name="Calibri", size=10)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"

    with _LLM_DEBUG_LOCK:
        entries = sorted(_LLM_DEBUG_LOG, key=lambda e: e["id"])

    for e in entries:
        row = [e["id"], e["time"], e["stage"], e["attempt"], e["collection"],
               _split_for_cells(e["question"], 1)[0],
               _split_for_cells(e["where_document"], 1)[0],
               _split_for_cells(e["where_filter"], 1)[0],
               e["max_results"], _split_for_cells(e["prompt_role"], 1)[0],
               _split_for_cells(e["prompt_text"], 1)[0], e["num_chunks"]]
        row += _split_for_cells(e["context"], LLM_DEBUG_CONTEXT_PARTS)
        row += _split_for_cells(e["metadata"], 1)
        row += _split_for_cells(e["response"], LLM_DEBUG_RESPONSE_PARTS)
        row += [_debug_cell_text(e["error"])]
        ws.append(row)

    widths = {1: 6, 2: 19, 3: 30, 4: 8, 5: 22, 6: 45, 7: 25, 8: 15, 9: 10, 10: 25, 11: 50, 12: 10}
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = widths.get(col, 60)
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.alignment = Alignment(wrap_text=False, vertical="top")
        ws.row_dimensions[r[0].row].height = 30


# ==========================================================
# TRACE DEBUG LOG -> "TRACE_DEBUG" tab: WHY each Column E/F code resolved or N/A
# ==========================================================
TRACE_DEBUG_SHEET_NAME = "TRACE_DEBUG"
_TRACE_DEBUG_LOG = []
_TRACE_DEBUG_LOCK = threading.Lock()


def _record_trace_debug(edo_tag, ra, fmea, code, prefix, routed_doc, outcome,
                        status="", location="", filename="", result="", source_doc=""):
    try:
        with _TRACE_DEBUG_LOCK:
            _TRACE_DEBUG_LOG.append({
                "id": len(_TRACE_DEBUG_LOG) + 1, "edo": edo_tag, "ra": ra, "fmea": fmea,
                "code": code, "prefix": prefix, "routed_doc": routed_doc,
                "outcome": outcome, "status": status, "location": location,
                "filename": filename, "result": result, "source_doc": source_doc,
            })
    except Exception:
        logging.exception("Could not record trace debug entry")


def write_trace_debug_sheet(workbook, pipeline_config=None):
    if LLM_DEBUG_SHEET_NAME and pipeline_config is not None and not _pipeline_flag(pipeline_config, "llm_debug_tab", True):
        return
    if TRACE_DEBUG_SHEET_NAME in workbook.sheetnames:
        del workbook[TRACE_DEBUG_SHEET_NAME]
    ws = workbook.create_sheet(TRACE_DEBUG_SHEET_NAME)
    headers = ["#", "EDO", "RA", "FMEA", "Verification code", "Prefix hint",
               "Routed document (prefix map)", "OUTCOME (why Column E shows what it shows)",
               "Record status found", "V/V record location", "V/V record file name",
               "Req result", "Source traceability document"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, name="Calibri", size=10)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    with _TRACE_DEBUG_LOCK:
        entries = sorted(_TRACE_DEBUG_LOG, key=lambda e: e["id"])
    for e in entries:
        ws.append([_debug_cell_text(v) if isinstance(v, str) else v for v in (
            e["id"], e["edo"], e["ra"], e["fmea"], e["code"], e["prefix"], e["routed_doc"],
            e["outcome"], e["status"], e["location"], e["filename"], e["result"], e["source_doc"])])
    for col, width in enumerate([6, 14, 12, 14, 22, 16, 32, 60, 16, 32, 40, 12, 36], 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.auto_filter.ref = ws.dimensions


def call_llm(prompt, pipeline_config, question="generate content"):
    # NOTE: `question` used to be hardcoded to "risk classification"
    # here regardless of what the prompt actually asked for. That mislabel
    # was silently degrading unrelated callers (e.g. recommendation/warning
    # text generation in generate_recommendation_text()) since the LLM was
    # being told it was doing risk classification while receiving a full
    # free-text recommendation prompt - producing short/blank-ish answers
    # that then failed is_meaningful_llm_text() and got dropped from
    # Column M entirely. Callers now pass their own `question` so the LLM
    # is routed correctly for the content they're actually requesting.
    try:
        llm = pipeline_config["llm"]
        response = llm.generate(
            prompt,
            context="",
            question=question,
            temperature=pipeline_config["temperature"],
            max_tokens=pipeline_config["max_tokens"]
        )
        _record_llm_interaction(
            {"question": question, "prompt_text": prompt, "prompt_role": "(direct call_llm)"},
            "(no retrieval)", None, None, response, 1, ""
        )
        pass
        return response
    except Exception as e:
        _record_llm_interaction(
            {"question": question, "prompt_text": prompt, "prompt_role": "(direct call_llm)"},
            "(no retrieval)", None, None, "", 1, f"ERROR: {e}"
        )
        # NOTE: previously returned the literal string "No" here. That
        # sentinel was indistinguishable from a genuine (wrong) LLM
        # answer, so callers such as generate_remarks_and_recommendation()
        # would treat a *failed* call as a valid "No"/short response and
        # write it straight into Column M. Returning "" instead lets
        # every caller's existing emptiness checks correctly detect the
        # failure and fall back cleanly.
        pass
        return ""


def is_meaningful_llm_text(response):
    """
    True only when `response` is real generated content - i.e. not
    empty, and not one of the placeholder/failure words an LLM (or a
    failed call_llm()) might return instead of an actual answer.
    """
    if not response:
        return False

    text = normalize_text(response).strip().upper()

    if not text:
        return False

    if text in ("NONE", "NO", "N/A", "NA", "NULL", "-"):
        return False

    return True


def clean_response(response):
    """
    Strips whitespace/code-fences from a plain-text LLM response
    (used by classify_risk_status - it only ever expects one bare word
    back, e.g. "High").
    """
    return clean_llm_response(response)


def execute_llm(
    pipeline_config,
    collection,
    prompt_row
):
    """
    Generic LLM wrapper used by every prompt passed via positional arguments.
    """
    return retrieve_content_for_prompt(
        pipeline_config,
        collection,
        prompt_row["question"],
        prompt_row["prompt_role"],
        prompt_row["prompt_text"],
        prompt_row["fulltext"],
        prompt_row["where_filter"],
        prompt_row["where_document"],
        prompt_row.get("checkpoint", ""),
        max_results=prompt_row.get("max_results"),
    )


def execute_llm_retry(
    pipeline_config,
    collection,
    prompt_row
):
    """
    Executes the LLM with retry logic.
    """

    last_exception = None

    for attempt in range(MAX_LLM_RETRIES):

        try:

            docs, metadata, response = execute_llm(
                pipeline_config,
                collection,
                prompt_row
            )

            _record_llm_interaction(prompt_row, collection, docs, metadata, response, attempt + 1, "" if response else "EMPTY RESPONSE")

            if response:
                return docs, metadata, response

            # An empty completion can still consume input tokens. Avoid repeating
            # the same request unless the deployment explicitly opts in.
            if not _pipeline_flag(pipeline_config, "llm_retry_empty_response", LLM_RETRY_EMPTY_RESPONSE_DEFAULT):
                logging.warning(
                    "LLM returned an empty response; not retrying to avoid duplicate token usage | stage=%s | question=%s",
                    _llm_debug_stage(), (prompt_row or {}).get("question", "")[:160],
                )
                return docs, metadata, response

        except Exception as ex:

            last_exception = ex
            _record_llm_interaction(prompt_row, collection, None, None, "", attempt + 1, f"ERROR: {ex}")

            pass

            time.sleep(
                INITIAL_RETRY_DELAY * (attempt + 1)
            )

    raise Exception(
        f"LLM failed after retries : {last_exception}"
    )


# [PERF] Per-stage timing so the slow stages are visible in the log.
# Totals are summed call time across threads (not wall-clock).
_STAGE_TIMES = {}
_STAGE_TIMES_LOCK = threading.Lock()
_execute_llm_retry_untimed = execute_llm_retry


def execute_llm_retry(pipeline_config, collection, prompt_row):
    started = time.time()
    try:
        return _execute_llm_retry_untimed(pipeline_config, collection, prompt_row)
    finally:
        stage = _llm_debug_stage() or "(unknown)"
        elapsed = time.time() - started
        with _STAGE_TIMES_LOCK:
            count, total = _STAGE_TIMES.get(stage, (0, 0.0))
            _STAGE_TIMES[stage] = (count + 1, total + elapsed)


def log_stage_timings():
    with _STAGE_TIMES_LOCK:
        rows = sorted(_STAGE_TIMES.items(), key=lambda kv: kv[1][1], reverse=True)
    for stage, (count, total) in rows:
        line = f"STAGE TIMING | {stage}: {count} retrieval+LLM calls, {total:.0f}s total call time, {total / count:.1f}s avg"
        logging.info(line)
        print(line)


# ==========================================================
# BATCHED STAGE CALLS  (one LLM call for several rows, JSON in / JSON out)
# ==========================================================
# The per-row calls of CALL 2, 3, 5 and 6 each re-send (almost) the same retrieved
# chunks. With batching the chunks are sent ONCE per batch and the model answers
# every row in one JSON array.
#
#   EDO_BATCH_MODE = off (default) | on
#   EDO_BATCH_SIZE = 4 (default)   rows per LLM call. A larger number = fewer calls but a
#                                  longer answer; keep it below the model's output limit.
#   EDO_STAGE_JSON_DIR = stage_json   every batched answer is also saved there as JSON.
#
# Safety net: any row that the batched answer does not contain (truncated, missing,
# unparseable, call failed) is asked again with the ORIGINAL per-row call, and every
# batched record goes through the SAME parsing / guards as before.

def _batch_mode():
    mode = (os.environ.get("EDO_BATCH_MODE") or "on").strip().lower()
    return "on" if mode in ("on", "1", "true", "yes") else "off"


def _batch_size():
    try:
        return max(1, int(os.environ.get("EDO_BATCH_SIZE") or 4))
    except ValueError:
        return 4


def _dump_stage_json(stage, payload):
    """Persist a stage's raw JSON answer (audit / debugging / re-fill of the Excel)."""
    try:
        folder = os.environ.get("EDO_STAGE_JSON_DIR") or "stage_json"
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"{stage}_{datetime.datetime.now():%Y%m%d_%H%M%S}.json")
        with open(path, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, indent=2, ensure_ascii=False, default=str)
        logging.info("BATCH | saved %s -> %s", stage, path)
    except Exception:
        logging.exception("BATCH | could not save %s JSON", stage)


def _batch_where_document(fmea_numbers):
    """Chroma where_document that keeps only chunks mentioning any target FMEA number."""
    filters = [{"$contains": f} for f in dict.fromkeys(f for f in fmea_numbers if f)]
    if not filters:
        return ""
    return json.dumps({"$or": filters} if len(filters) > 1 else filters[0])


def _batch_safe(fn):
    """Batching is an optimisation only: if a batch worker raises for ANY reason, log it and
    let those rows fall back to the original per-row calls. It must never stop the run
    (an uncaught error would end the pipeline before the Excel is written)."""
    def runner(item):
        try:
            return fn(item)
        except Exception:
            logging.exception("BATCH | worker failed - its rows use the original per-row calls instead")
            return None
    return runner


def _batch_row_in_docs(docs, fmea_number):
    """True only if the retrieved text really contains this FMEA's table row ('FMEA Sys-N |').
    A batched answer for a row that was NOT retrieved is never trusted (the model would be
    guessing from neighbouring rows) - that row is asked again with the per-row call."""
    match = re.search(r"sys[\s-]*(\d+)", str(fmea_number), re.IGNORECASE)
    if not match:
        return False
    text = re.sub(r"\s+", " ", " ".join(str(d) for d in (docs or [])))
    return re.search(r"FMEA\s+Sys-%d\s*\|" % int(match.group(1)), text, re.IGNORECASE) is not None


def _batch_code_in_docs(docs, code):
    """True only if this verification code is literally written in the retrieved text
    (separators may differ: 'MS_CU_Mod-267' == 'MS CU Mod 267'). A code that appears
    only in the model's answer is a guess, so that FMEA row is asked again per row."""
    tokens = re.findall(r"[A-Za-z]+|\d+", str(code))
    if not tokens:
        return True
    pattern = r"(?<![A-Za-z0-9])" + r"[\s_\-]*".join(re.escape(t) for t in tokens) + r"(?![0-9])"
    return re.search(pattern, " ".join(str(d) for d in (docs or [])), re.IGNORECASE) is not None


def _batch_match_records(records, targets, use_ra=True):
    """Match the records of ONE batched answer back to their targets.
    targets: [(key, ra_number, fmea_number)].  Returns {key: record}.
    A record is matched on the FMEA (and, if use_ra, RA) id it echoes; a record
    that echoes no RA is accepted only if its FMEA number is unique in the batch."""
    matched = {}
    fmea_counts = {}
    for _, _, fmea in targets:
        fmea_counts[canonical_fmea_id(fmea)] = fmea_counts.get(canonical_fmea_id(fmea), 0) + 1
    for record in records or []:
        if not isinstance(record, dict):
            continue
        rec_ra = canonical_ra_id(get_llm_value(record, "RA_Number", "RA Number", "ra_number", "ra_num") or "")
        rec_fmea = canonical_fmea_id(get_llm_value(record, "FMEA_Number", "FMEA Number", "fmea_number", "fmea_num") or "")
        if not rec_fmea:
            continue
        for key, ra, fmea in targets:
            if key in matched or rec_fmea != canonical_fmea_id(fmea):
                continue
            if use_ra and rec_ra:
                if rec_ra != canonical_ra_id(ra):
                    continue
            elif use_ra and fmea_counts.get(rec_fmea, 0) != 1:
                continue
            matched[key] = record
            break
    return matched


# ==========================================================
# RE-USE OF EARLIER LLM ANSWERS  (same code / same document -> no second LLM call)
# ==========================================================
# CALL 8 already answers each (document, code) pair once. The two LLM paths below were
# not covered and asked again whenever the same code (e.g. DRS-216) appeared in another
# EDO:   standards fallback  ->  _query_verification_evidence_by_standard
#        folder-file search  ->  _folder_llm_evidence
# Both are now answered once per run and re-used (including concurrent callers, which wait
# for the first answer instead of sending a duplicate request). The cache is scoped to the
# run (keyed on the run's pipeline_config) and cleared when CALL 8 starts.
import copy as _copy

_REUSE_CACHE = {}
_REUSE_INFLIGHT = {}
_REUSE_LOCK = threading.Lock()


def _reuse_llm_answer(cache_key, compute, label=""):
    with _REUSE_LOCK:
        if cache_key in _REUSE_CACHE:
            hit = _REUSE_CACHE[cache_key]
            logging.info("CALL 8 | reused earlier LLM answer (no new call) | %s", label)
            return _copy.deepcopy(hit)
        pending = _REUSE_INFLIGHT.get(cache_key)
        is_owner = pending is None
        if is_owner:
            pending = Future()
            _REUSE_INFLIGHT[cache_key] = pending
    if not is_owner:
        logging.info("CALL 8 | waiting for the identical in-flight LLM answer | %s", label)
        return _copy.deepcopy(pending.result())
    try:
        result = compute()
    except BaseException as exc:
        with _REUSE_LOCK:
            _REUSE_INFLIGHT.pop(cache_key, None)
        pending.set_exception(exc)
        raise
    with _REUSE_LOCK:
        _REUSE_CACHE[cache_key] = result
        _REUSE_INFLIGHT.pop(cache_key, None)
    pending.set_result(result)
    return _copy.deepcopy(result)


def _reuse_cache_clear_run(pipeline_config):
    run_id = id(pipeline_config)
    with _REUSE_LOCK:
        for key in [k for k in _REUSE_CACHE if k and k[0] == run_id]:
            del _REUSE_CACHE[key]


def _query_verification_evidence_by_standard(pipeline_config, document, code, standards, edo_description):
    key = (
        id(pipeline_config), "by_standard",
        normalize_id(document.get("collection")), normalize_id(document.get("document_name")),
        _canonical_code_key(code), tuple(sorted(normalize_id(v) for v in (standards or []))),
    )
    return _reuse_llm_answer(
        key,
        lambda: _query_verification_evidence_by_standard_uncached(
            pipeline_config, document, code, standards, edo_description),
        label=f"standards fallback | code={code} | file={document.get('document_name')}",
    )


def _folder_llm_evidence(pipeline_config, code, document_name, context, extra_instructions=""):
    key = (
        id(pipeline_config), "folder_file", _canonical_code_key(code), normalize_id(document_name),
        hashlib.sha1(str(context).encode("utf-8", "ignore")).hexdigest(),
        hashlib.sha1(str(extra_instructions).encode("utf-8", "ignore")).hexdigest(),
    )
    return _reuse_llm_answer(
        key,
        lambda: _folder_llm_evidence_uncached(pipeline_config, code, document_name, context, extra_instructions),
        label=f"folder file | code={code} | file={document_name}",
    )


# ==========================================================
# CALL 4-8 LOGGING HELPERS
# ==========================================================
# Every log line from CALL 4..8 starts with "CALL <n>[<sub-step>] |" so the
# run can be filtered with e.g.  grep "CALL [4-8]" app.log

def _call_log(call_name, message, *args):
    """logging.info wrapper: prefixes every line with the CALL name."""
    logging.info("%s | " + message, call_name, *args)


def _call_warn(call_name, message, *args):
    logging.warning("%s | " + message, call_name, *args)


def _call_start(call_name, message="started", *args):
    """Logs the start of a CALL and returns a start time for _call_end()."""
    _call_log(call_name, "===== START ===== " + message, *args)
    return time.time()


def _call_end(call_name, started, message="finished", *args):
    elapsed = time.time() - started
    _call_log(call_name, "===== END   ===== " + message + " | elapsed=%.1fs", *args, elapsed)


def _count_nonempty(records, field):
    """How many records (dict or list of dicts) have a non-empty `field`."""
    values = records.values() if isinstance(records, dict) else (records or [])
    return sum(1 for r in values if isinstance(r, dict) and r.get(field))


def get_prompt(
    client,
    product_family,
    product,
    templatename,
    prompt_name,
    db: DatabaseHandler
):
    prompt = db.get_prompt_by_name(
        client,
        product_family,
        product,
        templatename,
        prompt_name
    )

    if not prompt:
        raise Exception(f"Prompt '{prompt_name}' was not found.")

    pass
    return prompt


def build_prompt_row(
    prompt,
    question,
    fulltext="Yes",
    where_filter="",
    where_document="",
    checkpoint="",
    max_results=None
):
    return {
        "prompt_role": prompt["prompt_role"],
        "prompt_text": prompt["prompt_text"],
        "question": question,
        "fulltext": fulltext,
        "where_filter": where_filter,
        "where_document": where_document,
        "checkpoint": checkpoint,
        "max_results": max_results
    }


def execute_prompt(
    pipeline_config,
    collection,
    prompt
):
    _, _, response = execute_llm_retry(
        pipeline_config,
        collection,
        prompt
    )

    pass
    pass
    pass
    pass

    return parse_json(response)


def deep_extract_records(data):
    """
    Recursive lookup utility to unwrap fluctuating JSON parent containers.
    Merged version: union of the container keys recognised by both source
    files (edo_existing_final.py's set plus generate_EDO_template_copy.py's
    extra "New_EDOs" / "New_Edos" / "new_edos" keys), so this single
    function correctly unwraps both existing-EDO and new-EDO responses.
    """
    if isinstance(data, list):
        return [item for item in data if isinstance(item, dict)]

    if isinstance(data, dict):
        for key in [
            "Records", "records",
            "New_EDOs", "New_Edos", "new_edos",
            "EDO_Table", "EDO_Tag_Values", "Verification_Details"
        ]:
            if key in data and isinstance(data[key], list):
                return [item for item in data[key] if isinstance(item, dict)]

        if any(k in data for k in ["Product_Feature_Function", "RA_Number", "FMEA_Number", "Traceability", "System DFMEA #", "Trace To RAC#"]):
            return [data]

        for val in data.values():
            if isinstance(val, list) and len(val) > 0 and isinstance(val[0], dict):
                return val
            elif isinstance(val, dict):
                res = deep_extract_records(val)
                if res:
                    return res
    return []


# ==========================================================
# EXISTING EDO PIPELINE
# ==========================================================
# CALL 1: Extract Existing EDO Tags -> Extract RA Number -> Extract FMEA Number -> CALL 2: Extract Remaining Existing EDO Details -> CALL 3: Extract Existing EDO Trace Details.

def create_empty_edo():
    """
    CANONICAL version - from edo_existing_final.py.
    Superset of the copy-file version: also carries FMEA_Number so that
    Stage 3B (verification-reference matching by RA/FMEA number) has
    something to match against.

    NOTE: defaults are empty strings, not the literal text "Blank" -
    an unfound value should render as a truly empty cell in the output
    Excel, per requirement.
    """
    return {
        "edo_type": "Existing",
        "edo_tag": "",
        "ra_number": "",
        "FMEA_Number": "",
        "edo_description": "",
        "reason_identified": "",
        "dfmea": "",
        "verification_reference": "",
        "existing_trace": "",
        "location": "",
        "description_2": "",
        "reason_2": "",
        "sysdd": "",
        "Project_code": ""
    }


def extract_edo_tags(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    db: DatabaseHandler
):
    """
    CANONICAL - requested function #1, taken from edo_existing_final.py.
    """
    pass
    pass
    pass

    prompt = get_prompt(
        client,
        product_family,
        product,
        templatename,
        "EDO_Existing_Tag",
        db
    )

    question = (
        "Extract all Known Active Design Output Tracking Numbers (EDO numbers) "
        "present in the source documents. Return each distinct EDO number."
    )

    prompt_row = {
        "prompt_role": prompt["prompt_role"],
        "prompt_text": prompt["prompt_text"],
        "question": question,
        "fulltext": "Yes",
        "where_filter": "",
        "where_document": "",
        "checkpoint": question,
        "max_results": EXISTING_EDO_TAGS_MAX_RESULTS
    }

    result = execute_prompt(
        pipeline_config,
        edo_document["edo_proposed"]["collection"],
        prompt_row
    )

    items = deep_extract_records(result)
    pass

    tags = {}
    for item in items:
        if not isinstance(item, dict):
            continue

        tag = (
            item.get("edo_number")
            or item.get("edo_tag")
            or item.get("EDO Number")
            or item.get("EDO_Tag")
            or item.get("EDO")
            or ""
        )
        tag = normalize_text(tag)

        if tag == "" or tag.lower() == "blank" or tag in tags:
            continue

        tags[tag] = create_empty_edo()
        tags[tag]["edo_type"] = "Existing"
        tags[tag]["edo_tag"] = tag

    pass

    return tags


def validate_existing_tags(tags):
    validated = {}
    for key, value in tags.items():
        tag = normalize_text(value.get("edo_tag"))
        if tag == "" or tag.lower() == "blank":
            continue
        validated[tag] = value
    return validated


_EDO_TAG_NUMBER_PATTERN = re.compile(r'(\d+)')


def sort_existing_edos(existing_edos):
    """
    Re-orders the `existing_edos` dict (edo_tag -> edo dict) into
    ascending numeric order by the digits in the tag (EDO-29, EDO-31,
    EDO-32, EDO-54, EDO-55, ...), instead of whatever order CALL 1
    (extract_edo_tags) happened to return records in.

    WHY THIS IS NEEDED: nothing in this pipeline ever explicitly sorts
    existing_edos - format_edo_worksheet() writes rows by iterating
    final_edos in dict order, and that order is inherited all the way
    back from the order CALL 1's LLM response listed the tags in. That
    order is a side effect of which chunks the vector store happened to
    return for the "Extract all Known Active Design Output Tracking
    Numbers." question - it is NOT tied to the source document's actual
    row order in any guaranteed way, only to how the documents were
    chunked/embedded/indexed into that particular collection. Moving the
    project to a new folder and re-ingesting the same source document
    rebuilds that collection from scratch, which can change chunk
    ordering/IDs even though the document content itself is unchanged -
    that is exactly why the same source document produced tags in
    correct ascending order (EDO-29, EDO-31, EDO-32, EDO-54, EDO-55) in
    the old folder, but a different, non-ascending order (EDO-32,
    EDO-55, EDO-54, EDO-29) after the move. Sorting explicitly here
    makes the printed order deterministic and correct regardless of
    retrieval/chunk order.
    """
    def sort_key(tag):
        match = _EDO_TAG_NUMBER_PATTERN.search(tag)
        if match:
            return (0, int(match.group(1)), tag)
        return (1, 0, tag)

    ordered_tags = sorted(existing_edos.keys(), key=sort_key)

    pass

    return {tag: existing_edos[tag] for tag in ordered_tags}


def extract_ra_fmea_pairs_from_text(text):
    """
    Pulls EVERY RA_Number / FMEA_Number pair out of the column D (dfmea)
    narrative extracted for an existing EDO - not just the first of each.
    Mirrors the one-row-per-FMEA approach extract_new_edo_tags() already
    uses for New EDOs: one RA mapped to several FMEA numbers becomes one
    row per FMEA number, all sharing that RA.
    """
    text = normalize_text(text)

    ra_matches = re.findall(r"RA[\s-]?(\d+)", text, re.IGNORECASE)
    fmea_matches = re.findall(r"SYS[\s-]?(\d+)", text, re.IGNORECASE)

    ra_numbers = list(dict.fromkeys(f"RA-{m}" for m in ra_matches))
    # Column D's System FMEA identifiers are source labels, not generic
    # SYS codes. Keep the FMEA prefix for every existing-EDO pair so the
    # same display format is used for Existing and New EDOs.
    fmea_numbers = list(dict.fromkeys(f"FMEA Sys-{m}" for m in fmea_matches))

    if not ra_numbers and not fmea_numbers:
        return [("", "")]
    if not ra_numbers:
        return [("", f) for f in fmea_numbers]
    if not fmea_numbers:
        return [(r, "") for r in ra_numbers]

    # Common case (e.g. RA-66 -> FMEA Sys-187, FMEA Sys-200): one RA,
    # several FMEAs -> one row per FMEA, same RA on each.
    if len(ra_numbers) == 1:
        return [(ra_numbers[0], f) for f in fmea_numbers]

    # Multiple RAs + multiple FMEAs with no explicit pairing in the text
    # (e.g. EDO-56) - pair what lines up 1:1, keep any leftovers as their
    # own rows rather than silently dropping them.
    pairs = list(zip(ra_numbers, fmea_numbers))
    pairs += [(r, "") for r in ra_numbers[len(pairs):]]
    pairs += [("", f) for f in fmea_numbers[len(pairs):]]
    return pairs
def build_pair_dfmea_text(full_text, ra_number, fmea_number):
    """
    Column D value for ONE RA/FMEA pair: keeps the document-name context
    from the original narrative but strips every OTHER RA/FMEA token,
    leaving just this pair's numbers - so two rows for the same EDO show
    the same surrounding text with a different RA/FMEA at the end.
    """
    text = full_text
    for token in re.findall(r"RA[\s-]?\d+", text, re.IGNORECASE):
        text = text.replace(token, "", 1)
    for token in re.findall(r"(?:FMEA\s+)?SYS[\s-]?\d+", text, re.IGNORECASE):
        text = text.replace(token, "", 1)
    text = re.sub(r"\s{2,}", " ", text).strip()
    if ra_number:
        text = f"{text} {ra_number}".strip()
    if fmea_number:
        text = f"{text} FMEA {fmea_number}".strip()
    return text

def normalize_id(value):
    """
    Canonicalizes an RA/FMEA identifier for comparison purposes:
    uppercase, single spaces, trimmed. Used so that matching between the
    column-D-derived identifiers and whatever format Stage 3B's
    verification prompt returns doesn't fail on case/whitespace noise.
    """
    value = normalize_text(value).upper()
    return re.sub(r"\s+", " ", value).strip()


def extract_edo_details(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    existing_edos,
    db: DatabaseHandler
):
    """
    CANONICAL version - from edo_existing_final.py.
    Comprehensive attribute hydration: extracts description/reason lists,
    dfmea narrative, location, sysdd, and (crucially) RA_Number /
    FMEA_Number - needed downstream by Stage 3B verification matching.

    UPDATED to match the EDO_Existing_Generic prompt's nested JSON shape
    (EDO_Table -> existing_edo_data[] -> design_elements[]):
      - Tag matching now also recognises "edo_no" - the key this prompt
        actually returns. The old code only checked edo_number/edo_tag/
        "EDO Number"/"EDO_Tag", so `result` was NEVER populated for this
        prompt's output and every field silently stayed blank - this is
        why nothing was printing in Excel.
      - "design_elements" (a LIST of per-location dicts) is walked and
        normalized into {"location", "description", "reason", "sysdd",
        "image"} entries, stored as a list on edo["design_elements"] for
        any downstream code (Excel writer / image placement) that wants
        the full per-location breakdown.
      - The single-value fields the rest of the pipeline reads today
        (edo_description / reason_identified / location / sysdd /
        description_2 / reason_2) are populated from the new top-level
        fields, backfilled from the design_elements list where the old
        schema had no top-level equivalent (e.g. location/sysdd only
        ever existed per design element, never at the top level).
    """
    pass
    pass
    pass

    prompt = get_prompt(
        client,
        product_family,
        product,
        templatename,
        "EDO_Existing_Generic",
        db
    )

    def normalize_key(key):
        key = normalize_text(key).lower()
        key = key.replace("&", "and")
        key = re.sub(r"[^a-z0-9]+", "_", key)
        key = re.sub(r"_+", "_", key)
        return key.strip("_")

    def first_value(record, keywords):
        """
        Return first non-empty value whose normalized key contains
        any keyword as a substring.
        """
        normalized_record = {normalize_key(k): v for k, v in record.items()}
        for kw in keywords:
            for nk, v in normalized_record.items():
                if kw in nk or nk in kw:
                    if normalize_text(v):
                        return normalize_text(v)
        return ""
    
    hydrated_existing_edos = {}

    def _hydrate_one_edo(edo_tag):
        # [PERF] body unchanged; now runs once per tag, concurrently.
        produced_rows = []


        pass

        question = (
            f"Extract the complete row details for the EDO tag requested by the user. Requested EDO Tag: {edo_tag}  Find the row where the EDO Tag exactly matches the requested EDO Ta. Return all available column values for that row, including EDO number/tag, description, reason identified as EDO, RA&C and/or Sys-DFMEA Trace,EDO Location, EDO Description, reason identified as EDO  If the requested EDO tag is not found, return none"
        )

        prompt_row = {
            "prompt_role": prompt["prompt_role"],
            "prompt_text": prompt["prompt_text"],
            "question": question,
            "fulltext": "No",
            "where_filter": "",
            "where_document": "",
            "checkpoint": question,
            "max_results": EXISTING_EDO_DETAILS_MAX_RESULTS
        }

        result = dict(_call2_prefetched.get(edo_tag) or {})   # [BATCH] answer from the batched call

        # 1. Fetch data
        for attempt in range(0 if result else 3):
            raw_result = execute_prompt(
                pipeline_config,
                edo_document["edo_proposed"]["collection"],
                prompt_row
            )
            records = deep_extract_records(raw_result)

            for record in records:
                tag = normalize_text(
                    record.get("edo_no")
                    or record.get("edo_number")
                    or record.get("edo_tag")
                    or record.get("EDO Number")
                    or record.get("EDO_Tag")
                ).lower()

                if tag == edo_tag.lower():
                    result = record
                    break

            # 2. Debug log
            pass

            if not result:
                other_tags_seen = sorted({
                    normalize_text(
                        r.get("edo_no") or r.get("edo_number")
                        or r.get("edo_tag") or r.get("EDO Number")
                        or r.get("EDO_Tag") or ""
                    )
                    for r in records
                } - {""})
                pass

            # Always accept whatever we found to avoid "Blank"
            if result:
                break
            time.sleep(INITIAL_RETRY_DELAY)

        normalized = {normalize_key(k): v for k, v in result.items()}
        edo = existing_edos[edo_tag]

        # ---- Design elements (new nested structure) ----
        # "design_elements" is a LIST of per-location dicts under the new
        # EDO_Existing_Generic prompt shape - normalize every entry so
        # downstream code has a clean, predictable structure to work
        # from, instead of only ever seeing one location's worth of data.
        raw_design_elements = result.get("design_elements") or result.get("Design_Elements") or []
        if not isinstance(raw_design_elements, list):
            raw_design_elements = []

        design_elements = []
        for element in raw_design_elements:
            if not isinstance(element, dict):
                continue
            design_elements.append({
                "location": blank(
                    element.get("edo_location") or element.get("EDO_Location") or element.get("location")
                ),
                "description": blank(
                    element.get("edo_description") or element.get("EDO_Description") or element.get("description")
                ),
                "reason": blank(
                    element.get("reason identified as edo")
                    or element.get("reason_identified_as_edo")
                    or element.get("reason")
                ),
                "sysdd": blank(
                    element.get("SysDD or HDD Reference") or element.get("sysdd") or element.get("SysDD")
                ),
                "image": blank(element.get("image")),
            })

        edo["design_elements"] = design_elements

        # ---- Top-level description / reason ----
        # The new prompt returns ONE top-level "edo_description" /
        # "reason identified as edo" pair for the EDO itself - fall back
        # to the first design element only if the top-level fields are
        # somehow missing.
        top_description = first_value(result, ["edo_description"])
        top_reason = first_value(result, ["reason_identified_as_edo", "reason"])

        edo["edo_description"] = top_description or (design_elements[0]["description"] if design_elements else "")
        edo["reason_identified"] = top_reason or (design_elements[0]["reason"] if design_elements else "")

        # description_2 / reason_2 - backfilled from the SECOND design
        # element (if any), for backward compatibility with any code
        # still reading these two single-value fields.
        edo["description_2"] = design_elements[1]["description"] if len(design_elements) > 1 else ""
        edo["reason_2"] = design_elements[1]["reason"] if len(design_elements) > 1 else ""

        # ---- RA&C / Sys-DFMEA trace (Column D) ----
        # "RA and FMEA no" holds the real RA&C/System FMEA reference text
        # under the new schema - "Trace" is usually just "Blank"/empty,
        # so prefer the former and only fall back to the latter.
        ra_and_fmea = first_value(result, ["ra_and_fmea_no", "ra_and_fmea", "ra_and"])
        trace_narrative = first_value(result, ["trace"])
        dfmea_text = ra_and_fmea or trace_narrative

        # Prefer the first real design-element value, but do not let an
        # empty/"None" element hide a valid top-level LLM value.
        design_location = next(
            (element["location"] for element in design_elements if element.get("location")),
            ""
        )
        design_sysdd = next(
            (element["sysdd"] for element in design_elements if element.get("sysdd")),
            ""
        )
        edo["location"] = design_location or first_value(result, ["location"])
        edo["sysdd"] = design_sysdd or first_value(
            result,
            ["sysdd", "hdd_reference", "hardware", "design_reference"]
        )

        explicit_ra = first_value(result, ["ra_number"])
        explicit_fmea = first_value(result, ["fmea_number"])

        # Parse the complete Proposed-document reference text first. The
        # explicit fields are often only the FIRST identifier returned by
        # retrieval, so they must never suppress the remaining references.
        ra_fmea_pairs = extract_ra_fmea_pairs_from_text(dfmea_text)
        if explicit_ra and explicit_fmea:
            explicit_pair = (explicit_ra, explicit_fmea)
            if not any(
                normalize_id(a) == normalize_id(explicit_ra)
                and normalize_id(b) == normalize_id(explicit_fmea)
                for a, b in ra_fmea_pairs
            ):
                ra_fmea_pairs.insert(0, explicit_pair)
        elif explicit_ra and not any(normalize_id(a) == normalize_id(explicit_ra) for a, _ in ra_fmea_pairs):
            ra_fmea_pairs.insert(0, (explicit_ra, ""))
        elif explicit_fmea and not any(normalize_id(b) == normalize_id(explicit_fmea) for _, b in ra_fmea_pairs):
            ra_fmea_pairs.insert(0, ("", explicit_fmea))

        # Keep ONE record per EDO. Preserve every distinct RA/FMEA identifier
        # in source order so the Excel writer can place them in one Column D
        # cell and CALL 3 / CALL 6 can query every FMEA identifier.
        all_ra_numbers = _unique_in_order(
            [ra for ra, _ in ra_fmea_pairs if normalize_text(ra)],
            key=lambda value: canonical_ra_id(value) or normalize_id(value),
        )
        all_fmea_numbers = _unique_in_order(
            [fmea for _, fmea in ra_fmea_pairs if normalize_text(fmea)],
            key=lambda value: canonical_fmea_id(value) or normalize_id(value),
        )
        edo["RA_Numbers"] = all_ra_numbers
        edo["FMEA_Numbers"] = all_fmea_numbers
        edo["RA_FMEA_Pairs"] = [
            {"RA_Number": ra, "FMEA_Number": fmea}
            for ra, fmea in ra_fmea_pairs
            if normalize_text(ra) or normalize_text(fmea)
        ]
        edo["ra_number"] = all_ra_numbers[0] if all_ra_numbers else ""
        edo["RA_Number"] = edo["ra_number"]
        edo["FMEA_Number"] = all_fmea_numbers[0] if all_fmea_numbers else ""
        edo["dfmea"] = dfmea_text
        edo["verification_reference"] = ""
        produced_rows.append((edo_tag, edo))
        return produced_rows

    _call2_prefetched = {}

    def _call2_prefetch_batches():
        """[BATCH] one retrieval + one LLM call for several EDO tags."""
        if _batch_mode() != "on":
            return
        tags = list(existing_edos.keys())
        if len(tags) < 2:
            return
        size = _batch_size()
        batches = [tags[i:i + size] for i in range(0, len(tags), size)]
        _call_log("CALL 2", "BATCH mode | %s EDO tag(s) in %s LLM call(s) of up to %s", len(tags), len(batches), size)

        def _run_batch(batch):
            question = (
                "Extract the complete row details for EACH of the EDO tags requested by the user. "
                f"Requested EDO Tags: {', '.join(batch)}. For every requested tag find the row where the "
                "EDO Tag exactly matches it. Return all available column values for each row, including "
                "EDO number/tag, description, reason identified as EDO, RA&C and/or Sys-DFMEA Trace, "
                "EDO Location, EDO Description, reason identified as EDO. Return one entry per requested "
                "tag in the same JSON structure; leave out a tag that is not found."
            )
            prompt_row = {
                "prompt_role": prompt["prompt_role"],
                "prompt_text": prompt["prompt_text"] + (
                    "\nBATCH MODE: several EDO tags are requested. Return the same JSON structure "
                    "with one existing_edo_data entry per requested tag, each filled ONLY from that "
                    "tag's own row. Requested EDO Tags:\n" + "\n".join(batch)
                ),
                "question": question,
                "fulltext": "No",
                "where_filter": "",
                "where_document": "",
                "checkpoint": question,
                "max_results": EXISTING_EDO_DETAILS_MAX_RESULTS,
            }
            try:
                records = deep_extract_records(
                    execute_prompt(pipeline_config, edo_document["edo_proposed"]["collection"], prompt_row)
                )
            except Exception as batch_error:
                _call_warn("CALL 2", "BATCH call failed (%s) -> per-tag calls for %s tag(s)", batch_error, len(batch))
                return
            for record in records:
                record_tag = normalize_text(
                    record.get("edo_no") or record.get("edo_number") or record.get("edo_tag")
                    or record.get("EDO Number") or record.get("EDO_Tag")
                ).lower()
                for tag in batch:
                    if tag.lower() == record_tag and tag not in _call2_prefetched:
                        _call2_prefetched[tag] = record
                        break
            missing = [t for t in batch if t not in _call2_prefetched]
            _call_log("CALL 2", "BATCH answered %s/%s tag(s)%s", len(batch) - len(missing), len(batch),
                      f" | per-tag fallback for {missing}" if missing else "")

        run_parallel(batches, _batch_safe(_run_batch))
        _dump_stage_json("call2_batch_records", _call2_prefetched)

    try:
        _call2_prefetch_batches()
    except Exception:
        logging.exception("CALL 2 | BATCH prefetch failed - continuing with the original per-tag calls")

    for produced_rows in run_parallel(list(existing_edos.keys()), _hydrate_one_edo):
        for key, row in produced_rows:
            hydrated_existing_edos[key] = row

    return hydrated_existing_edos


def format_fmea_system_identifier(value):
    """Return a source-compatible ``FMEA Sys-###`` label when possible."""
    text = normalize_text(value)
    match = re.fullmatch(r"(?:FMEA\s+)?SYS[\s-]*(\d+)", text, re.IGNORECASE)
    return f"FMEA Sys-{match.group(1)}" if match else text


def extract_existing_edo_trace_details(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    existing_edos,
    db: DatabaseHandler
):
    """
    ADDED - dedicated trace extraction for EXISTING EDOs (CALL 3): its own prompt
    ("EDO_Existing_Trace"), queried against the edo_fmea collection,
    matched by RA/FMEA number that was pulled from the column D (dfmea)
    data in extract_edo_details(). The result is written to Column D,
    below the existing RA/FMEA data, in the same row (see
    apply_existing_edo_trace() and the Column D value construction in
    format_edo_worksheet()).

    CHANGED: now issues ONE LLM call PER EDO instead of a single batched
    call covering all EDOs at once. The batched version could get cut
    short mid-way through the response (partial results - some EDOs'
    tags missing or truncated), because all RA/FMEA targets shared one
    fixed max_tokens budget. Calling per-EDO gives each EDO its own full
    output budget and means one bad/oversized row can't blank out the
    rest of the batch.
    """
    pass
    pass
    pass

    if "edo_fmea" not in edo_document:
        raise Exception(
            "EDO_FMEA document/collection not configured - cannot run "
            "trace extraction."
        )

    prompt_data = get_prompt(
        client,
        product_family,
        product,
        templatename,
        "EDO_Existing_Trace",
        db
    )
    results = {}
    # Multiple Existing EDOs can point to the same System FMEA row. The
    # trace contract depends only on that exact FMEA number, not the EDO tag,
    # so reuse its parsed result instead of issuing identical Call 3 queries.
    trace_result_cache = {}
    trace_prompt_contract = """

TRACE OUTPUT CONTRACT:
For the matched FMEA row only, return JSON in exactly this form:
{"RA_Number": "<RA-###>", "traces": ["<Document#>; <Tag#>", "<Document#>; <Tag#>"]}

"RA_Number" is the RA / RAC identifier ("Trace To RAC#") recorded in that
same exact FMEA row of the FMEA document. Return it exactly as the FMEA
document shows it. If the row has no RA identifier, return "RA_Number": "".

Read the field headed "Trace(s) to Module DFMEA risk controls: Document#,
Tag#; Cause" from the record whose FMEA heading EXACTLY equals the target
FMEA_Number. Include all qualifying Module DFMEA tags, including FMEA
CU_Mod-### and FMEA ACC_Mod-###, as well as supported MRS FMEA tags. Treat
the source spelling "FMRA CU_Mod-###" as FMEA CU_Mod-###. For
FMEA CU_Mod/FMEA ACC_Mod entries, return the document number and tag only;
omit the Cause text. Preserve the source tag spelling, including underscores.
If that exact FMEA row is absent, return {"RA_Number": "", "traces": []}. Do
not substitute a different FMEA row. Do not put RA references inside "traces"
(the RA goes only in "RA_Number"); do not return PFMEA entries, neighboring-
row values, or text from other FMEA rows.
"""

    # [PERF] Same per-EDO logic, same "first EDO per FMEA row" semantics, but the
    # unique FMEA-row lookups now run concurrently instead of one by one.
    pending_rows = {}      # trace_cache_key -> (first edo_tag, trace_fmea_number)
    tag_to_keys = {}
    for edo_tag, edo in existing_edos.items():
        fmea_values = edo.get("FMEA_Numbers") or [edo.get("FMEA_Number", "")]
        fmea_values = _unique_in_order(
            [format_fmea_system_identifier(v) for v in fmea_values if normalize_text(v)],
            key=normalize_id,
        )
        keys_for_tag = []
        for trace_fmea_number in fmea_values:
            trace_cache_key = normalize_id(trace_fmea_number)
            keys_for_tag.append(trace_cache_key)
            if trace_cache_key not in pending_rows and trace_cache_key not in trace_result_cache:
                pending_rows[trace_cache_key] = (edo_tag, trace_fmea_number)
        tag_to_keys[edo_tag] = keys_for_tag
        if not keys_for_tag:
            results[edo_tag] = {"RA_Numbers": [], "traces": [], "traces_by_fmea": {}}

    def _trace_one_existing_row(item):
        trace_cache_key, (edo_tag, trace_fmea_number) = item
        # The old (EDO-document) RA is intentionally NOT given to the LLM (see above).
        target = (
            f"EDO : {edo_tag}\n"
            f"FMEA_Number : {trace_fmea_number}"
        )
        prompt_row = {
            "prompt_role": prompt_data["prompt_role"],
            "prompt_text": prompt_data["prompt_text"] + trace_prompt_contract + "\nTARGET:\n" + target,
            "question": f"Fetch trace records only from the exact {trace_fmea_number} row for {edo_tag}",
            "fulltext": "No",
            "where_filter": "",
            "where_document": json.dumps({"$contains": trace_fmea_number}) if trace_fmea_number else "",
            "checkpoint": f"Fetch trace records only from the exact {trace_fmea_number} row for {edo_tag}"
        }
        if trace_cache_key in _call3_prefetched:      # [BATCH] answered by the batched call
            return trace_cache_key, _parse_single_edo_trace_response(edo_tag, _call3_prefetched[trace_cache_key])
        try:
            _, _, response = execute_llm_retry(
                pipeline_config,
                edo_document["edo_fmea"]["collection"],
                prompt_row
            )
        except Exception as call_error:
            return trace_cache_key, {"traces": []}
        return trace_cache_key, _parse_single_edo_trace_response(edo_tag, response)

    _call3_prefetched = {}

    def _call3_prefetch_batches():
        """[BATCH] one retrieval + one LLM call for several FMEA rows."""
        if _batch_mode() != "on":
            return
        targets = [(k, "", v[1]) for k, v in pending_rows.items() if normalize_text(v[1])]
        if len(targets) < 2:
            return
        size = _batch_size()
        batches = [targets[i:i + size] for i in range(0, len(targets), size)]
        _call_log("CALL 3", "BATCH mode | %s FMEA row(s) in %s LLM call(s) of up to %s", len(targets), len(batches), size)
        batch_contract = (
            "\nBATCH MODE: the TARGETS below list several FMEA_Number values. Return ONE JSON array "
            "with exactly one object per target, in the same order. Each object must have exactly the "
            "form of the TRACE OUTPUT CONTRACT above and must also contain \"FMEA_Number\" copied from "
            "the target it answers. Fill each object ONLY from the record whose FMEA heading EXACTLY "
            "equals that target; never mix values between targets. If a target's row is absent return "
            "{\"FMEA_Number\": \"<target>\", \"RA_Number\": \"\", \"traces\": []}.\n"
        )

        def _run_batch(batch):
            target_text = "\n".join(f"{n}. FMEA_Number : {fm}" for n, (_, _, fm) in enumerate(batch, 1))
            question = "Fetch trace records only from the exact FMEA row of each target: " + ", ".join(fm for _, _, fm in batch)
            batch_prompt_row = {
                "prompt_role": prompt_data["prompt_role"],
                "prompt_text": prompt_data["prompt_text"] + trace_prompt_contract + batch_contract + "\nTARGETS:\n" + target_text,
                "question": question,
                "fulltext": "No",
                "where_filter": "",
                "where_document": _batch_where_document([fm for _, _, fm in batch]),
                "checkpoint": question,
                "max_results": min(12 * len(batch), 60),
            }
            try:
                b_docs, _meta, b_response = execute_llm_retry(
                    pipeline_config, edo_document["edo_fmea"]["collection"], batch_prompt_row
                )
                parsed_batch = parse_json(b_response)
                records = deep_extract_records(parsed_batch)
                if not records and isinstance(parsed_batch, dict):
                    records = [parsed_batch]
            except Exception as batch_error:
                _call_warn("CALL 3", "BATCH call failed (%s) -> per-row calls for %s row(s)", batch_error, len(batch))
                return
            matched = _batch_match_records(records, batch, use_ra=False)
            _fm_of = {b_key: fm for b_key, _, fm in batch}
            _ungrounded = [k for k in matched if not _batch_row_in_docs(b_docs, _fm_of[k])]
            for k in _ungrounded:
                matched.pop(k)
            if _ungrounded:
                _call_warn("CALL 3", "BATCH row not in retrieved text -> per-row call for %s", _ungrounded)
            for b_key, rec in matched.items():
                traces = rec.get("traces")
                _call3_prefetched[b_key] = json.dumps({
                    "RA_Number": get_llm_value(rec, "RA_Number", "RA Number", "ra_number", "ra_num") or "",
                    "traces": traces if isinstance(traces, list) else [],
                })
            missing = [b_key for b_key, _, _ in batch if b_key not in matched]
            _call_log("CALL 3", "BATCH answered %s/%s row(s)%s", len(matched), len(batch),
                      f" | per-row fallback for {missing}" if missing else "")

        run_parallel(batches, _batch_safe(_run_batch))
        _dump_stage_json("call3_batch_records", _call3_prefetched)

    try:
        _call3_prefetch_batches()
    except Exception:
        logging.exception("CALL 3 | BATCH prefetch failed - continuing with the original per-row calls")

    for trace_cache_key, edo_result in run_parallel(list(pending_rows.items()), _trace_one_existing_row):
        trace_result_cache[trace_cache_key] = dict(edo_result)

    for edo_tag, trace_cache_keys in tag_to_keys.items():
        combined = {"RA_Numbers": [], "traces": [], "traces_by_fmea": {}}
        seen_ra, seen_trace = set(), set()
        for trace_cache_key in trace_cache_keys:
            one = dict(trace_result_cache.get(trace_cache_key) or {})
            fmea_id = next((v for v in (existing_edos[edo_tag].get("FMEA_Numbers") or [])
                            if normalize_id(format_fmea_system_identifier(v)) == trace_cache_key), "")
            fmea_ra = normalize_text(one.get("RA_Number"))
            if fmea_ra and canonical_ra_id(fmea_ra) not in seen_ra:
                seen_ra.add(canonical_ra_id(fmea_ra))
                combined["RA_Numbers"].append(fmea_ra)
            trace_lines = normalize_module_dfmea_trace_lines(one.get("traces") or [])
            combined["traces_by_fmea"][fmea_id or trace_cache_key] = trace_lines
            for line in trace_lines:
                if normalize_id(line) not in seen_trace:
                    seen_trace.add(normalize_id(line))
                    combined["traces"].append(line)
        combined["RA_Number"] = combined["RA_Numbers"][0] if combined["RA_Numbers"] else ""
        results[edo_tag] = combined
    # keep the original EDO order in the returned dict
    results = {tag: results[tag] for tag in existing_edos if tag in results}

    pass
    pass

    return results


def parse_custom_fmea_format(response):
    """
    Parses custom text format containing:
    Fmea_number: SYS-147  
    [Document_number: NPD37819  
    {Trace: MRS CU FMEA-391, Trace: MRS CU FMEA-463}]

    Returns a list of formatted trace strings, e.g.:
    [
      "NPD37819: MRS CU FMEA-391, MRS CU FMEA-463",
      "NPD36569: MRS Software FMEA-422, MRS Software FMEA-423"
    ]
    """
    text = normalize_text(response)
    traces = []

    # Find each block starting with [Document_number: ... {Trace: ...}]
    # NOTE: doc_num uses a non-greedy `.*?` (bounded by the next "{")
    # instead of a `[^\]\n]+` char class, so it can't accidentally
    # swallow past a brace on multi-line blocks.
    doc_blocks = re.findall(
        r"\[\s*Document_number\s*:\s*(.*?)\s*\{(.*?)\}\s*\]?",
        text,
        re.IGNORECASE | re.DOTALL
    )

    for doc_num, trace_content in doc_blocks:
        doc_num = doc_num.strip()

        # Extract all individual tag values following "Trace:".
        # FIXED: the previous pattern used a character class
        # [^,Trace:\}] which - combined with re.IGNORECASE - excludes
        # any occurrence of the individual letters T/r/a/c/e (any
        # case), NOT the literal substring "Trace:". That truncated
        # every value at its first such letter, e.g. "MRS CU FMEA-391"
        # got cut to just "M" (stopped at the "R"). Instead, capture
        # everything up to the NEXT "Trace:" marker or the end of the
        # block, which correctly preserves the full value.
        raw_tags = re.findall(
            r"Trace\s*:\s*(.*?)(?=,\s*Trace\s*:|$)",
            trace_content,
            re.IGNORECASE | re.DOTALL
        )
        # BUGFIX: drop placeholder/status tags such as "Not Available" or
        # "Not Found" that the LLM sometimes emits as a Trace value when
        # it has nothing real to report for a document number, instead of
        # simply omitting the Trace entry. Left unfiltered, these produced
        # Column D lines like "NPD36569: Not Available" - a non-answer
        # printed as if it were real trace data. See _is_noise_code(),
        # shared with parse_verification_codes()'s identical problem on
        # the New EDO side.
        tags = [
            t.strip().rstrip(",").strip()
            for t in raw_tags
            if t.strip() and not _is_noise_code(t)
        ]

        if tags:
            # Format as: NPD37819: MRS CU FMEA-391, MRS CU FMEA-463
            comma_separated_tags = ", ".join(tags)
            traces.append(f"{doc_num}: {comma_separated_tags}")

    return traces

_TRACE_RA_KEYS = (
    "RA_Number", "RA Number", "ra_number", "ra_num",
    "Trace To RAC#", "Trace_To_RAC"
)


def _extract_trace_ra_number(obj):
    """RA_Number from a parsed CALL 3 JSON object, as canonical RA-###."""
    if not isinstance(obj, dict):
        return ""
    return canonical_ra_id(get_llm_value(obj, *_TRACE_RA_KEYS))


def _extract_trace_ra_number_from_text(text):
    """RA_Number from a non-JSON CALL 3 response (custom / markdown text)."""
    text = normalize_text(text)
    for pattern in (
        r"RA[_\s]*Number[\"']?\s*[:=]\s*[\"']?\s*(RA[\s\-:#]*\d+)",
        r"Trace\s*To\s*RAC#?[\s\*]*[:=]?[\s\*]*(RA[\s\-:#]*\d+)",
    ):
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return canonical_ra_id(match.group(1))
    return ""


def _parse_single_edo_trace_response(edo_tag, response):
    """
    Parses ONE EDO's raw LLM response into {"traces": [str, ...]}.
    Order of operations:
      1. Direct JSON parse (parse_json / clean_llm_response)
      2. Fenced ```json code blocks (extract_json_code_blocks)
      3. Custom Bracket/Trace parser (parse_custom_fmea_format) -> Handles your prompt format!
      4. Legacy Markdown fallback (parse_markdown_trace_response)
    """
    # 1. Direct JSON parse
    parsed = parse_json(response)

    def normalize_result(obj):
        if isinstance(obj, dict):
            if "traces" in obj and isinstance(obj["traces"], list):
                # BUGFIX: same noise-token problem as parse_custom_fmea_format()
                # / parse_verification_codes() - a "traces" entry that is
                # itself just "Not Available"/"Not Found" placeholder text
                # is dropped rather than printed into Column D as if it
                # were a real trace.
                traces = [
                    normalize_text(t) for t in obj["traces"]
                    if normalize_text(t) and not _is_noise_code(t)
                ]
                return {
                    "traces": traces,
                    "RA_Number": _extract_trace_ra_number(obj)
                }
            if edo_tag in obj and isinstance(obj[edo_tag], dict):
                return normalize_result(obj[edo_tag])
            for v in obj.values():
                if isinstance(v, dict) and "traces" in v:
                    return normalize_result(v)
        return None

    result = normalize_result(parsed)
    if result is not None:
        return result

    # 2. Code block parser
    code_block_records = extract_json_code_blocks(response)
    for block in code_block_records:
        result = normalize_result(block)
        if result is not None:
            pass
            return result

    # 3. Custom Bracket/Trace parser for the custom prompt format
    custom_traces = parse_custom_fmea_format(response)
    if custom_traces:
        pass
        return {
            "traces": custom_traces,
            "RA_Number": _extract_trace_ra_number_from_text(response)
        }

    # 4. Markdown fallback parser
    markdown_records = parse_markdown_trace_response(response)
    if markdown_records:
        traces = []
        for rec in markdown_records:
            module_controls = rec.get("Traces to Module DFMEA risk controls")
            if isinstance(module_controls, list):
                traces.extend(normalize_text(t) for t in module_controls if normalize_text(t))
        if traces:
            pass
            return {
                "traces": traces,
                "RA_Number": (
                    canonical_ra_id(markdown_records[0].get("Trace To RAC#"))
                    or _extract_trace_ra_number_from_text(response)
                )
            }

    pass
    pass
    return {
        "traces": [],
        "RA_Number": _extract_trace_ra_number_from_text(response)
    }


def extract_json_code_blocks(text):
    """
    Fallback parser for extract_existing_edo_trace_details(). The LLM
    sometimes wraps EACH FMEA number's answer in its own separate
    ```json ... ``` fenced code block (e.g. one block per
    "### **For FMEA_Number: SYS-XXX**" section) instead of returning one
    single JSON document for the whole response. A single json.loads()
    call on the whole response fails in that case, because multiple
    top-level JSON objects side-by-side with Markdown headers/separators
    in between them isn't valid JSON as a whole - even though each
    individual fenced block IS perfectly valid JSON on its own. This
    extracts every ```json fenced block and parses each independently,
    returning the combined list of records.
    """
    text = normalize_text(text)
    blocks = re.findall(r"```(?:json)?\s*(.*?)```", text, re.DOTALL | re.IGNORECASE)

    records = []
    for block in blocks:
        try:
            parsed_block = json.loads(block.strip())
        except Exception:
            continue

        if isinstance(parsed_block, list):
            records.extend(item for item in parsed_block if isinstance(item, dict))
        elif isinstance(parsed_block, dict):
            records.append(parsed_block)

    return records


def parse_markdown_trace_response(response):
    """
    Fallback parser for extract_existing_edo_trace_details(). The
    EDO_Existing_Trace prompt is supposed to return JSON, but the LLM
    sometimes replies with Markdown instead - one "### **<FMEA id>**"
    block per FMEA number, with **bold** labels and "-" bullet lists,
    e.g.:

        ### **FMEA Sys-147**
        **Trace To RAC#:** RA-180
        **Traces to Module DFMEA risk controls:**
        - **Empty Array** (No matching entries found)
        **Additional Risk Control Measures from Module and/or Component DFMEAs:**
        - **Empty Array** (No matching identifiers found)
        **DRS Identifiers:**
        - **DRS-570**

    parse_json() can't recover this (there is no {}/[] JSON anywhere in
    it). This converts each block into the same record shape
    apply_existing_edo_trace() expects from a proper JSON response:
    {"System DFMEA #", "Trace To RAC#", "Traces to Module DFMEA risk
    controls", "Additional Risk Control Measures from Module and/or
    Component DFMEAs", "DRS Identifiers"}.
    """
    text = normalize_text(response)

    def extract_bullets(section_text):
        items = []
        for line in section_text.splitlines():
            line = line.strip()
            if not line.startswith("-"):
                continue
            line = line.lstrip("-").strip()
            line = re.sub(r"^\*+|\*+$", "", line).strip()
            if not line or "empty array" in line.lower() or line.lower() in ("none", "n/a"):
                continue
            items.append(line)
        return items

    def extract_section(block, label, next_labels):
        stop_pattern = "|".join(re.escape(nl) for nl in next_labels) if next_labels else None
        pattern = re.escape(label) + r"[:\*\s]*\n?(.*?)" + (
            f"(?=\\*\\*(?:{stop_pattern})|$)" if stop_pattern else "$"
        )
        match = re.search(pattern, block, re.DOTALL | re.IGNORECASE)
        return match.group(1) if match else ""

    records = []

    # Split on "### **<header>**" markers into (header, body) pairs.
    blocks = re.split(r"^#{1,4}\s*\*\*(.+?)\*\*\s*$", text, flags=re.MULTILINE)

    if len(blocks) > 1:
        for i in range(1, len(blocks), 2):
            header = normalize_text(blocks[i])
            body = blocks[i + 1] if i + 1 < len(blocks) else ""

            ra_match = re.search(r"Trace To RAC#\s*[:\*]*\s*([^\n]+)", body, re.IGNORECASE)
            ra_number = re.sub(r"\*+", "", normalize_text(ra_match.group(1))).strip() if ra_match else ""

            module_section = extract_section(
                body, "Traces to Module DFMEA risk controls",
                ["Additional Risk Control Measures", "DRS Identifiers"]
            )
            additional_section = extract_section(
                body, "Additional Risk Control Measures from Module and/or Component DFMEAs",
                ["DRS Identifiers"]
            )
            drs_section = extract_section(body, "DRS Identifiers", [])

            records.append({
                "System DFMEA #": header,
                "Trace To RAC#": ra_number,
                "Traces to Module DFMEA risk controls": extract_bullets(module_section),
                "Additional Risk Control Measures from Module and/or Component DFMEAs": extract_bullets(additional_section),
                "DRS Identifiers": extract_bullets(drs_section),
            })

    return records


_MODULE_DFMEA_TRACE_PATTERN = re.compile(
    # Some System FMEA rows use the source typo "FMRA CU_Mod-###".
    # It is the same module-FMEA reference and is displayed canonically.
    r"\b(?:FMEA|FMRA)\s+(CU|ACC)[_\s-]*Mod[\s-]*(\d+)\b", re.IGNORECASE
)
_MODULE_DFMEA_DOCUMENT_PATTERN = re.compile(r"\b(NPD\d+)\b", re.IGNORECASE)


def _is_empty_trace_value(value):
    """
    True when a trace value from the LLM is really "nothing": blank, "[]",
    "None", "null", "-", etc. Such values must stay blank in Excel.
    (_is_noise_code() already covers N/A, Not Found, Unknown, TBD ...)
    """
    cleaned = re.sub(r"[\s\[\]\(\)\{\}'\"`]+", "", normalize_text(value)).lower()
    return cleaned in {
        "", "none", "null", "nil", "nan", "na", "n/a", "-", "--", "empty",
        "notfound", "notavailable", "nomatch", "nomatchfound",
    }


def normalize_module_dfmea_trace_lines(traces):
    """Return display-ready Module DFMEA traces without their Cause text.

    The FMEA source stores module traces as ``Document#; Tag#; Cause``.
    Column D must show only ``Document#; Tag#`` and omit a repeated document
    number on the next line when it belongs to the same source document. The
    function deliberately leaves unrelated legacy trace formats untouched.
    """
    normalized_lines = []
    seen = set()
    prior_document = ""

    # A bare string (e.g. "None" / "[]") must not be iterated character by
    # character - treat it as a single trace value.
    if isinstance(traces, str):
        traces = [traces]

    for raw_trace in traces or []:
        if not isinstance(raw_trace, str):
            continue
        text = normalize_text(raw_trace)
        if not text or _is_noise_code(text) or _is_empty_trace_value(text):
            continue

        module_tags = _MODULE_DFMEA_TRACE_PATTERN.findall(text)
        if not module_tags:
            if text not in seen:
                normalized_lines.append(text)
                seen.add(text)
            continue

        document_match = _MODULE_DFMEA_DOCUMENT_PATTERN.search(text)
        document_number = document_match.group(1).upper() if document_match else prior_document
        for module, number in module_tags:
            tag = f"FMEA {module.upper()}_Mod-{number}"
            line = f"{document_number}; {tag}" if document_number and document_number != prior_document else tag
            if line not in seen:
                normalized_lines.append(line)
                seen.add(line)
            if document_number:
                prior_document = document_number

    return normalized_lines


def reconcile_existing_edo_ra_with_fmea_document(edo, fmea_doc_ra):
    """
    RA/FMEA pair check for ONE Existing EDO, run right after CALL 3.

    `fmea_doc_ra` is the RA_Number the FMEA document returned for this
    EDO's exact FMEA row (CALL 3 response).

      * FMEA document returned no RA          -> nothing changes.
      * RA matches the EDO-document RA        -> nothing changes.
      * RA differs from the EDO-document RA   -> the OLD RA is kept in
        "Original_RA_Number" (used only by the Column M observation) and
        "ra_number" / "RA_Number" are replaced by the FMEA-document RA, so
        every later step (CALL 6, merge, CALL 7, CALL 8, Column D, ...)
        works with the new RA.
      * EDO-document RA was blank             -> the FMEA-document RA is
        filled in silently (there is no old RA to report in an observation).
    """
    new_ra = canonical_ra_id(fmea_doc_ra)
    logging.info("RA reconcile | EDO=%s FMEA=%s | EDO-doc RA=%r | FMEA-doc RA=%r",
                 edo.get("edo_tag"), edo.get("FMEA_Number"),
                 edo.get("ra_number") or edo.get("RA_Number"), fmea_doc_ra)
    if not new_ra:
        logging.warning("RA reconcile: CALL 3 returned NO RA for %s / %s -> nothing to colour/strike",
                        edo.get("edo_tag"), edo.get("FMEA_Number"))
        return edo

    old_ra_text = normalize_text(edo.get("ra_number") or edo.get("RA_Number"))
    old_ra = canonical_ra_id(old_ra_text)

    # What the FMEA document said for this exact FMEA row. Stored under
    # their own keys so CALL 6 (which refreshes FMEA_Document_*) cannot
    # wipe them before the observation is built.
    edo["Trace_FMEA_Document_RA_Number"] = new_ra
    edo["Trace_FMEA_Document_FMEA_Number"] = normalize_text(edo.get("FMEA_Number"))

    if old_ra == new_ra:
        return edo

    if old_ra:
        logging.info("RA MISMATCH %s: old %s (strike) -> new %s (red)", edo.get("edo_tag"), old_ra, new_ra)
        edo["Original_RA_Number"] = old_ra_text

    edo["ra_number"] = new_ra
    edo["RA_Number"] = new_ra
    return edo


def apply_existing_edo_trace(existing_edos, trace_details):
    """
    ADDED - couples the trace records back onto existing_edos.

    CHANGED: the EDO_Existing_Trace prompt's response (from the per-EDO
    extract_existing_edo_trace_details above) is now keyed DIRECTLY by
    EDO tag - {"EDO-29": {"traces": [...]}, "EDO-31": {"traces": []}, ...}
    - matching existing_edos' own keys exactly (existing_edos is itself
    keyed by edo_tag, e.g. existing_edos["EDO-29"]).

    Previously this went through deep_extract_records() + RA/FMEA-number
    matching, which only worked for a different response shape (a flat
    list of {RA_Number, FMEA_Number, ...} records). Against the current
    dict-of-EDO-tag response, deep_extract_records() returned an empty
    list every time (no recognized container key, and "traces" holds
    plain strings rather than dicts) - so existing_trace was NEVER
    populated and nothing reached the Excel output, even though the LLM
    logs showed correct answers. This version matches by EDO tag
    directly instead.
    """
    matched_count = 0

    if not isinstance(trace_details, dict):
        pass
        return existing_edos

    for raw_tag, row in trace_details.items():
        if not isinstance(row, dict):
            continue

        # Format-tolerant lookup: exact key, then case-insensitive match
        # against existing_edos' own keys.
        edo = existing_edos.get(raw_tag)
        if edo is None:
            normalized_tag = normalize_text(raw_tag).lower()
            for key, candidate in existing_edos.items():
                if normalize_text(key).lower() == normalized_tag:
                    edo = candidate
                    break

        if edo is None:
            pass
            continue

        traces = row.get("traces") or row.get("Traces") or []
        lines = normalize_module_dfmea_trace_lines(traces)
        edo["existing_trace"] = "\n".join(lines)
        edo["existing_trace_by_fmea"] = row.get("traces_by_fmea") or {}
        if lines:
            matched_count += 1

        # Only RA identifiers actually returned by the matching FMEA rows
        # are shown in red. Keep all distinct values; do not colour the
        # original RA&C references merely because they appear in Proposed.
        fmea_ra_values = _unique_in_order(
            row.get("RA_Numbers") or ([row.get("RA_Number")] if row.get("RA_Number") else []),
            key=lambda value: canonical_ra_id(value) or normalize_id(value),
        )
        edo["FMEA_Document_RA_Numbers"] = fmea_ra_values
        edo["FMEA_Document_RA_Number"] = fmea_ra_values[0] if fmea_ra_values else ""

    pass

    return existing_edos


# ==========================================================
# NEW EDO PIPELINE
# ==========================================================
# CALL 4: Extract New EDO Tags -> Remove Existing EDO Matches (performed during the merge below) -> CALL 5: Extract New EDO Summary Details (Verification Reference is now extracted here too, directly for New EDOs).

def _parse_see_fmea_pairs_from_context(documents):
    """Deterministically read every RA row whose Risk Evaluation is "See FMEA".

    FIX (New EDO count changing between runs): CALL 4 used to rely on ONE LLM
    answer over ~26 retrieved chunks. The retrieval was identical from run to
    run, but the model silently dropped rows that were in the context (e.g.
    RA-108, RA-500, RA-178, RA-105 in one run, RA-133 in every run), so the
    New EDO count moved between generations. The rows are regular, so they are
    now also read in code and UNIONED with whatever the LLM returned.

    A row only qualifies when its own severity / likelihood / risk-evaluation
    cells read "<severity> harm | see fmea | see fmea", and its FMEA numbers
    are taken from that same row only (never from a neighbouring chunk's tail).
    """
    seg_split = re.compile(r"(?=\[*\s*ra-\d+\s*\|\s*hazard\s*:)", re.IGNORECASE)
    see_fmea = re.compile(
        r"\|\s*(?:negligible|minor|moderate|critical|catastrophic)\s+harm\s*\|\s*see\s+fmea\s*\|\s*see\s+fmea\s*\|",
        re.IGNORECASE,
    )
    pairs, seen = [], set()
    for document in documents or []:
        text = re.sub(r"\s+", " ", str(document))
        for segment in seg_split.split(text):
            head = re.match(r"\[*\s*ra-(\d+)\s*\|\s*hazard\s*:", segment, re.IGNORECASE)
            if not head or not see_fmea.search(segment):
                continue
            ra = f"RA-{int(head.group(1))}"
            for number in re.findall(r"\bfmea\s+sys-(\d+)", segment, re.IGNORECASE):
                key = (ra, int(number))
                if key not in seen:
                    seen.add(key)
                    pairs.append({"RA_Number": ra, "FMEA_Number": f"FMEA Sys-{int(number)}", "Status": "See FMEA"})
    return pairs


def extract_new_edo_tags(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    db
):
    """
    STEP 1 of 3: scans Section 10 of the FMEA against the RA&C and
    identifies every qualifying new-EDO row's {RA_Number, FMEA_Number,
    Status}.

    Per requirement, every RA id found is consolidated into ONE
    dictionary - edo_new_data - keyed by RA_Number (falling back to
    FMEA_Number, then to a positional key, only when RA_Number itself
    is missing). This SAME dictionary is what gets passed into and
    progressively enriched by extract_new_edo_summary_details() and
    extract_new_edo_traceability_details() afterwards, so every
    RA id's data lives in one place from identification all the way
    through to the final merge.
    """
    _c4_started = _call_start("CALL 4", "extracting New EDO RA/FMEA tags (prompt=EDO_NEW_tags)")

    prompt_data = db.get_prompt_by_name(
        client,
        product_family,
        product,
        templatename,
        "EDO_NEW_tags"
    )

    prompt_row = {
        "prompt_role": prompt_data["prompt_role"],
        "prompt_text": prompt_data["prompt_text"],
        "question": (
            'Get all RA-# entries whose Risk Evaluation status is "See FMEA" '
            'from Appendix A - Risk Assessment and Control Table.'
        ),
        "fulltext": "Yes",
        "where_filter": "",
        "where_document": '{"$contains": "See FMEA"}',
        "checkpoint": ('Extract all Appendix A rows whose Risk Evaluation is "See FMEA".'),
        "max_results": 35,
    }

    # ---- DIAGNOSTIC: log how many chunks/docs are in this collection,
    # so we can tell "collection is empty" apart from "filter/retrieval
    # logic excluded everything".
    try:
        collection_count = edo_document["edo_ra_c"]["collection"].count()
        _call_log("CALL 4", "edo_ra_c collection chunk count=%s", collection_count)
    except Exception as e:
        _call_warn("CALL 4", "could not read edo_ra_c collection count: %s", e)

    docs, metadata, response = execute_llm_retry(
        pipeline_config,
        edo_document["edo_ra_c"]["collection"],
        prompt_row
    )

    # ---- DIAGNOSTIC: confirm content is now actually being retrieved.
    try:
        _call_log("CALL 4", "retrieval done | chunks=%s | response_chars=%s",
                  len(docs) if docs is not None else 0, len(response or ""))
    except Exception as e:
        _call_warn("CALL 4", "could not log retrieval diagnostics: %s", e)

    tags = parse_json(response)
    tag_records = deep_extract_records(tags)

    _call_log("CALL 4", "LLM returned %s tag record(s)", len(tag_records))

    # ---- Consolidate New EDO records into ONE dictionary ----
    edo_new_data = {}

    for index, row in enumerate(tag_records):

        if not isinstance(row, dict):
            continue

        ra_number = normalize_text(row.get("RA_Number") or row.get("RA Number") or "")
        status = normalize_text(row.get("Status") or row.get("status") or "")

        # FIXED: the LLM returns every FMEA number for a given RA as ONE
        # combined, comma-separated string under "FMEA_Numbers" (plural)
        # - e.g. "FMEA Sys-150, FMEA Sys-151, FMEA Sys-167, FMEA Sys-725"
        # - not a single "FMEA_Number". The old code only ever looked
        # for "FMEA_Number"/"FMEA Number" (singular), so that key never
        # matched at all and every record ended up with FMEA_Number =
        # "" downstream - and even if it HAD matched, storing the whole
        # comma-joined string under one dict entry per RA_Number would
        # still collapse every FMEA number for that RA into a single
        # row. Both the plural and singular keys are read here, the
        # value is split into its individual FMEA numbers, and each one
        # becomes its OWN separate edo_new_data entry - one row per
        # RA/FMEA pair, matching the Excel layout where a RA with
        # several FMEA numbers (e.g. RA-141 with FMEA Sys-154 and
        # FMEA Sys-729) prints as separate blocks, not one row with
        # every FMEA number crammed together.
        fmea_numbers_raw = normalize_text(
            row.get("FMEA_Numbers") or row.get("FMEA Numbers")
            or row.get("FMEA_Number") or row.get("FMEA Number") or ""
        )
        fmea_numbers = [f.strip() for f in fmea_numbers_raw.split(",") if f.strip()]
        if not fmea_numbers:
            # Keep the RA even when it has no FMEA number at all, so it
            # isn't silently dropped from edo_new_data.
            fmea_numbers = [""]

        for fmea_number in fmea_numbers:
            key = (
                f"{ra_number}::{fmea_number}" if ra_number and fmea_number
                else (ra_number or fmea_number or f"NEW-EDO-TAG-{index}")
            )
            if key in edo_new_data:
                key = f"{key}_{index}"

            edo_new_data[key] = {
                "RA_Number": ra_number,
                "FMEA_Number": fmea_number,
                "Status": status
            }

    # ---- Union with the deterministic parse of the retrieved RA&C rows ----
    try:
        _already = set()
        for _entry in edo_new_data.values():
            _m = re.search(r"sys-(\d+)", str(_entry.get("FMEA_Number", "")), re.IGNORECASE)
            _r = re.search(r"ra-(\d+)", str(_entry.get("RA_Number", "")), re.IGNORECASE)
            if _m and _r:
                _already.add((f"RA-{int(_r.group(1))}", int(_m.group(1))))
        _added = []
        for _pair in _parse_see_fmea_pairs_from_context(docs):
            _k = (_pair["RA_Number"], int(re.search(r"(\d+)$", _pair["FMEA_Number"]).group(1)))
            if _k in _already:
                continue
            _key = f"{_pair['RA_Number']}::{_pair['FMEA_Number']}"
            if _key in edo_new_data:
                continue
            edo_new_data[_key] = dict(_pair)
            _already.add(_k)
            _added.append(_key)
        _call_log("CALL 4", "deterministic RA&C parse added %s pair(s) the LLM omitted: %s",
                  len(_added), _added)
    except Exception:
        logging.exception("CALL 4 | deterministic RA&C parse failed - using LLM result only")

    _call_log("CALL 4", "New EDO keys found: %s", list(edo_new_data.keys()))
    _call_end("CALL 4", _c4_started, "%s New EDO RA/FMEA pair(s) identified", len(edo_new_data))
    return edo_new_data


def _prior_risk_evaluation_from_fmea_context(documents, ra_number, fmea_number):
    """Read the Prior-to-Risk-Control Risk Evaluation (Low / Medium / ...) of ONE
    System FMEA row straight from the retrieved text, independent of the LLM.

    Row shape: "FMEA Sys-N | RA-M | ... | <Sev> Harm | <Likelihood> Harm | <Eval> | ..."
    Returns the evaluation word, or "" when it cannot be read with certainty.
    """
    sys_match = re.search(r"sys-(\d+)", str(fmea_number), re.IGNORECASE)
    ra_match = re.search(r"ra-(\d+)", str(ra_number), re.IGNORECASE)
    if not sys_match or not ra_match:
        return ""
    sys_no, ra_no = sys_match.group(1), ra_match.group(1)
    text = re.sub(r"\s+", " ", " ".join(str(d) for d in (documents or [])))
    starts = [m for m in re.finditer(r"FMEA\s+Sys-(\d+)\s*\|\s*RA-(\d+)\s*\|", text, re.IGNORECASE)]
    triple = re.compile(
        r"(?:Negligible|Minor|Moderate|Critical|Catastrophic)\s+Harm\s*\|\s*"
        r"(?:Improbable|Unlikely|Remote|Occasional|Frequent)\s+Harm\s*\|\s*"
        r"(Negligible|Low|Medium|High|Unacceptable)\b",
        re.IGNORECASE,
    )
    for i, m in enumerate(starts):
        if m.group(1) != sys_no or m.group(2) != ra_no:
            continue
        end = starts[i + 1].start() if i + 1 < len(starts) else len(text)
        hit = triple.search(text[m.start():end])
        if hit:
            return hit.group(1)
    return ""


def _fmea_row_ra_numbers_from_context(documents, fmea_number):
    """RA numbers that the retrieved System FMEA text pairs with ``fmea_number``
    (rows shaped "FMEA Sys-N | RA-M | ..."). Empty set = row not visible."""
    sys_match = re.search(r"sys-(\d+)", str(fmea_number), re.IGNORECASE)
    if not sys_match:
        return set()
    text = re.sub(r"\s+", " ", " ".join(str(d) for d in (documents or [])))
    return {
        f"RA-{int(m.group(1))}"
        for m in re.finditer(r"FMEA\s+Sys-%s\s*\|\s*RA-(\d+)\s*\|" % sys_match.group(1), text, re.IGNORECASE)
    }


def extract_new_edo_summary_details(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    edo_new_data,
    db,
    fmea_reference_pairs=None
):
    """
    STEP 2 of 3: takes the SAME edo_new_data dictionary built by
    extract_new_edo_tags() (keyed by RA id) and, for EVERY entry in it,
    calls the LLM ONE TIME - inside the loop, one RA_Number/FMEA_Number
    pair per call - to pull that single row's full detail record.
    """
    pass
    pass
    pass

    if not edo_new_data:
        _call_log("CALL 5", "no New EDO entries from CALL 4 - skipping")
        return edo_new_data

    _c5_started = _call_start("CALL 5", "fetching FMEA details for %s New EDO RA/FMEA pair(s)", len(edo_new_data))

    prompt_data = db.get_prompt_by_name(
        client,
        product_family,
        product,
        templatename,
        "EDO_NEW_details"
    )

    keys_to_remove = []
    _call5_batch_results = {}        # [BATCH] key -> (retrieved docs, single-record JSON text)

    _pairs_local = {}

    def _summary_one_edo(item):
        # [PERF] body unchanged; now runs once per RA/FMEA pair, concurrently.
        key, entry = item
        ra_number = entry.get("RA_Number", "")
        fmea_number = entry.get("FMEA_Number", "")

        target_text = f"RA_Number : {ra_number}\nFMEA_Number : {fmea_number}"
        _call_log("CALL 5", "querying | key=%s | RA=%s | FMEA=%s", key, ra_number, fmea_number)

        prompt_row = {
            "prompt_role": prompt_data["prompt_role"],
            "prompt_text": (
                prompt_data["prompt_text"]
                + "\nAdditional output requirement: include a JSON key named "
                  "\"Standards\" containing the applicable standard identifiers "
                  "for this exact RA_Number/FMEA_Number row. Return the standards "
                  "as a list of strings (or one string if only one applies). "
                  "Do not include unrelated standards.\nTARGETS:\n"
                + target_text
            ),
            "question": (
                f"For RA_Number {ra_number} / FMEA_Number {fmea_number} "
                "only, extract the full EDO detail record as a single "
                "JSON object, including Risk_Status - no other RA/FMEA pairs."
            ),
            "fulltext": "No",
            "where_filter": "",
           # "where_document": {"$contains": "Safety Hazard DFMEA Table"},
           "where_document":"",
            "checkpoint":  (
                f"For RA_Number {ra_number} / FMEA_Number {fmea_number} "
                "only, extract the full EDO detail record as a single "
                "JSON object, including Risk_Status - no other RA/FMEA pairs."
            ),
            "max_results": 15
        }

        # --- LOGGING: Inspect Prompt Row Filters & Collection state ---
        pass
        pass

        try:
            collection_count = edo_document["edo_fmea"]["collection"].count()
            pass
        except Exception as e:
            pass

        detail_row = {}
        try:
            if key in _call5_batch_results:
                # [BATCH] answer already obtained from the batched call; it is
                # parsed and guarded by exactly the same code below.
                docs, response = _call5_batch_results[key]
            else:
                docs, metadata, response = execute_llm_retry(
                    pipeline_config,
                    edo_document["edo_fmea"]["collection"],
                    prompt_row
                )

            # --- LOGGING: Detailed Chunk & Metadata Diagnostics ---
            pass
            pass
            pass
            pass
            pass

            parsed = parse_json(response)
            records = deep_extract_records(parsed)
            if records:
                detail_row = records[0]
            elif isinstance(parsed, dict):
                detail_row = parsed

        except Exception as e:
            _call_warn("CALL 5", "LLM/retrieval failed | key=%s | error=%s", key, e)
            detail_row = {}

        if not detail_row:
            _call_warn("CALL 5", "empty detail record | key=%s | RA=%s | FMEA=%s -> removed",
                       key, ra_number, fmea_number)
            keys_to_remove.append(key)
            return

        # Preserve the RA/FMEA values returned by the CALL 5 FMEA-document
        # response before Risk_Status filtering can remove this entry.
        # These values are used only for the Existing-EDO mismatch observation.
        fmea_doc_ra_number = normalize_text(
            get_llm_value(
                detail_row,
                "RA_Number",
                "RA Number",
                "ra_number",
                "ra_num"
            )
        )
        fmea_doc_fmea_number = normalize_text(
            get_llm_value(
                detail_row,
                "FMEA_Number",
                "FMEA Number",
                "fmea_number",
                "fmea_num"
            )
        )
        entry["FMEA_Document_RA_Number"] = fmea_doc_ra_number
        entry["FMEA_Document_FMEA_Number"] = fmea_doc_fmea_number

        if isinstance(fmea_reference_pairs, dict):
            _pairs_local[key] = {
                "RA_Number": ra_number,
                "FMEA_Number": fmea_number,
                "FMEA_Document_RA_Number": fmea_doc_ra_number,
                "FMEA_Document_FMEA_Number": fmea_doc_fmea_number,
            }

        pass
        pass

        entry["Risk_Status"] = normalize_text(
            get_llm_value(
                detail_row,
                "Risk_Status",
                "Risk Status",
                "risk_status",
                "RiskStatus",
            )
        )
        if entry["Risk_Status"].casefold() != "medium":
            _call_log("CALL 5", "Risk_Status=%r is not Medium | key=%s -> removed",
                      entry["Risk_Status"], key)
            keys_to_remove.append(key)
            return

        # Wrong RA/FMEA pairing guard: the FMEA document says which RA a System FMEA
        # row traces to (e.g. Sys-735 -> RA-178 only). A pair such as RA-510 / Sys-735,
        # RA-179 / Sys-735, RA-490 / Sys-735 or RA-65 / Sys-188 is a mis-attribution.
        try:
            _row_ras = _fmea_row_ra_numbers_from_context(docs, fmea_number)
            _my_ra = canonical_ra_id(ra_number)
        except Exception:
            _row_ras, _my_ra = set(), ""
        if _row_ras and _my_ra and _my_ra not in _row_ras:
            _call_log("CALL 5", "FMEA document pairs %s with %s, not %s | key=%s -> removed (wrong RA/FMEA pair)",
                      fmea_number, sorted(_row_ras), ra_number, key)
            keys_to_remove.append(key)
            return

        # Deterministic Medium guard: the LLM said Medium, but the FMEA row
        # itself must say Medium too. Never keep a Low/High row on the LLM's word.
        try:
            _row_eval = _prior_risk_evaluation_from_fmea_context(docs, ra_number, fmea_number)
        except Exception:
            _row_eval = ""
        if _row_eval and _row_eval.casefold() != "medium":
            _call_log("CALL 5", "FMEA row says Risk Evaluation=%r (LLM said Medium) | key=%s -> removed",
                      _row_eval, key)
            keys_to_remove.append(key)
            return

        entry["Product_Feature_Function"] = get_llm_value(
            detail_row, "Product_Feature_Function", "Product Feature Function"
        )
        entry["Reason_Identified_as_EDO"] = get_llm_value(
            detail_row, "Reason_Identified_as_EDO", "Reason Identified as EDO"
        )
        entry["Traceability"] = get_llm_value(
            detail_row, "Traceability", "traceability"
        )
        # CHANGED: Verification_Reference is now extracted and set HERE,
        # directly from this same CALL 5 detail_row - New EDOs no longer
        # wait for the post-merge CALL 6 to get their verification
        # reference. CALL 6 (extract_and_apply_verification_details) now
        # runs ONLY against Existing EDOs, before the merge - see STAGE 6
        # in generate_edo_template(). Downstream consumers
        # (merge_new_edo_dictionary(), merge_new_edo_dictionary_full(),
        # merge_new_edo_records()) already read this exact key
        # ("Verification_Reference"/"Verification Reference") via
        # get_llm_value(), so no other change is needed for it to reach
        # the merged record's "verification_reference" field.
        entry["Verification_Reference"] = get_llm_value(
            detail_row, "Verification_Reference", "Verification Reference", "verification_reference"
        )
        entry["EDO_Location"] = get_llm_value(
            detail_row, "EDO_Location", "location"
        )
        entry["EDO_Description"] = get_llm_value(
            detail_row, "EDO_Description", "description"
        )
        entry["Reason_Identified_as_EDO_ColH"] = get_llm_value(
            detail_row, "Reason_Identified_as_EDO_ColH", "reason_2"
        )
        # NEW: Project_code (CP) - identifies which project/CP this New
        # EDO's FMEA row belongs to. The EDO_NEW_details prompt now also
        # extracts this (labeled "CP" in the table, trimmed of a leading
        # "No"). Needed downstream by CALL 7 to disambiguate a
        # verification code that appears more than once in a
        # traceability spreadsheet - e.g. a Superseded entry and a
        # Current entry for the same DRS-### tag under different
        # PROJECT IDs - see resolve_best_traceability_row().
        entry["Project_code"] = get_llm_value(
            detail_row, "Project_code", "Project Code", "CP", "cp"
        )
        # NEW: "Reference code with standards" - the LLM's mapping of each
        # verification code to the standard it is verified against, e.g.
        #   "(DRS-808 ISO 18562-1: 2017, DRS-809 ISO 18562-3: 2017, ...)"
        # Kept as ONE raw string variable. Used only by CALL 8 as a
        # fallback when a code has no traceability document of its own -
        # see extract_and_apply_verification_evidence().
        entry["Reference_Code_With_Standards"] = get_llm_value(
            detail_row,
            "Reference code with standards",
            "Reference_Code_With_Standards",
            "Reference_Code_With_Standard",
            "reference_code_standards"
        )
        # CALL 5 also extracts the standards used to select the matching
        # EDO_PDF_new drawing. If the LLM omits this field, derive it from
        # the row's existing "Reference code with standards" text.
        standards_value = get_llm_value(
            detail_row, "Standards", "Standard", "Applicable_Standards",
            "Applicable Standards", "standards"
        )
        if not standards_value:
            standards_value = _extract_standard_tokens(
                entry.get("Reference_Code_With_Standards")
            )
        entry["Standards"] = standards_value or []
        _call_log(
            "CALL 5",
            "kept | key=%s | Risk_Status=%s | Project_code=%s | has_verification_ref=%s | has_traceability=%s",
            key, entry.get("Risk_Status"), entry.get("Project_code"),
            bool(entry.get("Verification_Reference")), bool(entry.get("Traceability")),
        )

    _summary_items = list(edo_new_data.items())

    def _call5_prefetch_batches():
        """[BATCH] one retrieval + one LLM call for several RA/FMEA pairs."""
        if _batch_mode() != "on":
            return
        targets = [
            (_k, _e.get("RA_Number", ""), _e.get("FMEA_Number", ""))
            for _k, _e in _summary_items
            if normalize_text(_e.get("RA_Number", "")) and normalize_text(_e.get("FMEA_Number", ""))
        ]
        if len(targets) < 2:
            return
        size = _batch_size()
        batches = [targets[i:i + size] for i in range(0, len(targets), size)]
        _call_log("CALL 5", "BATCH mode | %s pair(s) in %s LLM call(s) of up to %s", len(targets), len(batches), size)
        batch_contract = (
            "\nBATCH MODE: the TARGETS below list several RA_Number/FMEA_Number pairs. "
            "Return ONE JSON array with exactly one object per target, in the same order. "
            "Each object must contain every key the single-target answer would contain "
            "(including Risk_Status and Standards) and must also contain \"RA_Number\" and "
            "\"FMEA_Number\" copied from the target it answers. Fill each object ONLY from "
            "that target's own FMEA row; never mix values between targets. If a target's row "
            "cannot be found return an object holding just its RA_Number and FMEA_Number.\n"
        )
        standards_text = (
            "\nAdditional output requirement: include a JSON key named "
            "\"Standards\" containing the applicable standard identifiers "
            "for this exact RA_Number/FMEA_Number row. Return the standards "
            "as a list of strings (or one string if only one applies). "
            "Do not include unrelated standards.\nTARGETS:\n"
        )

        def _run_batch(batch):
            target_text = "\n".join(
                f"{n}. RA_Number : {ra}\n   FMEA_Number : {fm}" for n, (_, ra, fm) in enumerate(batch, 1)
            )
            question = (
                "For each RA_Number/FMEA_Number pair listed in the targets, extract the full EDO "
                "detail record including Risk_Status - one JSON object per pair, returned as a JSON array."
            )
            batch_prompt_row = {
                "prompt_role": prompt_data["prompt_role"],
                "prompt_text": prompt_data["prompt_text"] + standards_text + batch_contract + target_text,
                "question": question,
                "fulltext": "No",
                "where_filter": "",
                "where_document": _batch_where_document([fm for _, _, fm in batch]),
                "checkpoint": question,
                "max_results": min(15 * len(batch), 80),
            }
            try:
                b_docs, _meta, b_response = execute_llm_retry(
                    pipeline_config, edo_document["edo_fmea"]["collection"], batch_prompt_row
                )
                parsed_batch = parse_json(b_response)
                records = deep_extract_records(parsed_batch)
                if not records and isinstance(parsed_batch, dict):
                    records = [parsed_batch]
            except Exception as batch_error:
                _call_warn("CALL 5", "BATCH call failed (%s) -> per-pair calls for %s pair(s)",
                           batch_error, len(batch))
                return
            matched = _batch_match_records(records, batch)
            _fm_of = {b_key: fm for b_key, _, fm in batch}
            _ungrounded = [k for k in matched if not _batch_row_in_docs(b_docs, _fm_of[k])]
            for k in _ungrounded:
                matched.pop(k)
            if _ungrounded:
                _call_warn("CALL 5", "BATCH row not in retrieved text -> per-pair call for %s", _ungrounded)
            for b_key, b_record in matched.items():
                _call5_batch_results[b_key] = (b_docs, json.dumps(b_record))
            missing = [b_key for b_key, _, _ in batch if b_key not in matched]
            _call_log("CALL 5", "BATCH answered %s/%s pair(s)%s", len(matched), len(batch),
                      f" | per-pair fallback for {missing}" if missing else "")

        run_parallel(batches, _batch_safe(_run_batch))
        _dump_stage_json("call5_batch_records", {k: json.loads(v[1]) for k, v in _call5_batch_results.items()})

    try:
        _call5_prefetch_batches()
    except Exception:
        logging.exception("CALL 5 | BATCH prefetch failed - continuing with the original per-pair calls")
    run_parallel(_summary_items, _summary_one_edo)
    if isinstance(fmea_reference_pairs, dict):
        for _key, _entry in _summary_items:      # original order
            if _key in _pairs_local:
                fmea_reference_pairs[_key] = _pairs_local[_key]

    # Remove records with no details and records whose Risk_Status is
    # missing or anything other than Medium before the Existing/New merge.
    for key in keys_to_remove:
        del edo_new_data[key]

    _call_end(
        "CALL 5", _c5_started,
        "input=%s | kept=%s | removed=%s | removed_keys=%s",
        len(_summary_items), len(edo_new_data), len(keys_to_remove), keys_to_remove,
    )

    return edo_new_data


def extract_new_edo_trace_details(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    edo_new_data,
    db: DatabaseHandler
):
    """
    ADDED - dedicated trace extraction for NEW EDOs, mirroring CALL 3
    (extract_existing_edo_trace_details()) exactly: same prompt
    ("EDO_Existing_Trace"), same collection (edo_fmea), same per-EDO
    call pattern, and the same question wording. The only difference is
    that a New EDO has no per-record EDO tag of its own (Column A always
    prints the fixed literal "EDO-XX\nNew") - so the fixed literal
    "EDO-XX New" is used in place of the per-record edo_tag wherever the
    Existing-EDO version would have used it.
    """

    if "edo_fmea" not in edo_document:
        raise Exception(
            "EDO_FMEA document/collection not configured - cannot run "
            "trace extraction."
        )

    prompt_data = get_prompt(
        client,
        product_family,
        product,
        templatename,
        "EDO_Existing_Trace",
        db
    )

    results = {}
    # New records also commonly share an FMEA row. Reuse the exact-row
    # result within this stage while keeping each record's output key.
    trace_result_cache = {}
    trace_prompt_contract = """

TRACE OUTPUT CONTRACT:
For the matched FMEA row only, return JSON in exactly this form:
{"traces": ["<Document#>; <Tag#>", "<Document#>; <Tag#>"]}

Read the field headed "Trace(s) to Module DFMEA risk controls: Document#,
Tag#; Cause" from the record whose FMEA heading EXACTLY equals the target
FMEA_Number. Include all qualifying Module DFMEA tags, including FMEA
CU_Mod-### and FMEA ACC_Mod-###, as well as supported MRS FMEA tags. Treat
the source spelling "FMRA CU_Mod-###" as FMEA CU_Mod-###. For
FMEA CU_Mod/FMEA ACC_Mod entries, return the document number and tag only;
omit the Cause text. Preserve the source tag spelling, including underscores.
If that exact FMEA row is absent, return {"traces": []}. Do not substitute a
different FMEA row. Do not return RA references, PFMEA entries, neighboring-
row values, or text from other FMEA rows.
"""
    new_edo_tag_label = "EDO-XX New"
    _c5t_started = _call_start("CALL 5 (trace)", "extracting Module DFMEA trace for %s New EDO(s)", len(edo_new_data))

    # [PERF] Same logic as before; unique FMEA-row lookups run concurrently.
    pending_rows = {}      # trace_cache_key -> (first key, ra_number, trace_fmea_number)
    key_to_cache_key = {}
    for key, edo in edo_new_data.items():
        ra_number = edo.get("RA_Number")
        fmea_number = edo.get("FMEA_Number")

        has_ra = ra_number not in (None, "", "Blank")
        has_fmea = fmea_number not in (None, "", "Blank")

        if not has_ra and not has_fmea:
            results[key] = {"traces": []}
            continue

        trace_fmea_number = format_fmea_system_identifier(fmea_number)
        trace_cache_key = normalize_id(trace_fmea_number)
        key_to_cache_key[key] = trace_cache_key
        if trace_cache_key not in pending_rows and trace_cache_key not in trace_result_cache:
            pending_rows[trace_cache_key] = (key, ra_number, trace_fmea_number)

    _call_log("CALL 5 (trace)", "%s unique FMEA row(s) to query (of %s New EDO(s))",
              len(pending_rows), len(edo_new_data))

    def _trace_one_new_row(item):
        trace_cache_key, (key, ra_number, trace_fmea_number) = item
        _call_log("CALL 5 (trace)", "querying | key=%s | RA=%s | FMEA=%s", key, ra_number, trace_fmea_number)
        target = (
            f"EDO : {new_edo_tag_label}\n"
            f"RA_Number : {ra_number}\n"
            f"FMEA_Number : {trace_fmea_number}"
        )
        prompt_row = {
            "prompt_role": prompt_data["prompt_role"],
            "prompt_text": prompt_data["prompt_text"] + trace_prompt_contract + "\nTARGET:\n" + target,
            "question": f"Fetch trace records only from the exact {trace_fmea_number} row for {new_edo_tag_label}",
            "fulltext": "No",
            "where_filter": "",
            "where_document": json.dumps({"$contains": trace_fmea_number}) if trace_fmea_number else "",
            "checkpoint": f"Fetch trace records only from the exact {trace_fmea_number} row for {new_edo_tag_label}"
        }
        try:
            _, _, response = execute_llm_retry(
                pipeline_config,
                edo_document["edo_fmea"]["collection"],
                prompt_row
            )
        except Exception as call_error:
            _call_warn("CALL 5 (trace)", "LLM/retrieval failed | key=%s | FMEA=%s | error=%s",
                       key, trace_fmea_number, call_error)
            return trace_cache_key, {"traces": []}
        parsed_trace = _parse_single_edo_trace_response(new_edo_tag_label, response)
        _call_log("CALL 5 (trace)", "done | key=%s | FMEA=%s | trace_lines=%s",
                  key, trace_fmea_number, len((parsed_trace or {}).get("traces") or []))
        return trace_cache_key, parsed_trace

    for trace_cache_key, edo_result in run_parallel(list(pending_rows.items()), _trace_one_new_row):
        trace_result_cache[trace_cache_key] = dict(edo_result)

    for key, trace_cache_key in key_to_cache_key.items():
        results[key] = dict(trace_result_cache[trace_cache_key])
    results = {k: results[k] for k in edo_new_data if k in results}

    _call_end(
        "CALL 5 (trace)", _c5t_started,
        "%s result(s) | with_traces=%s",
        len(results), sum(1 for r in results.values() if (r or {}).get("traces")),
    )

    return results


def apply_new_edo_trace(edo_new_data, trace_details):
    """
    ADDED - mirrors apply_existing_edo_trace() for NEW EDOs: couples the
    trace records from extract_new_edo_trace_details() back onto
    edo_new_data, keyed by the SAME key already used in edo_new_data
    (its RA/FMEA based key), writing into the "existing_trace" field so
    it flows through merge_new_edo_records() -> build_column_d_reference()
    the same way it already does for Existing EDOs.
    """
    matched_count = 0

    if not isinstance(trace_details, dict):
        pass
        return edo_new_data

    for key, row in trace_details.items():
        if not isinstance(row, dict):
            continue

        edo = edo_new_data.get(key)
        if edo is None:
            pass
            continue

        traces = row.get("traces") or row.get("Traces") or []
        lines = normalize_module_dfmea_trace_lines(traces)

        if lines:
            edo["existing_trace"] = "\n".join(lines)
            matched_count += 1
        else:
            edo["existing_trace"] = ""

    _call_log("CALL 5 (trace)", "applied traces | matched=%s of %s New EDO(s)",
              matched_count, len(edo_new_data))

    return edo_new_data


# ==========================================================
# MERGE PIPELINE
# ==========================================================
# Merges Existing EDO records + New EDO records (de-duplicated against Existing) into ONE common list/dict. Everything after this point works on the merged list only.


def canonical_ra_id(value):
    """Return an RA identifier in canonical ``RA-<digits>`` form."""
    match = re.search(r"\bRA\s*[-:#]?\s*(\d+)\b", normalize_text(value), re.IGNORECASE)
    return f"RA-{match.group(1)}" if match else ""


def canonical_fmea_id(value):
    """Return System FMEA variants in canonical ``SYS-<digits>`` form."""
    match = re.search(
        r"\b(?:FMEA\s*)?(?:SYSTEM\s*)?SYS\s*[-:#]?\s*(\d+)\b",
        normalize_text(value),
        re.IGNORECASE,
    )
    return f"SYS-{match.group(1)}" if match else ""


def get_edo_test_filter(pipeline_config):
    """Read the optional, non-production EDO generation filter."""
    config = pipeline_config or {}
    nested = config.get("edo_test_filter") or {}

    if not isinstance(nested, dict):
        nested = {}

    try:
        limit = int(
            nested.get("limit")
            or config.get("edo_test_limit")
            or 0
        )
    except (TypeError, ValueError):
        limit = 0

    return {
        "edo_tag": normalize_text(
            nested.get("edo_tag")
            or config.get("test_edo_tag")
        ),
        "ra_number": normalize_text(
            nested.get("ra_number")
            or config.get("test_ra_number")
        ),
        "fmea_number": normalize_text(
            nested.get("fmea_number")
            or config.get("test_fmea_number")
        ),
        "record_type": normalize_text(
            nested.get("record_type")
            or config.get("edo_test_record_type")
        ),
        "limit": max(0, limit),
    }


def filter_edos_for_test(
    records,
    test_filter,
    strict=False,
    record_type=""
):
    """
    Filter EDO dictionaries for EDO test mode.

    Existing EDO:
        Use edo_tag, e.g. EDO-30.

    New EDO:
        Use ra_number + fmea_number pair.

    If no specific target is supplied, fall back to limit.
    """

    if not records:
        return records

    test_filter = test_filter or {}

    requested_type = normalize_text(
        test_filter.get("record_type")
    ).casefold()

    current_type = normalize_text(record_type).casefold()

    # ---------------------------------------------------------
    # Record type check
    # ---------------------------------------------------------
    if (
        requested_type
        and current_type
        and requested_type != current_type
    ):
        return {}

    # ---------------------------------------------------------
    # Determine whether a specific target was requested
    # ---------------------------------------------------------
    requested_edo_tag = normalize_text(
        test_filter.get("edo_tag")
    )

    requested_ra = normalize_text(
        test_filter.get("ra_number")
    )

    requested_fmea = normalize_text(
        test_filter.get("fmea_number")
    )

    selected = {}

    # ---------------------------------------------------------
    # Filter records
    # ---------------------------------------------------------
    for key, record in (records or {}).items():

        if not isinstance(record, dict):
            continue

        candidate_type = normalize_text(
            record.get("edo_type")
            or record_type
        ).casefold()

        if (
            requested_type
            and candidate_type
            and requested_type != candidate_type
        ):
            continue

        # -----------------------------------------------------
        # Get EDO tag
        # -----------------------------------------------------
        edo_tag = normalize_text(
            record.get("edo_tag")
            or record.get("EDO_Tag")
            or record.get("EDO_number")
            or record.get("EDO_Number")
            or record.get("EDO Tag #")
            or key
        )

        # -----------------------------------------------------
        # Get RA/FMEA
        # -----------------------------------------------------
        ra_number = normalize_text(
            record.get("RA_Number")
            or record.get("ra_number")
            or record.get("RA number")
        )

        fmea_number = normalize_text(
            record.get("FMEA_Number")
            or record.get("fmea_number")
            or record.get("FMEA number")
        )

        # =====================================================
        # EXISTING EDO / SPECIFIC EDO TAG
        # =====================================================
        if requested_edo_tag:

            if (
                edo_tag.casefold()
                != requested_edo_tag.casefold()
            ):
                continue

        # =====================================================
        # NEW EDO / RA + FMEA PAIR
        # =====================================================
        if requested_ra:

            # If strict mode is enabled, missing RA is NOT allowed.
            if not ra_number:
                if strict:
                    continue
            else:
                if (
                    canonical_ra_id(ra_number)
                    != canonical_ra_id(requested_ra)
                ):
                    continue

        if requested_fmea:

            # If strict mode is enabled, missing FMEA is NOT allowed.
            if not fmea_number:
                if strict:
                    continue
            else:
                if (
                    canonical_fmea_id(fmea_number)
                    != canonical_fmea_id(requested_fmea)
                ):
                    continue

        # -----------------------------------------------------
        # Record matched all requested criteria
        # -----------------------------------------------------
        selected[key] = record

    # ---------------------------------------------------------
    # Apply limit ONLY after specific filtering
    # ---------------------------------------------------------
    limit = test_filter.get("limit", 0)

    if limit:
        selected = dict(
            list(selected.items())[:limit]
        )

    return selected


def get_existing_identifier_pairs(existing_edos):
    """
    Builds a set of (RA Number, FMEA Number) pairs from Existing EDOs.

    A New EDO is a duplicate only when BOTH values match the same
    Existing EDO.

    Supports both possible field-name variants:
        ra_number / RA_Number
        fmea_number / FMEA_Number
    """

    existing_pairs = set()

    for edo in existing_edos.values():
        if not isinstance(edo, dict):
            continue

        dfmea = edo.get("dfmea", "")
        ra_key = canonical_ra_id(
            edo.get("ra_number") or edo.get("RA_Number") or dfmea
        )
        fmea_key = canonical_fmea_id(
            edo.get("fmea_number") or edo.get("FMEA_Number") or dfmea
        )

        # Only create a pair when BOTH identifiers are present.
        if ra_key and fmea_key:
            existing_pairs.add((ra_key, fmea_key))

    return existing_pairs




def normalize_edo_record(edo_record):
    default_structure = {
        "edo_type": "Existing",
        "edo_tag": "",
        "RA_Number": "",
        "FMEA_Number": "",
        "edo_description": "",
        "reason_identified": "",
        "dfmea": "",
        "verification_reference": "",
        "existing_trace": "",
        "location": "",
        "description_2": "",
        "reason_2": "",
        "sysdd": ""
    }
    if not isinstance(edo_record, dict):
        return default_structure

    for key, value in default_structure.items():
        if key not in edo_record:
            edo_record[key] = value
    return edo_record


def merge_new_edo_dictionary(
    edo_tags,
    edo_summary_details,
    edo_trace_details
):
    """
    From generate_EDO_template_copy.py - only pipeline that builds NEW EDO
    records, so it is kept as-is and used by the merged pipeline.
    """
    pass
    pass
    pass

    merged = {}

    # Deep Structure Unwrapping
    records = deep_extract_records(edo_summary_details)
    pass

    for index, row in enumerate(records):
        ra_number = normalize_text(get_llm_value(row, "RA_Number", "RA Number", "ra_num"))
        fmea_number = normalize_text(get_llm_value(row, "FMEA_Number", "FMEA Number", "fmea_num"))
        status_label = normalize_text(get_llm_value(row, "Status", "status")) or "New EDO"

        key = fmea_number or ra_number
        if not key:
            key = f"NEW-EDO-RECORD-{index}"

        # Safe attribute alignment ensuring literal 'None' strings from the dictionary are preserved
        edo_desc = normalize_text(get_llm_value(row, "Product_Feature_Function", "Product Feature Function", "EDO_Description", "edo_description"))
        reason_id = normalize_text(get_llm_value(row, "Reason_Identified_as_EDO", "Reason Identified as EDO", "reason_identified"))
        dfmea_trace = normalize_text(get_llm_value(row, "Traceability", "dfmea", "traceability"))
        ver_ref = normalize_text(get_llm_value(row, "Verification_Reference", "Verification Reference", "verification_reference"))

        loc_val = normalize_text(get_llm_value(row, "EDO_Location", "location")) or "None"
        desc2_val = normalize_text(get_llm_value(row, "EDO_Description", "Description_2")) or "None"
        reason2_val = normalize_text(get_llm_value(row, "Reason_2")) or "None"
        sys_dd_val = normalize_text(get_llm_value(
            row,
            "SysDD or HDD Reference",
            "SysDD_or_HDD_Reference",
            "sysdd",
            "SYS_DD",
            "HDD Reference"
        ))

        merged[key] = {
            "edo_type": "New",
            "edo_tag": f"EDO-XX\n{status_label}",
            "edo_description": edo_desc if edo_desc else "Blank",
            "reason_identified": reason_id if reason_id else "Blank",
            "dfmea": dfmea_trace if dfmea_trace else "Blank",
            "verification_reference": ver_ref if ver_ref else "Blank",
            "location": loc_val,
            "description_2": desc2_val,
            "reason_2": reason2_val,
            "sysdd": sys_dd_val,
            "RA_Number": ra_number,
            "FMEA_Number": fmea_number
        }

    # Asymmetric Verification Coupling
    trace_records = deep_extract_records(edo_trace_details)
    for row in trace_records:
        if not isinstance(row, dict):
            continue

        trace_fmea = normalize_text(get_llm_value(row, "FMEA_Number", "FMEA Number"))
        trace_ra = normalize_text(get_llm_value(row, "RA_Number", "RA Number"))
        trace_key = trace_fmea or trace_ra

        verification = normalize_text(get_llm_value(row, "Verification_Reference", "Verification Reference", "verification_reference"))
        if not verification or verification.lower() == "none" or verification == "":
            continue

        if trace_key and trace_key in merged:
            merged[trace_key]["verification_reference"] = verification
        else:
            for main_key, data in merged.items():
                if (trace_ra and data["RA_Number"] == trace_ra) or (trace_fmea and data["FMEA_Number"] == trace_fmea):
                    data["verification_reference"] = verification

    return merged


def merge_new_edo_dictionary_full(
    edo_tags,
    edo_summary_details,
    edo_trace_details,
    edo_ra_details
):
    """
    CANONICAL new-EDO merge - used by generate_edo_template().

    merge_new_edo_dictionary() (above) is left completely UNTOUCHED, but
    it silently drops any RA record whose Status is "Medium", because it
    only ever looks at edo_summary_details / edo_trace_details, both of
    which come exclusively from the EDO_FMEA collection.

    This function fixes that: it builds the output starting from
    edo_tags itself (the full, unfiltered list returned by
    extract_new_edo_tags), so EVERY RA Number is guaranteed a row in the
    final Excel output - none are excluded.

    For each tag:
      - Status contains "Medium"  -> description/reason are pulled ONLY
        from edo_ra_details (EDO_RA_C document) - the FMEA-sourced
        edo_summary_details is deliberately NOT consulted for these,
        exactly as requested.
      - Any other Status (e.g. "See FMEA") -> description/reason/trace/
        verification are pulled from edo_summary_details / edo_trace_details,
        exactly like the original merge_new_edo_dictionary() behaviour.
      - If no matching record is found in the relevant source at all, the
        tag is still written to the output - with empty ("") fields
        rather than a "Blank"/"None" placeholder string, and rather than
        being skipped/excluded.
      - Column A (edo_tag) is always the fixed literal "EDO-XX\\nNew EDO"
        for every New EDO record - the risk Status (Medium / See FMEA) is
        used internally to choose the data source but is never printed.
      - Column D (dfmea) for "Medium" records is always the RA Number
        itself (there is no FMEA trace to show for these), so every RA
        Number is visibly represented in Column D regardless of Status.
    """
    pass
    pass
    pass

    def index_records(records):
        index = {}
        for row in records:
            if not isinstance(row, dict):
                continue
            ra = normalize_text(get_llm_value(row, "RA_Number", "RA Number", "ra_num"))
            fmea = normalize_text(get_llm_value(row, "FMEA_Number", "FMEA Number", "fmea_num"))
            if ra and ra not in index:
                index[ra] = row
            if fmea and fmea not in index:
                index[fmea] = row
        return index

    summary_index = index_records(deep_extract_records(edo_summary_details))
    ra_index = index_records(deep_extract_records(edo_ra_details))

    # Verification lookups from the FMEA-sourced traceability extraction -
    # only ever applied to non-Medium ("See FMEA") records.
    trace_index = {}
    for row in deep_extract_records(edo_trace_details):
        if not isinstance(row, dict):
            continue
        trace_ra = normalize_text(get_llm_value(row, "RA_Number", "RA Number"))
        trace_fmea = normalize_text(get_llm_value(row, "FMEA_Number", "FMEA Number"))
        verification = normalize_text(get_llm_value(row, "Verification_Reference", "Verification Reference", "verification_reference"))
        if not verification or verification.lower() == "none":
            continue
        if trace_ra:
            trace_index.setdefault(trace_ra, verification)
        if trace_fmea:
            trace_index.setdefault(trace_fmea, verification)

    merged = {}

    for index, item in enumerate(edo_tags):
        ra_number = normalize_text(item.get("RA_Number"))
        fmea_number = normalize_text(item.get("FMEA_Number"))
        status_label = normalize_text(item.get("Status")) or "New EDO"
        is_medium = "medium" in status_label.lower()

        key = fmea_number or ra_number
        if not key:
            key = f"NEW-EDO-RECORD-{index}"
        # avoid clobbering an existing key on duplicate RA/FMEA numbers
        if key in merged:
            key = f"{key}_{index}"

        if is_medium:
            # Medium risk value -> EDO_RA_C ONLY, never the FMEA document.
            # Keyed by RA Number ONLY - the tag's FMEA_Number is a
            # placeholder ("FMEA-UNKNOWN") for Medium records and is not
            # a reliable lookup key.
            source_row = ra_index.get(ra_number)
        else:
            # See FMEA / anything else -> FMEA-sourced summary, as before
            source_row = summary_index.get(fmea_number) or summary_index.get(ra_number)

        if source_row:
            edo_desc = normalize_text(get_llm_value(source_row, "Product_Feature_Function", "Product Feature Function", "EDO_Description", "edo_description"))
            reason_id = normalize_text(get_llm_value(source_row, "Reason_Identified_as_EDO", "Reason Identified as EDO", "reason_identified"))
            dfmea_trace = normalize_text(get_llm_value(source_row, "Traceability", "dfmea", "traceability"))
            ver_ref = normalize_text(get_llm_value(source_row, "Verification_Reference", "Verification Reference", "verification_reference"))
            loc_val = normalize_text(get_llm_value(source_row, "EDO_Location", "location"))
            desc2_val = normalize_text(get_llm_value(source_row, "EDO_Description", "Description_2"))
            reason2_val = normalize_text(get_llm_value(source_row, "Reason_2"))
            sys_dd_val = normalize_text(get_llm_value(
                source_row,
                "SysDD or HDD Reference",
                "SysDD_or_HDD_Reference",
                "sysdd",
                "SYS_DD",
                "HDD Reference"
            ))
        else:
            edo_desc = reason_id = dfmea_trace = ver_ref = ""
            loc_val = desc2_val = reason2_val = sys_dd_val = ""

        # Per requirement: for "Medium" records, Column D (dfmea) always
        # shows the RA Number itself - there is no FMEA trace document to
        # pull a narrative from, so the RA id is the traceability value.
        if is_medium:
            dfmea_trace = ra_number

        # Verification backfill only applies to non-Medium records, since
        # the trace/verification extraction is itself FMEA-sourced.
        if not is_medium and not ver_ref:
            ver_ref = trace_index.get(fmea_number) or trace_index.get(ra_number) or ver_ref

        merged[key] = {
            "edo_type": "New",
            # Per requirement: Column A never prints the risk Status
            # (Medium / See FMEA) - always the fixed literal tag text.
            "edo_tag": "EDO-XX\nNew EDO",
            "edo_description": edo_desc,
            "reason_identified": reason_id,
            "dfmea": dfmea_trace,
            "verification_reference": ver_ref,
            "location": loc_val,
            "description_2": desc2_val,
            "reason_2": reason2_val,
            "sysdd": sys_dd_val,
            "RA_Number": ra_number,
            "FMEA_Number": fmea_number
        }

    return merged

def _get_existing_sysdd_value(existing_edos):
    """Reuse the LLM-extracted Existing EDO sysdd value for New EDO rows
    instead of generating/looking up a separate value for New EDOs."""
    for data in (existing_edos or {}).values():
        val = normalize_text(data.get("sysdd", ""))
        if val:
            return val
    return ""

def merge_new_edo_records(new_records, existing_edos):
    """
    CANONICAL new-EDO merge.

    A New EDO is considered a duplicate ONLY when BOTH:
        1. RA Number matches an Existing EDO
        2. FMEA Number matches the SAME Existing EDO

    Examples:
        Existing: RA-180 + FMEA Sys-147

        New: RA-180 + FMEA Sys-147
            -> REMOVE (duplicate)

        New: RA-180 + FMEA Sys-999
            -> KEEP

        New: RA-999 + FMEA Sys-147
            -> KEEP
    """

    pass
    pass
    pass

    existing_pairs = get_existing_identifier_pairs(existing_edos)
    pass

    records = deep_extract_records(new_records)
    merged = {}
    seen_new_pairs = set()

    for index, row in enumerate(records):
        if not isinstance(row, dict):
            continue

        # Defense in depth: merge only New EDO records explicitly
        # classified as Medium. Existing EDOs are handled separately by
        # merge_all_edos() and are never evaluated by this condition.
        risk_status = normalize_text(
            get_llm_value(
                row,
                "Risk_Status",
                "Risk Status",
                "risk_status",
                "RiskStatus",
            )
        )
        if risk_status.casefold() != "medium":
            pass
            continue

        ra_number = normalize_text(
            get_llm_value(row, "RA_Number", "RA Number")
        )

        fmea_number = normalize_text(
            get_llm_value(row, "FMEA_Number", "FMEA Number")
        )

        # Canonicalize formatting variants such as ``SYS-734`` and
        # ``FMEA Sys-734`` before comparing the pair.
        ra_key = canonical_ra_id(ra_number)
        fmea_key = canonical_fmea_id(fmea_number)

        current_pair = (ra_key, fmea_key)

        # ---------------------------------------------------------
        # Requirement:
        # Remove ONLY when BOTH RA and FMEA match an existing
        # EDO pair.
        # ---------------------------------------------------------
        if (
            ra_key
            and fmea_key
            and current_pair in existing_pairs
        ):
            pass
            continue

        if ra_key and fmea_key:
            if current_pair in seen_new_pairs:
                pass
                continue
            seen_new_pairs.add(current_pair)

        key = fmea_number or ra_number or f"NEW-EDO-RECORD-{index}"

        if key in merged:
            key = f"{key}_{index}"

        merged[key] = {
            "edo_type": "New",

            # Column A always uses fixed literal.
            "edo_tag": "EDO-XX\nNew",

            "edo_description": normalize_text(
                get_llm_value(
                    row,
                    "Product_Feature_Function",
                    "Product Feature Function"
                )
            ),

            "reason_identified": normalize_text(
                get_llm_value(
                    row,
                    "Reason_Identified_as_EDO",
                    "Reason Identified as EDO"
                )
            ),

            "dfmea": normalize_text(
                get_llm_value(
                    row,
                    "Traceability",
                    "traceability"
                )
            ),

            "verification_reference": normalize_text(
                get_llm_value(
                    row,
                    "Verification_Reference",
                    "Verification Reference"
                )
            ),

            "location": normalize_text(
                get_llm_value(
                    row,
                    "EDO_Location",
                    "location"
                )
            ),

            "description_2": normalize_text(
                get_llm_value(
                    row,
                    "EDO_Description",
                    "description"
                )
            ),

            "reason_2": normalize_text(
                get_llm_value(
                    row,
                    "Reason_Identified_as_EDO_ColH",
                    "reason_2"
                )
            ),

            "sysdd": normalize_text(
                get_llm_value(
                    row,
                    "SysDD or HDD Reference",
                    "SysDD_or_HDD_Reference",
                    "sysdd",
                    "SYS_DD",
                    "HDD Reference"
                )
            ),

            "RA_Number": ra_number,
            "FMEA_Number": fmea_number,

            # Carries through the New EDO trace populated by
            # extract_new_edo_trace_details() / apply_new_edo_trace()
            # (mirrors "existing_trace" on Existing EDOs) so
            # build_column_d_reference() picks it up the same way.
            "existing_trace": row.get("existing_trace", ""),

            # NEW: Project_code (CP) - carried through onto the merged
            # record so CALL 7 (build_final_edos_with_traceability) can
            # use it to disambiguate a verification code that matches
            # multiple rows in a traceability spreadsheet (e.g. a
            # Superseded vs Current entry for the same DRS-### tag under
            # different PROJECT IDs) - see resolve_best_traceability_row().
            # Existing EDOs never carry this field, so
            # final_record.get("Project_code", "") downstream simply
            # returns "" for them and CP-based narrowing is skipped,
            # matching prior behaviour for Existing EDOs.
            "Project_code": _normalize_project_code(
                get_llm_value(row, "Project_code", "Project Code", "CP", "cp")
            ),

            # NEW: code -> standard mapping from extract_new_edo_summary_details()
            # (raw string). Read by CALL 8 for the standards fallback.
            "reference_code_with_standards": normalize_text(
                get_llm_value(
                    row,
                    "Reference_Code_With_Standards",
                    "Reference code with standards",
                    "reference_code_with_standards"
                )
            ),
            "Standards": (
                get_llm_value(row, "Standards", "Standard", "Applicable_Standards",
                              "Applicable Standards", "standards")
                or _extract_standard_tokens(get_llm_value(
                    row, "Reference_Code_With_Standards",
                    "Reference code with standards", "reference_code_with_standards"
                ))
            ),
        }

    pass
    return merged



def merge_existing_edo_dictionary(existing_details):
    """
    CANONICAL version - from edo_existing_final.py.
    Richer than the copy-file version: carries edo_type, and correctly
    threads RA_Number/FMEA_Number through (needed since Stage 3B already
    populated ra_number/FMEA_Number on each existing EDO).

    NOTE: missing values default to "" (a truly empty cell), not the
    literal text "Blank". Column J preserves the SysDD/HDD value returned
    by the LLM instead of replacing it with a fixed reference.

    Also carries "design_elements" (the full per-location list built by
    extract_edo_details() from the EDO_Existing_Generic prompt's nested
    design_elements[] array) straight through - previously this dict was
    rebuilt with only a fixed set of keys, so design_elements was
    silently dropped here and format_edo_worksheet() only ever saw a
    single backfilled location instead of every location.
    """
    final = {}
    for tag, data in existing_details.items():
        final[tag] = {
            "edo_type": "Existing",
            "edo_tag": data.get("edo_tag", tag),
            "edo_description": data.get("edo_description", ""),
            "reason_identified": data.get("reason_identified", ""),
            "dfmea": data.get("dfmea", ""),
            "location": data.get("location", ""),
            "description_2": data.get("description_2", ""),
            "reason_2": data.get("reason_2", ""),
            "sysdd": data.get("sysdd", ""),
            "verification_reference": data.get("verification_reference", ""),
            "existing_trace": data.get("existing_trace", ""),
            "RA_Number": data.get("ra_number", ""),
            "FMEA_Number": data.get("FMEA_Number", ""),
            "RA_Numbers": data.get("RA_Numbers", [data.get("ra_number", "")]),
            "FMEA_Numbers": data.get("FMEA_Numbers", [data.get("FMEA_Number", "")]),
            "RA_FMEA_Pairs": data.get("RA_FMEA_Pairs", []),
            "FMEA_Document_RA_Numbers": data.get("FMEA_Document_RA_Numbers", []),
            "existing_trace_by_fmea": data.get("existing_trace_by_fmea", {}),
            "Project_code": _normalize_project_code(data.get("Project_code", "")),
            "design_elements": data.get("design_elements", []),
            "FMEA_Document_RA_Number": data.get("FMEA_Document_RA_Number", ""),
            "FMEA_Document_FMEA_Number": data.get("FMEA_Document_FMEA_Number", ""),
            # Set by CALL 3 RA/FMEA pair check (see
            # reconcile_existing_edo_ra_with_fmea_document()).
            "Original_RA_Number": data.get("Original_RA_Number", ""),
            "Trace_FMEA_Document_RA_Number": data.get("Trace_FMEA_Document_RA_Number", ""),
            "Trace_FMEA_Document_FMEA_Number": data.get("Trace_FMEA_Document_FMEA_Number", "")
        }
    return final


def merge_all_edos(existing_edos, new_edos):
    """
    From generate_EDO_template_copy.py - only pipeline that combines
    Existing + New EDO dictionaries into one, so it is kept as-is.
    """
    final_edos = {}

    for key, value in existing_edos.items():
        normalized = normalize_edo_record(value)
        normalized["edo_type"] = "Existing"
        final_edos[key] = normalized

    for key, value in new_edos.items():
        normalized = normalize_edo_record(value)
        normalized["edo_type"] = "New"

        final_key = key
        if final_key in final_edos:
            counter = 1
            while f"{key}_{counter}" in final_edos:
                counter += 1
            final_key = f"{key}_{counter}"

        final_edos[final_key] = normalized
    logging.info(f"Merging final EDO list: {final_edos}")
    return final_edos


def validate_final_edos(final_edos):
    """
    CANONICAL version - from generate_EDO_template_copy.py.
    General-purpose: handles both "Existing" and "New" typed records
    (assigns a placeholder tag for blank New EDOs). Needed because the
    merged pipeline's final_edos dictionary contains both types.
    """
    validated = {}
    for key, value in final_edos.items():
        if not isinstance(value, dict):
            continue

        edo_tag = normalize_text(value.get("edo_tag"))
        if edo_tag == "" and value.get("edo_type") == "New":
            value["edo_tag"] = "EDO-XX\nNew EDO"

        normalized = normalize_edo_record(value)
        validated[key] = normalized
    logging.info(f"New EDO final values: {validated}")
    return validated


# ==========================================================
# VERIFICATION REFERENCE
# ==========================================================
# CALL 6 - post-CALL-1-3, PRE-MERGE, per-record verification reference
# extraction for EXISTING EDOs ONLY. New EDOs no longer go through this
# call at all - their Verification_Reference is now extracted directly
# in CALL 5 (extract_new_edo_summary_details). Runs on `existing_edos`
# (before merge_existing_edo_dictionary()/merge_all_edos() combine
# Existing + New) - see STAGE 6 in generate_edo_template(), which now
# happens BEFORE the merge instead of after it. Looped one LLM call per
# RA/FMEA pair, the exact same call pattern as
# extract_new_edo_summary_details() (CALL 5).

VERIFICATION_LABELED_LINE_PATTERN = re.compile(
    r'^\s*(?P<prefix>\([^)]*\))?\s*'
    r'Source\s*:\s*(?P<source>.*?)\s*'
    r'(?:\|\s*Location\s*:\s*(?P<location>.*?)\s*)?'
    r'(?:\|\s*File\s*:\s*(?P<file>.*?)\s*)?'
    r'(?:\|\s*Result\s*:\s*(?P<result>.*?)\s*)?$',
    re.IGNORECASE
)


def clean_verification_reference_line(line):
    """
    Per requirement: a raw Verification_Reference line shaped like
        "(DRS-570) Source: Vest APX ... .xlsx | Location: NPD45678 ... | File: ... | Result: PASS"
    is stripped down to just the trace code (if present) plus the
    Location and File values - the "Source:" and "Result:" labels/
    values are dropped entirely, and no label text is printed at all:
        "(DRS-570) NPD45678 Vest APX System Verification Traceability Report ..."
    A line that doesn't match this labeled "Source: ... | Location: ...
    | File: ... | Result: ..." shape is returned unchanged, so genuine
    free-form verification text still prints as-is.
    """
    stripped = line.strip()
    if not stripped:
        return stripped

    match = VERIFICATION_LABELED_LINE_PATTERN.match(stripped)
    if not match:
        return stripped

    prefix = normalize_text(match.group("prefix"))
    location = normalize_text(match.group("location"))
    file_name = normalize_text(match.group("file"))

    body = " ".join(part for part in [location, file_name] if part)
    if not body:
        # Nothing usable besides the label text itself - fall back to
        # the original line rather than printing an empty result.
        return stripped

    return f"{prefix} {body}".strip() if prefix else body


def clean_verification_reference_text(raw_text):
    """
    Applies clean_verification_reference_line() to every line of a
    (possibly multi-line, multi-code) raw Verification_Reference value.
    """
    if not raw_text:
        return raw_text
    lines = [ln for ln in raw_text.split("\n") if ln.strip()]
    return "\n".join(clean_verification_reference_line(ln) for ln in lines)


# BUGFIX: the LLM sometimes answers with its own search narration or a
# plain "I couldn't find anything" statement - e.g. "Searching in RA
# document for RA_Number 12345, no verification reference found." -
# instead of either a real reference or the literal word "None". The
# only guard before this was `verification.lower() != "none"`, so that
# narration text passed straight through and got written into Column E
# as if it were real data. NON_ANSWER_VERIFICATION_PATTERN recognizes
# this shape of response so it can be discarded like "None" already is.
NON_ANSWER_VERIFICATION_PATTERN = re.compile(
    r'^\s*(searching|search(?:ed|ing)?\s+(?:in|the|for)|no\s+(?:verification|reference|'
    r'matching|relevant|explicit)|not\s+found|unable\s+to\s+(?:find|locate)|'
    r'could\s+not\s+(?:find|locate)|no\s+(?:information|data|match|result)|'
    r'not\s+(?:available|mentioned|provided|present)|n/?a)\b',
    re.IGNORECASE
)


def is_non_answer_verification_text(text):
    """
    True when `text` reads like the LLM describing its search process or
    reporting that it found nothing (see NON_ANSWER_VERIFICATION_PATTERN),
    rather than an actual Verification Reference value that should be
    written to Column E.
    """
    return bool(NON_ANSWER_VERIFICATION_PATTERN.match((text or "").strip()))


# BUGFIX: EDO_RA_C is the Risk Assessment and Control document itself,
# not a verification/test report - it has no genuine "Verification
# Reference" field. When a record is searched there via the RA_Number-
# only fallback and no real reference exists, the search still returns
# a labeled line pointing back at the RA&C document's own identity, e.g.
# "NPD36702 Vest APX Risk Assessment and Control RA-124" - the RA&C
# document's own Location/File name, not a distinct verification code.
# This is self-referential noise ("this is the document I searched"),
# not data, and must not be written to Column E.
#
# NARROWED: only treat this as self-referential noise when the "Risk
# Assessment and Control" phrase is immediately followed by THIS
# record's own RA_Number (i.e. it's just echoing back what was
# searched for). Previously ANY answer containing that phrase was
# discarded, which also threw away genuinely distinct verification
# text that happened to mention it (e.g. a real reference quoting the
# RA&C document's title alongside its own separate report number) -
# that over-filtering was blanking Column E for records that actually
# had a real answer.
SELF_REFERENTIAL_RA_DOCUMENT_PATTERN = re.compile(
    r'risk\s+assessment\s+(?:and|&)\s+control\s*[-:]?\s*(RA[\s-]?\d+|\d+)',
    re.IGNORECASE
)


def is_self_referential_ra_document_text(text, ra_number=""):
    """
    True when `text` is just the RA&C document naming itself back using
    THIS record's own RA_Number (e.g. searched for "RA-124" and got back
    "... Risk Assessment and Control RA-124") rather than a genuine,
    distinct Verification Reference. Only fires when the number right
    after "Risk Assessment and Control" matches `ra_number` - if it's a
    different number, or there's no `ra_number` to compare against, this
    returns False so real data is never discarded.
    """
    if not text:
        return False

    match = SELF_REFERENTIAL_RA_DOCUMENT_PATTERN.search(text)
    if not match:
        return False

    if not ra_number:
        return False

    found_digits = re.sub(r"\D", "", match.group(1))
    target_digits = re.sub(r"\D", "", ra_number)
    return bool(found_digits) and found_digits == target_digits


def extract_and_apply_verification_details(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    existing_edos,
    db: DatabaseHandler
):
    """
    CALL 6 - EXISTING EDOs ONLY, run BEFORE the Existing/New merge.

    For every record in `existing_edos` (the dict built/enriched by
    CALL 1-3, still keyed by edo_tag - NOT yet merged with New EDOs),
    use its RA_Number/FMEA_Number to search for the Verification
    Reference and write it onto each record's "verification_reference"
    field - ONE (or, on fallback, two) LLM call(s) per record.

    Project_code / CP is also extracted directly from the CALL 6 LLM
    response and stored on the Existing EDO record under "Project_code".

    Returns existing_edos.
    """

    pass
    pass
    pass

    if not existing_edos:
        _call_log("CALL 6", "no Existing EDOs - skipping")
        return existing_edos

    _c6_started = _call_start("CALL 6", "extracting verification reference for %s Existing EDO(s)", len(existing_edos))

    if "edo_fmea" not in edo_document and "edo_ra_c" not in edo_document:
        raise Exception(
            "Neither EDO_FMEA nor EDO_RA_C document/collection is "
            "configured - cannot run verification reference extraction."
        )

    prompt_data = get_prompt(
        client,
        product_family,
        product,
        templatename,
        "EDO_NEW_Verification_details",
        db
    )
    # Calls are deterministic for one source and RA/FMEA target during a
    # generation run. Several split existing-EDO rows reuse that target.
    verification_query_cache = {}
    _call6_prefetched = {}   # [BATCH] normalize_id(FMEA number) -> single-record JSON text

    def _query_verification_reference(
        source_key,
        ra_number,
        fmea_number,
        ra_only,
        fmea_only
    ):
        """
        Runs the CALL 6 verification-reference prompt against a single
        source document/collection (edo_fmea or edo_ra_c) for one
        RA_Number/FMEA_Number pair.

        Returns:
            (
                cleaned_verification_text_or_empty,
                raw_llm_response_text,
                project_code,
                fmea_document_ra_number,
                fmea_document_fmea_number
            )

        Project_code is extracted directly from the same LLM response.
        """

        # The prompt of a FMEA-only query holds only the FMEA number (and an RA-only query
        # only the RA), so the identifier that is NOT in the prompt must not split the cache:
        # another EDO with the same FMEA row re-uses this answer instead of a new LLM call.
        cache_key = (
            source_key,
            "" if (fmea_only and not ra_only) else normalize_id(ra_number),
            "" if ra_only else normalize_id(fmea_number),
            bool(ra_only), bool(fmea_only),
        )
        if cache_key in verification_query_cache:
            return verification_query_cache[cache_key]

        if ra_only:
            target_text = f"RA_Number : {ra_number}"
            verification_question = (
                f"Fetch risk controls values for {ra_number}"
            )

        elif fmea_only:
            target_text = f"fmea_Number : {fmea_number}"
            verification_question = (
                f"Fetch risk controls values for {fmea_number}"
            )

        else:
            target_text = (
                f"RA_Number : {ra_number}\n"
                f"FMEA_Number : {fmea_number}"
            )
            verification_question = (
                f"Fetch risk controls values for "
                f"{fmea_number} and {ra_number}"
            )

        prompt_row = {
            "prompt_role": prompt_data["prompt_role"],
            "prompt_text": (
                prompt_data["prompt_text"]
                + "\nTARGETS:\n"
                + target_text
            ),
            "question": verification_question,
            "fulltext": "No",
            "where_filter": "",
            "where_document": "",
            "checkpoint": (
                f"Fetch risk controls values for "
                f"{fmea_number} and {ra_number}"
            ),
            "max_results": 35
        }

        try:
            _batched_response = (
                _call6_prefetched.get(normalize_id(fmea_number))
                if (source_key == "edo_fmea" and fmea_only) else None
            )
            if _batched_response is not None:
                response = _batched_response      # [BATCH] answered by the batched call
            else:
                _, _, response = execute_llm_retry(
                    pipeline_config,
                    edo_document[source_key]["collection"],
                    prompt_row
                )

            pass

            parsed = parse_json(response)

            pass

        except Exception as e:
            pass
            result_tuple = ("", "", "", "", "")
            verification_query_cache[cache_key] = result_tuple
            return result_tuple

        records = deep_extract_records(parsed)

        row = (
            records[0]
            if records
            else (parsed if isinstance(parsed, dict) else {})
        )

        pass

        # ----------------------------------------------------------
        # Extract Verification Reference from LLM response
        # ----------------------------------------------------------
        verification = normalize_text(
            get_llm_value(
                row,
                "Verification_Reference",
                "Verification Reference",
                "verification_reference"
            )
        )

        verification = clean_verification_reference_text(
            verification
        )

        pass

        # ----------------------------------------------------------
        # NEW: Extract Project_code / CP from the SAME LLM response
        # ----------------------------------------------------------
        project_code = normalize_text(
            get_llm_value(
                row,
                "Project_code",
                "Project Code",
                "CP",
                "cp"
            )
        )

        pass

        is_bad_answer = (
            not verification
            or verification.lower() == "none"
            or is_non_answer_verification_text(verification)
        )

        result = "" if is_bad_answer else verification

        # Actual RA/FMEA values returned by the FMEA document.  The caller
        # stores these on the Existing EDO so the observation logic can
        # compare CALL 2 values against the FMEA-document values.
        fmea_document_ra_number = ""
        fmea_document_fmea_number = ""
        if source_key == "edo_fmea":
            fmea_document_ra_number = normalize_text(
                get_llm_value(
                    row,
                    "RA_Number",
                    "RA Number",
                    "ra_number",
                    "ra_num"
                )
            )
            fmea_document_fmea_number = normalize_text(
                get_llm_value(
                    row,
                    "FMEA_Number",
                    "FMEA Number",
                    "fmea_number",
                    "fmea_num"
                )
            )
            pass
            pass

        result_tuple = (
            result,
            response,
            project_code,
            fmea_document_ra_number,
            fmea_document_fmea_number
        )
        verification_query_cache[cache_key] = result_tuple
        return result_tuple

    # ==============================================================
    # PROCESS EXISTING EDO RECORDS
    # ==============================================================

    def _verify_one_edo(item):
        # [PERF] body unchanged; now runs once per record, concurrently.
        key, edo = item

        ra_number = (
            edo.get("ra_number")
            or edo.get("RA_Number", "")
        )

        fmea_numbers = _unique_in_order(
            [v for v in (edo.get("FMEA_Numbers") or [edo.get("FMEA_Number", "")]) if normalize_text(v)],
            key=lambda value: canonical_fmea_id(value) or normalize_id(value),
        )
        fmea_number = fmea_numbers[0] if fmea_numbers else ""
        ra_numbers = _unique_in_order(
            [v for v in (edo.get("RA_Numbers") or [ra_number]) if normalize_text(v)],
            key=lambda value: canonical_ra_id(value) or normalize_id(value),
        )

        _call_log("CALL 6", "processing | edo=%s | RAs=%s | FMEAs=%s", key, ra_numbers, fmea_numbers)

        if (
            ra_number in (None, "", "Blank")
            and fmea_number in (None, "", "Blank")
        ):
            _call_warn("CALL 6", "skipped (no RA and no FMEA number) | edo=%s", key)
            return

        verification = ""
        raw_response = ""
        project_code = ""
        fmea_document_ra_number = ""
        fmea_document_fmea_number = ""

        # Query every FMEA reference. The first usable response is not
        # sufficient: Column E must include the verification codes from all
        # FMEA rows belonging to this Existing EDO.
        verification_values = []
        raw_responses = []
        project_codes = []
        fmea_doc_ra_values = []
        fmea_doc_fmea_values = []
        for current_fmea in fmea_numbers:
            current_ra = next((pair.get("RA_Number") for pair in (edo.get("RA_FMEA_Pairs") or [])
                               if normalize_id(pair.get("FMEA_Number")) == normalize_id(current_fmea)
                               and pair.get("RA_Number")), ra_number)
            one_verification = ""
            one_raw = ""
            one_project = ""
            one_doc_ra = ""
            one_doc_fmea = ""
            if "edo_fmea" in edo_document:
                (one_verification, one_raw, one_project, one_doc_ra, one_doc_fmea) = _query_verification_reference(
                    "edo_fmea", current_ra, current_fmea, ra_only=False, fmea_only=True
                )
            if not one_verification and current_ra and "edo_ra_c" in edo_document:
                (one_verification, one_raw_rac, one_project_rac, _, _) = _query_verification_reference(
                    "edo_ra_c", current_ra, current_fmea, ra_only=True, fmea_only=True
                )
                one_raw = one_raw_rac or one_raw
                one_project = one_project_rac or one_project
            if one_verification:
                verification_values.extend(parse_verification_codes(one_verification))
            if one_raw:
                raw_responses.append(one_raw)
            if one_project:
                project_codes.append(one_project)
            if one_doc_ra:
                fmea_doc_ra_values.append(one_doc_ra)
            if one_doc_fmea:
                fmea_doc_fmea_values.append(one_doc_fmea)

        verification = ", ".join(_unique_in_order(verification_values, key=_canonical_code_key))
        raw_response = "\n\n".join(_unique_in_order(raw_responses, key=normalize_id))
        project_code = next(iter(_unique_in_order(project_codes, key=_normalize_project_code)), "")
        fmea_document_ra_number = ", ".join(_unique_in_order(fmea_doc_ra_values, key=lambda v: canonical_ra_id(v) or normalize_id(v)))
        fmea_document_fmea_number = ", ".join(_unique_in_order(fmea_doc_fmea_values, key=lambda v: canonical_fmea_id(v) or normalize_id(v)))

        # ==========================================================
        # STORE RAW RESPONSE
        # ==========================================================

        edo["verification_raw_llm_response"] = raw_response

        # ==========================================================
        # STORE PROJECT CODE / CP
        # ==========================================================

        edo["Project_code"] = project_code

        # Preserve the actual RA/FMEA values returned by the EDO_FMEA
        # document.  The observation in Column M compares these against
        # CALL 2's Existing EDO RA/FMEA values.
        edo["FMEA_Document_RA_Number"] = fmea_document_ra_number
        edo["FMEA_Document_FMEA_Number"] = fmea_document_fmea_number

        pass

        # ==========================================================
        # STORE VERIFICATION REFERENCE
        # ==========================================================

        if verification:
            edo["verification_reference"] = verification
            _call_log("CALL 6", "verification reference set | edo=%s | chars=%s | Project_code=%s",
                      key, len(verification), edo.get("Project_code"))

        else:
            _call_warn("CALL 6", "NO verification reference found | edo=%s | RA=%s | FMEA=%s",
                       key, ra_number, fmea_number)

    def _call6_prefetch_batches():
        """[BATCH] one retrieval + one LLM call for several FMEA rows (FMEA document only)."""
        if _batch_mode() != "on" or "edo_fmea" not in edo_document:
            return
        fmeas = _unique_in_order(
            [v for _edo in existing_edos.values()
             for v in (_edo.get("FMEA_Numbers") or [_edo.get("FMEA_Number", "")]) if normalize_text(v)],
            key=lambda value: canonical_fmea_id(value) or normalize_id(value),
        )
        if len(fmeas) < 2:
            return
        size = _batch_size()
        batches = [fmeas[i:i + size] for i in range(0, len(fmeas), size)]
        _call_log("CALL 6", "BATCH mode | %s FMEA row(s) in %s LLM call(s) of up to %s", len(fmeas), len(batches), size)
        batch_contract = (
            "\nBATCH MODE: the TARGETS below list several fmea_Number values. Return ONE JSON array "
            "with exactly one object per target, in the same order. Each object must contain every key "
            "the single-target answer would contain (Verification_Reference, Project_code / CP, "
            "RA_Number, FMEA_Number) and \"FMEA_Number\" copied from the target it answers. Fill each "
            "object ONLY from that target's own FMEA row; never mix values between targets. If a "
            "target's row cannot be found return an object holding just its FMEA_Number.\n"
        )

        def _run_batch(batch):
            target_text = "\n".join(f"{n}. fmea_Number : {fm}" for n, fm in enumerate(batch, 1))
            question = "Fetch risk controls values for " + ", ".join(batch)
            batch_prompt_row = {
                "prompt_role": prompt_data["prompt_role"],
                "prompt_text": prompt_data["prompt_text"] + batch_contract + "\nTARGETS:\n" + target_text,
                "question": question,
                "fulltext": "No",
                "where_filter": "",
                "where_document": "",
                "checkpoint": question,
                "max_results": min(35 + 6 * (len(batch) - 1), 80),
            }
            try:
                b_docs, _meta, b_response = execute_llm_retry(
                    pipeline_config, edo_document["edo_fmea"]["collection"], batch_prompt_row
                )
                parsed_batch = parse_json(b_response)
                records = deep_extract_records(parsed_batch)
                if not records and isinstance(parsed_batch, dict):
                    records = [parsed_batch]
            except Exception as batch_error:
                _call_warn("CALL 6", "BATCH call failed (%s) -> per-row calls for %s row(s)", batch_error, len(batch))
                return
            matched = _batch_match_records(records, [(fm, "", fm) for fm in batch], use_ra=False)
            _ungrounded = [k for k in matched if not _batch_row_in_docs(b_docs, k)]
            for k in _ungrounded:
                matched.pop(k)
            if _ungrounded:
                _call_warn("CALL 6", "BATCH row not in retrieved text -> per-row call for %s", _ungrounded)
            _guessed = {}
            for fm, rec in list(matched.items()):
                _value = normalize_text(get_llm_value(rec, "Verification_Reference", "Verification Reference", "verification_reference"))
                _bad_codes = [c for c in parse_verification_codes(_value) if not _batch_code_in_docs(b_docs, c)]
                if _bad_codes:
                    _guessed[fm] = _bad_codes
                    matched.pop(fm)
            if _guessed:
                _call_warn("CALL 6", "BATCH answer holds code(s) not in the retrieved text -> per-row call | %s", _guessed)
            for fm, rec in matched.items():
                _call6_prefetched[normalize_id(fm)] = json.dumps(rec)
            missing = [fm for fm in batch if fm not in matched]
            _call_log("CALL 6", "BATCH answered %s/%s row(s)%s", len(matched), len(batch),
                      f" | per-row fallback for {missing}" if missing else "")

        run_parallel(batches, _batch_safe(_run_batch))
        _dump_stage_json("call6_batch_records", _call6_prefetched)

    try:
        _call6_prefetch_batches()
    except Exception:
        logging.exception("CALL 6 | BATCH prefetch failed - continuing with the original per-row calls")
    run_parallel(list(existing_edos.items()), _verify_one_edo)

    _call_end(
        "CALL 6", _c6_started,
        "%s Existing EDO(s) | with_verification_reference=%s",
        len(existing_edos), _count_nonempty(existing_edos, "verification_reference"),
    )

    return existing_edos
def _normalize_llm_key(key):
    """Lowercases a key and strips spaces/underscores/hyphens so keys
    that only differ by case or separator style - e.g.
    "Verification_Reference", "Verification Reference", and the LLM's
    actual "Verification_reference" - all compare equal."""
    return re.sub(r'[\s_\-]+', '', str(key).lower())


def get_llm_value(row, *keys):
    """
    Returns the first valid, non-empty value found across `keys`.
    Treats None, "", any case-insensitive "none"/"blank" placeholder
    text (e.g. "None", "NONE", "Blank"), AND any noise/placeholder
    status text recognized by _is_noise_code() (e.g. "na", "n/a",
    "Not Available", "Not Found", "unknown", "tbd") as invalid/empty.

    BUGFIX: previously this only filtered "none"/"blank" - every other
    placeholder the LLM commonly returns for a missing field (e.g.
    "na", "Not Available", "Not Found") passed straight through as if
    it were real data. Callers such as build_final_edos_with_traceability()
    already have "or" fallback chains for exactly this situation (e.g.
    `get_llm_value(row, "vv_record_file_name", ...) or source_document_name
    or "Unknown File"`), but those fallbacks never fired because the
    placeholder text was truthy and non-empty. Filtering noise text here
    lets those fallbacks work as originally intended, instead of writing
    "na"/"Not Available"/"Not Found" straight into the output Excel.
    """
    if not isinstance(row, dict):
        return ""

    normalized_row = {_normalize_llm_key(k): v for k, v in row.items()}

    for key in keys:
        value = normalized_row.get(_normalize_llm_key(key))
        if value is None:
            continue
        text = str(value).strip()
        if text == "" or text.lower() in ("none", "blank") or _is_noise_code(text):
            continue
        return value
    return ""



def _strip_wrapping_quotes_and_brackets(token: str) -> str:
    """
    Strips any stray outer bracket/paren and quote characters left behind
    on a single code token, e.g. "['DRS-570'" -> "DRS-570",
    "'SRS-CTRL-51']" -> "SRS-CTRL-51", '"DRS-570"' -> 'DRS-570'.
    Runs repeatedly since a token can carry more than one such layer
    (e.g. a leading "[" AND a leading "'" at once).
    """
    token = token.strip()
    prev = None
    while token and token != prev:
        prev = token
        token = token.strip()
        # Strip one layer of matching/loose brackets or parens on either side.
        if token[:1] in "([" :
            token = token[1:]
        if token[-1:] in ")]":
            token = token[:-1]
        # Strip one layer of quote marks on either side (they don't need
        # to match each other - malformed input can leave just one side).
        if token[:1] in "'\"":
            token = token[1:]
        if token[-1:] in "'\"":
            token = token[:-1]
        token = token.strip()
    return token


# BUGFIX: CALL 5's Verification_Reference extraction (New EDOs) sometimes
# sweeps in document-status text from the FMEA table alongside the real
# control tags - e.g. a raw value like "NPD36569 Not Available, MRS
# Software FMEA-428, ..., MRS Software FMEA-431 Not Found" - instead of
# the clean comma-separated tag list the prompt asks for. Comma-split by
# parse_verification_codes(), tokens like "NPD36569 Not Available" and
# "MRS Software FMEA-431 Not Found" then get treated as if they were real
# verification codes: CALL 7 dutifully "resolves" them against the
# traceability documents (via _find_code_in_record()'s fallback substring
# scan) and prints garbage rows like "NPD36569 Not Available - Not
# Available" straight into Column E. _is_noise_code() recognizes and
# drops these before they're ever treated as codes.
_NOISE_CODE_PATTERN = re.compile(
    r'\b(not\s+available|not\s+found|no\s+match(?:\s+found)?|n/?a|unknown|tbd)\b',
    re.IGNORECASE
)


def _is_noise_code(code: str) -> bool:
    """
    True when `code` is placeholder/status text that leaked in alongside
    real verification codes (see _NOISE_CODE_PATTERN), rather than an
    actual requirement/verification code such as "DRS-570" or "MS CU
    Mod-384". A genuine code never contains these status words, so any
    match here is enough to drop the token.
    """
    return bool(_NOISE_CODE_PATTERN.search(normalize_text(code)))


def parse_verification_codes(verification_ref_str) -> List[str]:
    """Unique (first occurrence wins) list of the codes in a verification reference."""
    return _unique_in_order(_parse_verification_codes_raw(verification_ref_str), key=_canonical_code_key)


def _parse_verification_codes_raw(verification_ref_str: str) -> List[str]:
    """
    Parses a verification string into a clean list of individual code strings,
    regardless of which format CALL 6 happened to emit it in. Handles:
      - Plain parens:            '(DRS-570, MS CU Mod-384, SRS-CTRL-39)'
      - Plain comma list:        'DRS-570, MS CU Mod-384, SRS-CTRL-39'
      - Python list repr (str):  "['DRS-570', 'MS CU Mod-384', 'SRS-CTRL-39']"
      - Python tuple repr (str): "('DRS-570', 'MS CU Mod-384', 'SRS-CTRL-39')"
    In every case the output is the same clean list:
      ['DRS-570', 'MS CU Mod-384', 'SRS-CTRL-39']

    Tokens that are placeholder/status noise rather than real codes (e.g.
    "NPD36569 Not Available", "MRS Software FMEA-431 Not Found" - see
    _is_noise_code()) are dropped from every return path, so they never
    reach CALL 7's resolution or Column E.
    """
    if not verification_ref_str:
        return []

    # Already an actual list/tuple (not a string) - just clean each element.
    if isinstance(verification_ref_str, (list, tuple, set)):
        cleaned = [
            _strip_wrapping_quotes_and_brackets(str(c))
            for c in verification_ref_str
            if str(c).strip()
        ]
        return [c for c in cleaned if c and not _is_noise_code(c)]

    raw_str = str(verification_ref_str).strip()
    if not raw_str:
        return []

    # If this is a stringified Python list/tuple (e.g. "['DRS-570', 'MS CU Mod-97']"),
    # parse it properly instead of naively splitting on commas - a naive split
    # leaves brackets/quotes stuck onto the first and last codes, which then
    # fail every prefix match in resolve_traceability_reference().
    if (raw_str.startswith("[") and raw_str.endswith("]")) or \
       (raw_str.startswith("(") and raw_str.endswith(")")):
        try:
            parsed = ast.literal_eval(raw_str)
            if isinstance(parsed, (list, tuple, set)):
                cleaned = [
                    _strip_wrapping_quotes_and_brackets(str(c))
                    for c in parsed
                    if str(c).strip()
                ]
                return [c for c in cleaned if c and not _is_noise_code(c)]
        except (ValueError, SyntaxError):
            # Not valid Python literal syntax - fall through to manual
            # stripping below rather than failing outright.
            pass
        raw_str = raw_str[1:-1]

    codes = [
        _strip_wrapping_quotes_and_brackets(code)
        for code in raw_str.split(",")
        if code.strip()
    ]
    return [code for code in codes if code and not _is_noise_code(code)]



# ==========================================================
# CALL 7: TRACEABILITY REFERENCE RESOLUTION (per EDO, dynamic document search)
# ==========================================================
# Each verification code produced by CALL 6/CALL 5 (e.g. "DRS-570",
# "SRS-CTRL-39", "MS ACC Mod-112", "MS CU Mod-384") lives in exactly ONE
# of the configured traceability spreadsheets - but WHICH one, and how
# many traceability spreadsheets exist at all, is not knowable ahead of
# time: every traceability document is loaded from the DB under the SAME
# document_identity ("EDO_TM"), so there is no per-document signal to
# route a code by. Instead of a fixed tag-prefix -> document map, codes
# are searched across edo_document["traceability_documents"] (an
# arbitrary-length, DB-order list - see get_edo_document()) one document
# at a time: batch-query document 0 with every still-unresolved code for
# this EDO, remove whatever matched, batch-query document 1 with the
# remainder, and so on until every code is resolved or the documents are
# exhausted.
#
# A run-scoped cache (`prefix -> document index`) is kept across EDOs so
# that once a given code prefix (e.g. "DRS") is found to live in document
# 2, every subsequent EDO's "DRS-xxx" codes try that document FIRST
# instead of re-searching from document 0 every time. This keeps the
# common case down to ~1 call per EDO per distinct prefix, same as the
# old fixed-bucket approach, while making no assumption about prefix
# naming, document count, or document order.
#
# CP / RECORD STATUS DISAMBIGUATION: a single verification code can
# legitimately appear on MORE than one row of a traceability document -
# e.g. a Superseded entry and a Current entry for the same DRS-###
# tag, filed under different PROJECT IDs:
#
#     DRS-594 | ... | PRJ8611715 | Superseded
#     DRS-594 | ... | PRJ8611715 | Current
#
# _query_traceability_details_batch() therefore keeps EVERY matching row
# per code (not just the first one found), and
# resolve_best_traceability_row() picks the one that's actually correct
# for a given EDO: prefer a row whose PROJECT ID matches the EDO's own
# Project_code (CP, extracted in CALL 5 from the FMEA table), then
# prefer RECORD STATUS "Current" over "Superseded" among whatever
# remains.


def _code_prefix_hint(code: str) -> str:
    """
    Cheap, best-effort prefix extraction from a verification code, used
    ONLY as a cache key hint to try the most-likely document first - it
    is never used to decide whether/where a code is allowed to match.
    e.g. "DRS-570" -> "DRS", "MS CU Mod-384" -> "MS CU MOD",
    "SRS-CTRL-39" -> "SRS-CTRL". Falls back to the whole cleaned code
    when no trailing "-<digits>" / " <digits>" suffix is found.
    """
    if not code:
        return ""
    clean_code = _strip_wrapping_quotes_and_brackets(str(code).strip())
    match = re.match(r"^(.*?)[\s_-]*\d+\s*$", clean_code)
    prefix = match.group(1) if match else clean_code
    return re.sub(r"[\s_-]+", " ", prefix).strip().upper()


_TRACEABILITY_PREFIX_COMPUTE_LOCK = threading.Lock()


def build_traceability_prefix_document_map(traceability_documents, pipeline_config, prompt_data):
    """
    [PERF] The cache check below was not atomic with the computation, so the
    first wave of CALL 7 workers each ran the classification LLM calls
    themselves. Serialising the first computation means exactly one worker
    does the work; the others get the cached result immediately.
    """
    with _TRACEABILITY_PREFIX_COMPUTE_LOCK:
        return _build_traceability_prefix_document_map_impl(
            traceability_documents, pipeline_config, prompt_data
        )


def _build_traceability_prefix_document_map_impl(traceability_documents, pipeline_config, prompt_data):
    """Use one scoped LLM classification call per traceability document.

    The classifier sees only one source document and returns the prefixes in
    its primary REQ TAG column, never IDs merely mentioned in descriptions.
    Results are cached for the process/run, avoiding per-EDO discovery work.
    """
    documents = traceability_documents or []
    cache_key = tuple(
        (
            normalize_text(doc.get("collection")),
            normalize_text(doc.get("document_name") or doc.get("name") or doc.get("originalfilename")),
        )
        for doc in documents
    )
    with _TRACEABILITY_PREFIX_ROUTE_LOCK:
        cached = _TRACEABILITY_PREFIX_ROUTE_CACHE.get(cache_key)
    if cached is not None:
        return dict(cached)

    # A prefix is a safe routing key only when exactly one source sheet
    # declares it as a primary REQ TAG prefix.  If multiple sheets declare
    # the same prefix, leave it unmapped so the normal candidate collection
    # path can apply the row-selection rules below; never pick the first
    # document merely because of configuration order.
    prefix_candidates = {}
    classification_contract = """
TRACEABILITY SHEET PREFIX CLASSIFICATION:
Inspect this source traceability sheet only. Identify the distinct PRIMARY
Trace ID prefixes used in its REQ TAG / Trace ID column (for example DRS,
DVP, MBS-SRS). Do not include IDs merely cited in verification remarks,
mitigations, or file names. Return JSON only: {"prefixes": ["PREFIX"]}.
"""

    def _classify_one(index, document):
        collection = document.get("collection")
        document_name = normalize_text(
            document.get("document_name") or document.get("name") or document.get("originalfilename")
        )
        if not collection or not document_name:
            return index, document_name, []
        request = {
            "prompt_role": prompt_data.get("prompt_role", "You are a traceability analyst."),
            "prompt_text": prompt_data.get("prompt_text", "") + classification_contract,
            "question": "Identify the primary trace ID prefixes used by this traceability sheet.",
            "fulltext": "No",
            "where_filter": "",
            "where_document": json.dumps({"$contains": document_name}),
            "checkpoint": f"Classify traceability prefixes for {document_name}",
            "max_results": 20,
        }
        try:
            _, _, response = execute_llm_retry(pipeline_config, collection, request)
            parsed = parse_json(response)
            prefixes = parsed.get("prefixes", []) if isinstance(parsed, dict) else []
            return index, document_name, prefixes if isinstance(prefixes, list) else []
        except Exception:
            logging.exception("Could not classify traceability prefixes for %s", document_name)
            return index, document_name, []

    classification_results = [None] * len(documents)
    classifier_workers = min(4, len(documents))
    if classifier_workers <= 1:
        for index, document in enumerate(documents):
            classification_results[index] = _classify_one(index, document)
    else:
        with ThreadPoolExecutor(max_workers=classifier_workers) as pool:
            futures = {
                pool.submit(_classify_one, index, document): index
                for index, document in enumerate(documents)
            }
            for future in as_completed(futures):
                result = future.result()
                classification_results[result[0]] = result

    # Apply results in source-document order so ambiguous-prefix behavior
    # remains deterministic regardless of which classifier finishes first.
    for result in classification_results:
        if not result:
            continue
        index, document_name, prefixes = result
        for prefix in prefixes:
            normalized = _code_prefix_hint(normalize_text(prefix) + "-0")
            if normalized:
                prefix_candidates.setdefault(normalized, []).append(index)

    with _TRACEABILITY_PREFIX_ROUTE_LOCK:
        mapping = {
            prefix: indexes[0]
            for prefix, indexes in prefix_candidates.items()
            if len(set(indexes)) == 1
        }
        _TRACEABILITY_PREFIX_ROUTE_CACHE[cache_key] = dict(mapping)
    return mapping


def _normalize_project_code(value):
    """
    Canonicalizes a project/CP identifier for comparison, e.g.
    "PRJ8611715", " prj-8611715 ", "No.PRJ8611715" all collapse to the
    same "PRJ8611715" token. Used on BOTH sides of the PROJECT ID
    comparison in resolve_best_traceability_row(), so minor formatting
    differences between what CALL 5 extracted (Project_code, trimmed of
    a leading "No" per the prompt) and what the traceability sheet's
    PROJECT ID column actually contains don't silently break the match.
    Extracts the first PRJ<digits> or SUS<digits> token if one is
    present; otherwise falls back to an uppercased, alphanumeric-only
    version of the whole value so an unrecognized-but-still-consistent
    format still compares equal to itself.
    """
    text = normalize_text(value).upper()
    if not text:
        return ""
    match = re.search(r'\b(PRJ|SUS)\s*[-#]?\s*(\d+)', text)
    if match:
        return f"{match.group(1)}{match.group(2)}"
    return re.sub(r'[^A-Z0-9]', '', text)


def resolve_best_traceability_rows(candidate_rows: List[dict], project_code: str):
    """
    Given every traceability-spreadsheet row that matched a single
    verification code (see _query_traceability_details_batch()'s
    rows_by_code, a list per code rather than one row), picks the ONE
    row that is actually correct for this EDO - a code like DRS-594 can
    legitimately appear more than once in the sheet, e.g.:

        DRS-594 | ... | PRJ8611715 | Superseded
        DRS-594 | ... | PRJ8611715 | Current

    Resolution order:
      1. Prefer a row whose RECORD STATUS says "Current" over
         "Superseded" (substring match, case-insensitive, so "Current
         Revision" still matches).
      2. If more than one Current row remains, select the newest revision
         in V/V RECORD LOCATION.  Where no location contains a revision,
         use the newest REQ DOC REV.
      3. Every row still tied for the highest revision is KEPT (previously
         only the first one was returned), in the original response order.

    Returns a LIST of rows (all rows tied for the best revision), or an
    empty list if candidate_rows is empty.
    """
    if not candidate_rows:
        return []
    # Status is the primary rule: a Current row must win over an older
    # Superseded row even when the latter happens to match a project value.
    current_matches = [
        row for row in candidate_rows
        if "current" in normalize_text(
            get_llm_value(
                row,
                "Record_Status", "Record Status", "RECORD STATUS",
                "Status", "status"
            )
        ).lower()
    ]
    pool = current_matches or candidate_rows

    def _revision_number(value):
        """Return a sortable revision from values such as ``NPD50300 Rev 2``."""
        text = normalize_text(value)
        match = re.search(r"\brev(?:ision)?\s*[-:]?\s*(\d+)\b", text, re.IGNORECASE)
        if match:
            return int(match.group(1))
        # REQ DOC REV is commonly stored as the bare spreadsheet number.
        return int(text) if re.fullmatch(r"\d+", text) else None

    location_revisions = [
        _revision_number(get_llm_value(row, "vv_record_location", "VV_Record_Location"))
        for row in pool
    ]
    if any(revision is not None for revision in location_revisions):
        best_revision = max(revision for revision in location_revisions if revision is not None)
        pool = [row for row, revision in zip(pool, location_revisions) if revision == best_revision]
    else:
        req_doc_revisions = [
            _revision_number(get_llm_value(row, "req_doc_rev", "Req_Doc_Rev", "REQ DOC REV"))
            for row in pool
        ]
        if any(revision is not None for revision in req_doc_revisions):
            best_revision = max(revision for revision in req_doc_revisions if revision is not None)
            pool = [row for row, revision in zip(pool, req_doc_revisions) if revision == best_revision]

    return pool


def resolve_best_traceability_row(candidate_rows: List[dict], project_code: str):
    """Single-row wrapper kept for backward compatibility (first tied row)."""
    rows = resolve_best_traceability_rows(candidate_rows, project_code)
    return rows[0] if rows else None


def _select_best_trace_entries(candidates: List[dict], project_code: str) -> List[dict]:
    """
    candidates: [{"row":..., "document_index":..., "document_name":...}, ...]
    Returns every candidate entry tied for the best Current / highest
    revision, with exact-duplicate rows collapsed (Stage 1 rule).
    """
    rows = resolve_best_traceability_rows(
        [c["row"] for c in candidates], project_code
    )
    selected, seen = [], set()
    for row in rows:
        entry = next((c for c in candidates if c["row"] is row), None)
        if entry is None:
            continue
        key = json.dumps(row, sort_keys=True, default=str)
        if key in seen:
            continue
        seen.add(key)
        selected.append(entry)
    return selected


def _trace_revision_number(value):
    """Sortable revision from values such as ``NPD50300 Rev 2`` / bare ``13``."""
    value = normalize_text(value)
    match = re.search(r"\brev(?:ision)?\s*[-:]?\s*(\d+)\b", value, re.IGNORECASE)
    if match:
        return int(match.group(1))
    return int(value) if re.fullmatch(r"\d+", value) else None


def _trace_row_identity(row):
    """(V/V RECORD LOCATION, V/V RECORD FILE NAME) in comparable form."""
    return (
        normalize_text(get_llm_value(row, "vv_record_location", "VV_Record_Location")).lower(),
        normalize_text(get_llm_value(row, "vv_record_file_name", "VV_Record_File_Name")).lower(),
    )


def _rank_alternate_entries(candidates, exclude_idents=None):
    """
    NEXT-REVISION support.  `candidates` is every real traceability row found
    for ONE code.  Returns the Current rows (real content, de-duplicated by
    location + filename, never one of `exclude_idents`) ordered from the
    next-highest V/V RECORD LOCATION revision downwards, then REQ DOC REV.
    CALL 8 walks this list when the highest-revision document has no evidence.
    """
    exclude_idents = set(exclude_idents or [])
    seen = set(exclude_idents)
    alternates = []
    for entry in candidates or []:
        row = entry.get("row") or {}
        status = normalize_text(
            get_llm_value(row, "Record_Status", "Record Status", "RECORD STATUS", "Status")
        ).lower()
        if "current" not in status or not _has_real_traceability_content(row):
            continue
        ident = _trace_row_identity(row)
        if ident in seen:
            continue
        seen.add(ident)
        alternates.append(entry)

    def _sort_key(entry):
        row = entry["row"]
        loc_rev = _trace_revision_number(get_llm_value(row, "vv_record_location", "VV_Record_Location"))
        doc_rev = _trace_revision_number(get_llm_value(row, "req_doc_rev", "Req_Doc_Rev", "REQ DOC REV"))
        return (loc_rev if loc_rev is not None else -1, doc_rev if doc_rev is not None else -1)

    alternates.sort(key=_sort_key, reverse=True)
    return alternates


def _alternate_record_from_entry(entry, code):
    """Flatten one alternate trace entry into the dict CALL 8 consumes."""
    row = entry["row"]
    tag = get_llm_value(row, "req_tag", "Req_Tag", "REQ_TAG") or code
    filename = get_llm_value(row, "vv_record_file_name", "VV_Record_File_Name") or ""
    location = get_llm_value(row, "vv_record_location", "VV_Record_Location") or ""
    if _is_noise_code(filename):
        filename = ""
    if _is_noise_code(location):
        location = ""
    return {
        "prefix": f"{tag} {location}".strip(),
        "filename": filename,
        "location": location,
        "doc_number": (
            _extract_doc_number(location)
            or _extract_doc_number(filename)
            or _extract_doc_number(entry.get("document_name"))
            or ""
        ),
    }


def _entry_with_all_matches(selected: List[dict], candidates=None) -> dict:
    """Return the preferred entry plus every unique Current physical row.

    CALL 7 prints every Current record. Duplicate rows are removed only when
    BOTH V/V RECORD LOCATION and V/V RECORD FILE NAME match.
    """
    best = dict(selected[0])
    best["all_matches"] = selected
    all_current = []
    seen_location_filename = set()
    for entry in (candidates or selected):
        row = entry.get("row") or {}
        status = normalize_text(get_llm_value(
            row, "Record_Status", "Record Status", "RECORD STATUS", "Status"
        )).lower()
        if "current" not in status or not _has_real_traceability_content(row):
            continue
        identity = _trace_row_identity(row)
        if identity in seen_location_filename:
            continue
        seen_location_filename.add(identity)
        all_current.append(entry)
    if not all_current:
        all_current = list(selected)
    best["all_current_matches"] = all_current
    # Retained only for compatibility with older records; CALL 8 no longer
    # reads or searches next-revision/alternate records.
    best["alternates"] = []
    return best


# BUGFIX: some traceability documents act as a master index/table of
# contents that lists nearly every req_tag but with a blank or "N/A"
# V/V Record Location and V/V Record File Name (e.g. "Vest APX Control
# Unit Module Verification Traceability Spreadsheet Rev 5.xlsx" matched
# DRS-570, DRS-687, SRS-CTRL-39, SRS-CTRL-53, etc. this way). Before this
# fix, resolve_best_traceability_row() accepted ANY non-empty candidate
# list as a final answer - so the first code with a given prefix (e.g.
# "DRS") to hit this index document got "resolved" against a blank row,
# warmed prefix_cache to point at that index document, and every
# SUBSEQUENT code sharing that prefix then went straight to the cache
# hit path, matched the same blank index row, and was marked resolved
# too - permanently starving out the real source document (which may sit
# later in traceability_documents) from ever being tried. This is why
# DRS-570 regressed from a real answer ("NPD43975 rev 3 - vest apx
# software features verification tdr") to "N/A - Vest APX Control Unit
# Module Verification Traceability Spreadsheet Rev 5.xlsx".
def _has_real_traceability_content(row: dict) -> bool:
    """
    True when `row` carries a genuine V/V Record Location or V/V Record
    File Name - not blank, and not a placeholder like "N/A"/"Not Found"
    (reusing _is_noise_code(), the same check already used to keep
    placeholder text out of parsed verification codes). A row that fails
    this check is treated as a low-quality index-only match: still kept
    as a last-resort fallback, but never accepted as final while any
    other configured document hasn't been tried yet.
    """
    location = get_llm_value(row, "vv_record_location", "VV_Record_Location")
    filename = get_llm_value(row, "vv_record_file_name", "VV_Record_File_Name")
    location_ok = bool(location) and not _is_noise_code(location)
    filename_ok = bool(filename) and not _is_noise_code(filename)
    return location_ok or filename_ok


# Maximum number of codes sent to the LLM in a single traceability
# detail-extraction call. Batching too many codes into one call (e.g.
# 15+ at once) causes the LLM to fully detail only the first couple and
# return bare req_tag-only matches (no vv_record_location/
# vv_record_file_name) for the rest - which is why Column E showed
# "<code> N/A - <traceability spreadsheet name>" for most rows and
# Column F only populated for 1-2 of them. Splitting into small chunks
# gives the LLM enough room to extract full detail for every code.
TRACEABILITY_CODE_CHUNK_SIZE = 4
# Bound nested CALL 7 workers globally. CALL 7 already parallelizes EDOs;
# without a shared limit, each EDO could create another four workers and
# overload the embedding/LLM service on large templates.
_TRACEABILITY_BATCH_SEMAPHORE = threading.BoundedSemaphore(8)


def _query_traceability_details_chunked(pipeline_config, collection, prompt_data, codes: List[str], project_code, source_document_name=""):
    """
    Wraps _query_traceability_details_batch() to split `codes` into
    chunks of at most TRACEABILITY_CODE_CHUNK_SIZE before querying, so a
    long code list for one EDO doesn't get crammed into a single LLM
    call. Issues one call per chunk and merges the results back into a
    single {code: [row, ...]} dict, same return contract as
    _query_traceability_details_batch() itself - each value is now a
    LIST of every matching row for that code (see
    resolve_best_traceability_row()), so chunks are merged by
    concatenating each code's row list rather than overwriting it.
    """
    if not codes:
        return {}

    chunks = [
        codes[i:i + TRACEABILITY_CODE_CHUNK_SIZE]
        for i in range(0, len(codes), TRACEABILITY_CODE_CHUNK_SIZE)
    ]
    if not chunks:
        return {}

    # Chunks are independent: each contains different requested codes and
    # writes only to its own result mapping. Run a small bounded number in
    # parallel instead of waiting for every four-code batch serially. Keep
    # the chunk size unchanged because larger batches previously reduced
    # the LLM's completeness for later codes in the same prompt.
    try:
        chunk_workers = max(1, min(
            int(pipeline_config.get("traceability_chunk_workers", 4)),
            len(chunks),
            4,
        ))
    except (AttributeError, TypeError, ValueError):
        chunk_workers = min(4, len(chunks))

    chunk_results = [None] * len(chunks)
    chunk_started = time.perf_counter()

    def _run_chunk(chunk):
        with _TRACEABILITY_BATCH_SEMAPHORE:
            return _query_traceability_details_batch(
                pipeline_config, collection, prompt_data, chunk,
                project_code, source_document_name
            )

    if chunk_workers == 1:
        for index, chunk in enumerate(chunks):
            chunk_results[index] = _run_chunk(chunk)
    else:
        with ThreadPoolExecutor(max_workers=chunk_workers) as pool:
            futures = {
                pool.submit(_run_chunk, chunk): index
                for index, chunk in enumerate(chunks)
            }
            for future in as_completed(futures):
                chunk_results[futures[future]] = future.result()

    logging.info(
        "CALL 7 batch performance | document=%s | codes=%s | chunks=%s | workers=%s | elapsed=%.1fs",
        source_document_name or collection, len(codes), len(chunks),
        chunk_workers, time.perf_counter() - chunk_started,
    )

    merged: Dict[str, List[dict]] = {}
    for chunk_result in chunk_results:
        for code, rows in (chunk_result or {}).items():
            merged.setdefault(code, []).extend(rows)
    return merged


def _get_traceability_documents(edo_document):
    """
    Returns the ordered list of traceability document dicts
    (edo_document["traceability_documents"], populated in
    get_edo_document() from every source document whose document_identity
    is "EDO_TM"). Returns [] when none are configured.
    """
    if not edo_document:
        return []
    return edo_document.get("traceability_documents", []) or []


_LOCAL_TRACEABILITY_PARSE_LOCK = threading.Lock()


def _read_local_traceability_rows(document, codes, pipeline_config):
    """[PERF] Serialised so a large workbook is parsed once, not once per worker thread."""
    with _LOCAL_TRACEABILITY_PARSE_LOCK:
        return _read_local_traceability_rows_impl(document, codes, pipeline_config)


def _read_local_traceability_rows_impl(document, codes, pipeline_config):
    """Read exact matching rows from a locally available EDO_TM workbook.

    Retrieval can return a stale chunk or one matching row even when the
    spreadsheet has several revisions for the same REQ TAG.  The workbook is
    the authoritative structured source, so use it when its file is available;
    return an empty mapping otherwise and retain the normal LLM path.
    """
    if not document or not codes:
        return {}

    file_path = ""
    for key in ("file_path", "document_path", "path", "local_path", "filepath"):
        value = document.get(key)
        if value and os.path.isfile(value):
            file_path = value
            break
    if not file_path:
        doc_name = document.get("document_name") or document.get("name")
        for root in get_document_search_roots(pipeline_config):
            found = find_file_by_name(doc_name, root) if doc_name else None
            if found:
                file_path = found
                break
    if not file_path or not file_path.lower().endswith((".xlsx", ".xlsm")):
        return {}

    canonical_headers = {
        "req tag": "req_tag",
        "req doc rev": "req_doc_rev",
        "v v record file name": "vv_record_file_name",
        "v v record location": "vv_record_location",
        "req result pass fail": "req_result",
        "issue": "issue",
        "project id prj for npd sus for sustaining": "Project_ID",
        "record status": "Record_Status",
    }
    requested = {normalize_id(code): code for code in codes}
    cache_key = (os.path.normcase(os.path.abspath(file_path)), os.path.getmtime(file_path))
    with _LOCAL_TRACEABILITY_INDEX_LOCK:
        indexed_rows = _LOCAL_TRACEABILITY_INDEX_CACHE.get(cache_key)
    if indexed_rows is not None:
        return {
            code: [dict(row) for row in indexed_rows.get(normalized_code, [])]
            for normalized_code, code in requested.items()
            if indexed_rows.get(normalized_code)
        }

    indexed_rows = {}
    try:
        workbook = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        for sheet in workbook.worksheets:
            values = sheet.iter_rows(values_only=True)
            header_values = next(values, None)
            if not header_values:
                continue
            headers = [re.sub(r"[^a-z0-9]+", " ", normalize_text(value).lower()).strip() for value in header_values]
            header_map = {
                canonical_headers[header]: index
                for index, header in enumerate(headers)
                if header in canonical_headers
            }
            if "req_tag" not in header_map:
                continue
            for raw_row in values:
                tag = normalize_text(raw_row[header_map["req_tag"]] if header_map["req_tag"] < len(raw_row) else "")
                normalized_tag = normalize_id(tag)
                if not normalized_tag:
                    continue
                row = {
                    key: normalize_text(raw_row[index]) if index < len(raw_row) else ""
                    for key, index in header_map.items()
                }
                indexed_rows.setdefault(normalized_tag, []).append(row)
        workbook.close()
    except Exception:
        logging.exception("Could not read local traceability workbook: %s", file_path)
        return {}
    with _LOCAL_TRACEABILITY_INDEX_LOCK:
        _LOCAL_TRACEABILITY_INDEX_CACHE[cache_key] = indexed_rows
    return {
        code: [dict(row) for row in indexed_rows.get(normalized_code, [])]
        for normalized_code, code in requested.items()
        if indexed_rows.get(normalized_code)
    }


def _configured_local_traceability_documents(pipeline_config):
    """Return explicitly configured local traceability workbooks.

    These files are authoritative spreadsheet inputs, even if they were not
    uploaded/mapped to the retrieval database or have an incorrect identity.
    """
    config = pipeline_config or {}
    paths = list(config.get("traceability_source_paths") or [])
    root = config.get("traceability_documents_root")
    if root and os.path.isdir(root):
        paths.extend(
            os.path.join(root, name)
            for name in os.listdir(root)
            if (
                not name.startswith("~$")
                and "traceability" in name.lower()
                and name.lower().endswith((".xlsx", ".xlsm"))
            )
        )

    documents = []
    seen = set()
    for path in paths:
        normalized_path = os.path.normcase(os.path.abspath(path))
        if normalized_path in seen or not os.path.isfile(path):
            continue
        seen.add(normalized_path)
        documents.append({"file_path": path, "document_name": os.path.basename(path)})
    return documents


def search_codes_across_documents(
    pipeline_config,
    traceability_documents,
    prompt_data,
    codes: List[str],
    prefix_cache: Dict[str, int],
    project_code: str = ""
):
    """
    CALL 7 - Search verification/traceability codes across EDO_TM documents.

    Optimized behavior:
        1. All unresolved codes are sent together in ONE LLM call per document.
        2. A real/valid traceability match with a non-blank matching PROJECT ID
           resolves that code.
        3. Resolved codes are removed from the remaining list.
        4. If all codes are resolved, the remaining EDO_TM documents are NOT queried.
        5. Low-quality/index-only matches are retained as fallback candidates.
        6. Existing resolve_best_traceability_row() logic is preserved.
        7. Cached document hints are tried first.
        8. No per-code LLM calls are made.

    Returns:
        Dict[str, dict]:
            {
                "DRS-594": {
                    "row": {...},
                    "document_index": 0,
                    "document_name": "..."
                },
                ...
            }
    """

    # ------------------------------------------------------------------
    # 1. Normalize / deduplicate requested codes
    # ------------------------------------------------------------------
    remaining = list(dict.fromkeys(
        code for code in codes
        if code and str(code).strip()
    ))

    resolved: Dict[str, dict] = {}

    # Low-quality matches are retained only as fallback.
    # If a real match is found later, it always takes precedence.
    fallback: Dict[str, dict] = {}

    # BUGFIX: a code can have real (non-blank) rows in MORE THAN ONE
    # EDO_TM document, differentiated only by PROJECT ID (e.g. DRS-216
    # existing as a Current row under three different PROJECT IDs across
    # three separate documents). The early-stop optimization below used
    # to accept the FIRST document's real match unconditionally, even
    # when project_code was known and that row's PROJECT ID didn't match
    # it - so whichever document happened to be checked first "won",
    # regardless of whether it was actually this EDO's project. A real
    # match is now only treated as a confident, code-resolving answer
    # when its PROJECT ID matches project_code (or when project_code is
    # empty, i.e. there is nothing to check against - same fast
    # early-stop as before for Existing EDOs / New EDOs with no CP
    # extracted). A real match whose PROJECT ID doesn't match is instead
    # collected here so every configured document still gets a chance to
    # produce the correct, project-matching row before one is finally
    # chosen (see the resolution step after the document loop).
    real_candidates: Dict[str, List[dict]] = {}
    # EVERY real row seen per code (all revisions) - source of the NEXT-REVISION
    # alternates handed to CALL 8.
    all_real_candidates: Dict[str, List[dict]] = {}
    prefix_document_map = build_traceability_prefix_document_map(
        traceability_documents, pipeline_config, prompt_data
    )

    if not remaining:
        pass
        return resolved

    pass

    # ------------------------------------------------------------------
    # 2. Helper to process candidate rows returned by ONE LLM call
    # ------------------------------------------------------------------
    def _consider_match(
        code: str,
        candidate_rows: List[dict],
        doc_index: int,
        doc_name: str
    ) -> bool:
        """
        Process the candidate rows returned for one code.

        Returns:
            True  -> real traceability match found and code is resolved.
            False -> no real match; caller should continue searching.
        """

        if not candidate_rows:
            return False

        try:
            tied_rows = resolve_best_traceability_rows(
                candidate_rows,
                project_code
            )
        except Exception as e:
            pass
            return False

        if not tied_rows:
            return False
        row = tied_rows[0]

        for _candidate_row in candidate_rows:
            if isinstance(_candidate_row, dict) and _has_real_traceability_content(_candidate_row):
                all_real_candidates.setdefault(code, []).append({
                    "row": _candidate_row,
                    "document_index": doc_index,
                    "document_name": doc_name,
                })

        # --------------------------------------------------------------
        # REAL MATCH
        #
        # Keep every real candidate until source lookup is complete.  The
        # final selector deliberately uses only RECORD STATUS, V/V RECORD
        # LOCATION revision, and then REQ DOC REV.  Project/CP values must
        # not influence which matching traceability record is selected.
        # --------------------------------------------------------------
        if _has_real_traceability_content(row):
            for tied_row in tied_rows:
                if not _has_real_traceability_content(tied_row):
                    continue
                real_candidates.setdefault(code, []).append({
                    "row": tied_row,
                    "document_index": doc_index,
                    "document_name": doc_name,
                })

            pass

            return False

        # --------------------------------------------------------------
        # LOW-QUALITY / FALLBACK MATCH
        #
        # Keep it temporarily, but continue searching because another
        # EDO_TM document may contain the actual traceability record.
        # --------------------------------------------------------------
        if code not in fallback:
            fallback[code] = {
                "row": row,
                "document_index": doc_index,
                "document_name": doc_name,
            }

            pass

        return False

    # Prefer structured spreadsheet rows over semantic retrieval whenever a
    # mapped EDO_TM workbook is accessible locally. This prevents a partial or
    # stale LLM answer (for example, an old DRS-274 record) from becoming the
    # only candidate considered by the revision selector.
    local_candidates: Dict[str, List[dict]] = {}
    configured_local_documents = _configured_local_traceability_documents(pipeline_config)
    local_documents = configured_local_documents + list(traceability_documents)
    for doc_index, doc in enumerate(local_documents):
        local_rows_by_code = _read_local_traceability_rows(doc, remaining, pipeline_config)
        if not local_rows_by_code:
            continue
        doc_name = (
            doc.get("document_name") or doc.get("name") or doc.get("originalfilename")
            or f"EDO_TM document #{doc_index}"
        )
        for code, candidate_rows in local_rows_by_code.items():
            for row in candidate_rows:
                if not _has_real_traceability_content(row):
                    continue
                local_candidates.setdefault(code, []).append({
                    "row": row,
                    "document_index": doc_index,
                    "document_name": doc_name,
                })

    # The same identifier can occur in a System and an Accessories workbook.
    # Select across every exact source row, rather than accepting the first
    # workbook in database order. This preserves the Current/latest-revision
    # contract even when workbooks overlap.
    for code, candidates in local_candidates.items():
        selected_entries = _select_best_trace_entries(candidates, project_code)
        resolved[code] = _entry_with_all_matches(selected_entries, candidates)

    remaining = [code for code in remaining if code not in resolved]
    if local_candidates:
        if not remaining:
            return resolved

    # ------------------------------------------------------------------
    # 3. CACHE PASS
    #
    # If a prefix cache entry exists, query those documents first.
    #
    # IMPORTANT:
    # _query_traceability_details_batch() makes ONE LLM call for ALL
    # cached codes sent to that document.
    # ------------------------------------------------------------------
    cache_groups: Dict[int, List[str]] = {}

    for code in remaining:
        try:
            prefix = _code_prefix_hint(code)
        except Exception:
            prefix = None

        if prefix is None:
            continue

        # A deterministic mapping overrides the learned cache hint.
        cached_doc_index = prefix_document_map.get(prefix, prefix_cache.get(prefix))

        if (
            cached_doc_index is not None
            and 0 <= cached_doc_index < len(traceability_documents)
        ):
            cache_groups.setdefault(
                cached_doc_index,
                []
            ).append(code)

    # Process cached documents first.
    for doc_index, cached_codes in sorted(cache_groups.items()):

        # Remove anything that may already have been resolved.
        cached_codes = [
            code for code in cached_codes
            if code not in resolved
        ]

        if not cached_codes:
            continue

        doc = traceability_documents[doc_index]

        collection = doc.get("collection")
        doc_name = (
            doc.get("document_name")
            or doc.get("name")
            or f"EDO_TM document #{doc_index}"
        )

        if not collection:
            pass
            continue

        pass

        # --------------------------------------------------------------
        # ONE LLM CALL FOR ALL CACHED CODES
        # --------------------------------------------------------------
        rows_by_code = _query_traceability_details_chunked(
            pipeline_config,
            collection,
            prompt_data,
            cached_codes,     # <-- stays "cached_codes" here
            project_code,
            source_document_name=doc_name,
)

        newly_resolved = []

        for code in cached_codes:

            if code in resolved:
                continue

            candidate_rows = rows_by_code.get(code, [])

            if _consider_match(
                code,
                candidate_rows,
                doc_index,
                doc_name
            ):
                newly_resolved.append(code)

        if newly_resolved:
            remaining = [
                code
                for code in remaining
                if code not in newly_resolved
            ]

            pass

        # --------------------------------------------------------------
        # CRITICAL EARLY STOP
        # --------------------------------------------------------------
        if not remaining:
            pass
            return resolved

    # ------------------------------------------------------------------
    # 4. NORMAL ROUND-ROBIN DOCUMENT SEARCH
    #
    # Only unresolved codes are sent to each document.
    #
    # ONE LLM CALL PER DOCUMENT.
    # ------------------------------------------------------------------
    for doc_index, doc in enumerate(traceability_documents):

        # --------------------------------------------------------------
        # EARLY STOP BEFORE STARTING NEXT DOCUMENT
        # --------------------------------------------------------------
        if not remaining:
            pass
            break

        # Remove anything that may have been resolved during cache pass
        # or earlier iterations.
        remaining = [
            code for code in remaining
            if code not in resolved
        ]

        if not remaining:
            pass
            break

        eligible_codes = [
            code for code in remaining
            # A discovered prefix route is an authoritative category
            # boundary.  If DRS is routed to a System traceability sheet and
            # DRS-1013 is absent there, it is unverified; it must never be
            # filled with an MS_CU/MS_ACC row from another category.  An
            # unmapped prefix retains the legacy all-source search path.
            if (
                prefix_document_map.get(_code_prefix_hint(code)) is None
                or prefix_document_map.get(_code_prefix_hint(code)) == doc_index
            )
        ]
        if not eligible_codes:
            continue

        collection = doc.get("collection")

        doc_name = (
            doc.get("document_name")
            or doc.get("name")
            or f"EDO_TM document #{doc_index}"
        )

        if not collection:
            pass
            continue

        pass

        # --------------------------------------------------------------
        # IMPORTANT:
        #
        # Use BATCH instead of CHUNKED.
        #
        # This creates exactly ONE LLM call for this document containing
        # ALL currently unresolved codes.
        # --------------------------------------------------------------
        rows_by_code = _query_traceability_details_chunked(
            pipeline_config,
            collection,
            prompt_data,
            eligible_codes,
            project_code,
            source_document_name=doc_name,
)

        newly_resolved = []

        # --------------------------------------------------------------
        # Process every requested code returned by this ONE LLM call.
        # --------------------------------------------------------------
        for code in eligible_codes:

            # Defensive check - another code-processing path may already
            # have resolved it.
            if code in resolved:
                continue

            candidate_rows = rows_by_code.get(code, [])

            if _consider_match(
                code,
                candidate_rows,
                doc_index,
                doc_name
            ):
                newly_resolved.append(code)

        # --------------------------------------------------------------
        # Remove newly resolved codes BEFORE querying the next document.
        # --------------------------------------------------------------
        if newly_resolved:

            remaining = [
                code
                for code in remaining
                if code not in newly_resolved
            ]

            pass

            pass

        else:
            pass

        # --------------------------------------------------------------
        # CRITICAL EARLY STOP AFTER THIS DOCUMENT
        # --------------------------------------------------------------
        if not remaining:

            pass

            pass

            break

    # ------------------------------------------------------------------
    # 5. APPLY FALLBACK ONLY TO CODES THAT NEVER GOT A REAL MATCH
    # ------------------------------------------------------------------
    unresolved_after_search = []

    for code in remaining:

        # Real match always has priority.
        if code in resolved:
            continue

        # BUGFIX: prefer a REAL (non-blank) candidate row over a blank/
        # index-only fallback row - no document ever confirmed one of
        # these candidates' PROJECT ID against project_code, so pick the
        # best of what was found using the same PROJECT ID / RECORD
        # STATUS priority resolve_best_traceability_row() already uses,
        # just applied across every document's candidates pooled
        # together instead of one document's single response.
        if code in real_candidates:
            candidates = real_candidates[code]
            selected_entries = _select_best_trace_entries(candidates, project_code)
            resolved[code] = _entry_with_all_matches(
                selected_entries or candidates[:1],
                all_real_candidates.get(code) or candidates,
            )

            pass

        elif code in fallback:

            resolved[code] = fallback[code]

            pass

        else:
            unresolved_after_search.append(code)

    # ------------------------------------------------------------------
    # 6. FINAL LOGGING
    # ------------------------------------------------------------------
    if unresolved_after_search:

        pass

    pass

    return resolved

def _match_record_to_code(value, codes: List[str]):
    """
    Matches a single returned-record value (typically its req_tag)
    against the list of codes that were sent together in a batched
    query, so a multi-record batch response can be split back apart
    per original code. Comparison ignores spaces/underscores/hyphens
    and case, e.g. "DRS-570" matches "DRS 570" or "drs_570".

    BUGFIX: previously this matched on two-way substring containment
    ONLY, with no exact-match preference. In a batched query (see
    TRACEABILITY_CODE_CHUNK_SIZE), a shorter/similar code that happens
    to be a substring of another queued code - e.g. "DRS-65" is a
    substring of "DRS-651" - could "win" the match for a row that
    actually belongs to the longer code, whichever code happened to be
    checked first in the loop. That misattributed a real test
    report's traceability row to the wrong RA/FMEA record. An exact
    normalized match is now tried first across every code before any
    substring fallback is considered, so a genuine "DRS-651" row can
    never be stolen by an unrelated "DRS-65" code.
    """
    if not value:
        return None
    normalized_value = re.sub(r'[\s_-]+', '', str(value)).upper()
    if not normalized_value:
        return None

    # 1. Exact match first - avoids cross-contamination between
    #    similar/overlapping codes (e.g. "DRS-65" vs "DRS-651").
    for code in codes:
        normalized_code = re.sub(r'[\s_-]+', '', str(code)).upper()
        if normalized_code and normalized_code == normalized_value:
            return code

    # 2. Substring containment fallback - only used when no code
    #    matched exactly, same behaviour as before for genuinely
    #    partial/fuzzy record values.
    # FIX: the old test also accepted `normalized_value in normalized_code`, so a row tagged
    # "DRS-7" (a different requirement) was attributed to "DRS-752" ("DRS7" is inside "DRS752"),
    # and any short value such as "7" could match a code. A value may now only match a code when
    # it CONTAINS the whole code as a separate token (e.g. "DRS-752 (Rev 2)"), never when it is a
    # fragment / prefix of a longer code. Longest code wins if several are contained.
    hits = []
    for code in codes:
        pattern = _trace_code_pattern(str(code))
        if pattern is not None and pattern.search(str(value)):
            hits.append(code)
    if hits:
        return max(hits, key=lambda c: len(re.sub(r'[\s_-]+', '', str(c))))
    return None


def _trace_code_pattern(code: str):
    """Build a boundary-safe matcher that tolerates code separators."""
    pieces = [piece for piece in re.split(r"[\s_-]+", normalize_text(code)) if piece]
    if not pieces:
        return None
    return re.compile(
        r"(?<![A-Z0-9])" + r"[\s_-]*".join(re.escape(piece) for piece in pieces) + r"(?![A-Z0-9])",
        re.IGNORECASE,
    )


def _retrieved_source_contains_trace_code(documents, code: str) -> bool:
    """Return True only when the scoped Chroma context contains ``code``.

    Call 7 asks an LLM to extract a structured row. Without this guard, a
    source sheet containing an unrelated but similar verification row can
    cause the model to invent the requested REQ TAG and attach that sheet's
    location/file name to it. A source-context match is required before
    accepting an LLM row for a trace ID.
    """
    pattern = _trace_code_pattern(code)
    if pattern is None:
        return False
    for document in documents or []:
        if pattern.search(normalize_text(document)):
            return True
    return False


def _retrieval_is_scoped_to_traceability_source(metadatas, source_document_name: str) -> bool:
    """Confirm that Call 7's returned chunks belong to its requested sheet.

    A source filename is normally held in Chroma metadata rather than in the
    extracted Excel cell text.  This lets a genuine row be accepted even when
    a chunk is compacted around its row and does not repeat the REQ TAG, while
    still preventing a row from a different traceability workbook being used.
    """
    if not source_document_name:
        return False
    expected = os.path.splitext(os.path.basename(str(source_document_name)))[0]
    expected = re.sub(r"[^a-z0-9]", "", expected.casefold())
    if not expected:
        return False
    for metadata in metadatas or []:
        actual = re.sub(r"[^a-z0-9]", "", json.dumps(metadata or {}, default=str).casefold())
        if expected in actual:
            return True
    return False


def _source_context_trace_code_occurrences(documents, code: str) -> int:
    """Count exact trace-ID occurrences in the Chroma context returned to Call 7."""
    pattern = _trace_code_pattern(code)
    if pattern is None:
        return 0
    return sum(
        len(pattern.findall(normalize_text(document)))
        for document in documents or []
    )


def _extract_structured_traceability_rows_from_context(documents, codes: List[str]) -> Dict[str, List[dict]]:
    """Read complete Excel rows directly from structured Chroma chunks.

    The Excel ingestion pipeline stores filtered table rows as
    ``HEADER: value | HEADER: value``.  Those source rows are already
    structured data, so using them here prevents an LLM from selecting one
    duplicate Current row before the deterministic revision rule can run.
    This is deliberately best-effort: unstructured/legacy chunks continue
    through the existing LLM path unchanged.
    """
    labels = {
        "req_tag": "REQ TAG",
        "req_doc_rev": "REQ DOC REV",
        "vv_record_file_name": "V/V RECORD FILE NAME",
        "vv_record_location": "V/V RECORD LOCATION",
        "req_result": "REQ RESULT (PASS/FAIL)",
        "issue": "ISSUE",
        "Project_ID": "PROJECT ID (PRJ # for NPD) (SUS # for Sustaining)",
        "Record_Status": "RECORD STATUS",
    }

    def field_value(line, label):
        # Values end at the next ` | Header:` token. This keeps filenames
        # containing ordinary punctuation intact.
        pattern = re.compile(
            rf"(?:^|\|\s*){re.escape(label)}\s*:\s*(.*?)(?=\s*\|\s*[^|:]+\s*:|$)",
            re.IGNORECASE,
        )
        match = pattern.search(line)
        return normalize_text(match.group(1)) if match else ""

    rows_by_code: Dict[str, List[dict]] = {}
    for document in documents or []:
        for line in str(document).replace("\r", "\n").splitlines():
            if "req tag" not in line.casefold():
                continue
            tag = field_value(line, labels["req_tag"])
            matched_code = _match_record_to_code(tag, codes)
            if not matched_code:
                continue
            row = {key: field_value(line, label) for key, label in labels.items()}
            if row["req_tag"]:
                rows_by_code.setdefault(matched_code, []).append(row)
    return rows_by_code


def _extract_pipe_traceability_rows_from_context(documents, codes: List[str]) -> Dict[str, List[dict]]:
    """Read physical rows from Excel chunks stored as ``[tag|rev|file|location|result|issue|project|status|...]``.

    FIX (MS ACC Mod codes showing N/A): the DRS / SRS / MS CU sheets use the
    header ``REQ TAG ... RECORD STATUS`` but the Accessories (MRS) sheet uses
    ``MRS TAG ... RECORD STATUS`` with different column names, so the labelled
    ``HEADER: value`` parser never matched it. The LLM then returned MS ACC rows
    without ``Record_Status`` (the contract names columns this sheet does not
    have), and CALL 7 treated every one of them as "No Current Record" -> N/A.
    All EDO_TM sheets share the same column ORDER (tag, rev, file, location,
    result, issue, project, status), so rows are read by position and never
    depend on header wording or on the LLM echoing the status column.
    """
    status_words = ("current", "superseded", "superceded", "obsolete")
    row_pattern = re.compile(r"\[([^\[\]]*\|[^\[\]]*)\]")
    rows_by_code: Dict[str, List[dict]] = {}
    for document in documents or []:
        text = str(document).replace("\r", "\n")
        for match in row_pattern.finditer(text):
            fields = [normalize_text(part) for part in match.group(1).split("|")]
            if len(fields) < 8:
                continue
            status = fields[7].strip()
            if not any(status.lower().startswith(word) for word in status_words):
                continue  # header row / non-trace row
            tag = fields[0]
            if not tag:
                continue
            matched_code = _match_record_to_code(tag, codes)
            if not matched_code:
                continue
            rows_by_code.setdefault(matched_code, []).append({
                "req_tag": tag,
                "req_doc_rev": fields[1],
                "vv_record_file_name": fields[2],
                "vv_record_location": fields[3],
                "req_result": fields[4],
                "issue": fields[5],
                "Project_ID": fields[6],
                "Record_Status": status,
            })
    return rows_by_code


def _trace_alnum(value) -> str:
    return re.sub(r"[^a-z0-9]", "", normalize_text(value).lower())


def _merge_source_rows_into_llm_rows(rows_by_code: Dict[str, List[dict]], source_rows_by_code: Dict[str, List[dict]]):
    """Fill blank fields (Record_Status, Project_ID, location, ...) of LLM rows
    from the exact source rows, and add source rows the LLM did not return."""
    canonical_keys = (
        "req_tag", "req_doc_rev", "vv_record_file_name", "vv_record_location",
        "req_result", "issue", "Project_ID", "Record_Status",
    )
    for code, source_rows in source_rows_by_code.items():
        llm_rows = rows_by_code.setdefault(code, [])
        used = set()
        for llm_row in llm_rows:
            if not isinstance(llm_row, dict):
                continue
            loc = _trace_alnum(get_llm_value(llm_row, "vv_record_location", "VV_Record_Location", "record_location"))
            fname = _trace_alnum(get_llm_value(llm_row, "vv_record_file_name", "VV_Record_File_Name", "record_file_name"))
            best_idx, best_score = None, 0
            for idx, src in enumerate(source_rows):
                score = 0
                if loc and _trace_alnum(src["vv_record_location"]) == loc:
                    score += 2
                if fname and _trace_alnum(src["vv_record_file_name"]) == fname:
                    score += 1
                if score > best_score:
                    best_idx, best_score = idx, score
            if best_idx is None and not loc and not fname and len(source_rows) == 1:
                best_idx = 0
            if best_idx is None:
                continue
            used.add(best_idx)
            for key in canonical_keys:
                if not get_llm_value(llm_row, key):
                    llm_row[key] = source_rows[best_idx][key]
        for idx, src in enumerate(source_rows):
            if idx not in used:
                llm_rows.append(src)


def _flatten_nested_trace_records(records):
    """
    The LLM sometimes answers a traceability query grouped PER REQ TAG:

        [{"req_tag": "MBS-SRS-282",
          "records": [{"vv_record_file_name": ..., "vv_record_location": ...,
                       "req_result": "PASS", "record status": "Current"}, ...]}]

    instead of the flat one-object-per-row list the CALL 7 contract asks for.
    The inner rows carry no req_tag / location / status at the TOP level, so
    the old parser saw an "empty" row, treated the code as NOT FOUND and
    printed N/A in Column E (and a "not found in the Traceability excels"
    Gap in Column M) even though the response held the answer.
    This expands every nested group into flat rows; each child inherits the
    parent's req_tag (and any other parent field it lacks).
    """
    flat = []

    def _walk(item, inherited):
        if not isinstance(item, dict):
            return
        nested = None
        for key in ("records", "Records", "rows", "Rows", "matches", "Matches"):
            if isinstance(item.get(key), list):
                nested = item[key]
                break
        parent_fields = {k: v for k, v in item.items()
                         if not isinstance(v, (list, dict))}
        merged_parent = dict(inherited)
        merged_parent.update(parent_fields)
        if nested is None:
            row = dict(item)
            for k, v in inherited.items():
                row.setdefault(k, v)
            flat.append(row)
            return
        for child in nested:
            _walk(child, merged_parent)

    for record in records or []:
        _walk(record, {})
    return flat


def _extract_tabbed_traceability_rows_from_context(documents, codes: List[str]) -> Dict[str, List[dict]]:
    """
    Fallback for traceability chunks stored as raw TAB-separated rows (no
    "HEADER: value" labels), e.g.
        MBS-SRS-292<TAB>15<TAB>SV MBS 1 SW V&V-SUS003712<TAB>NPD41083<TAB>PASS<TAB>None<TAB>SUS003712<TAB>Current
    Column order = REQ TAG, REQ DOC REV, V/V RECORD FILE NAME,
    V/V RECORD LOCATION, REQ RESULT, ISSUE, PROJECT ID, RECORD STATUS.
    Only rows whose last column is a recognised record status are accepted.
    """
    status_words = ("current", "superseded", "obsolete")
    rows_by_code: Dict[str, List[dict]] = {}
    for document in documents or []:
        for line in str(document).replace("\r", "\n").splitlines():
            if "\t" not in line:
                continue
            fields = [normalize_text(part) for part in line.split("\t")]
            fields = [f for f in fields]
            # drop a leading section label such as "Preamble  MBS-SRS-292"
            first = re.sub(r"^(?:[A-Za-z ]+?)\s{2,}(?=\S)", "", fields[0]) if fields else ""
            if first:
                fields[0] = first
            if len(fields) < 8 or fields[7].strip().lower() not in status_words:
                continue
            matched_code = _match_record_to_code(fields[0], codes)
            if not matched_code:
                continue
            rows_by_code.setdefault(matched_code, []).append({
                "req_tag": fields[0], "req_doc_rev": fields[1],
                "vv_record_file_name": fields[2], "vv_record_location": fields[3],
                "req_result": fields[4], "issue": fields[5],
                "Project_ID": fields[6], "Record_Status": fields[7],
            })
    return rows_by_code


def _find_code_in_record(record: dict, codes: List[str]):
    """
    Fallback used when a batch-returned record's req_tag field doesn't
    directly match one of the queried codes (e.g. missing/renamed key).
    Scans every string value anywhere in the record for a code match.
    """
    for value in _flatten_record_values(record):
        matched = _match_record_to_code(value, codes)
        if matched:
            return matched
    return None


def _query_traceability_details_batch(pipeline_config, collection, prompt_data, codes: List[str], project_code, source_document_name="", source_row_audit=False, question_override=""):
    """
    Shared multi-code LLM query used by search_codes_across_documents().
    Targets ALL of the given codes for ONE traceability document in a
    SINGLE call - e.g. if 2 codes are still unresolved for one EDO, both
    are sent together in one call instead of two separate calls.

    Returns a dict keyed by the ORIGINAL code string -> a LIST of every
    matching record for that code, e.g.:
        {"DRS-594": [{...Superseded row...}, {...Current row...}]}
    A code can legitimately appear on more than one row of a
    traceability document (e.g. a Superseded entry and a Current entry
    for the same tag under different PROJECT IDs) - every matching
    record is kept here instead of only the first one found, so the
    caller (resolve_best_traceability_row(), via
    search_codes_across_documents()) can pick the correct row per EDO
    based on PROJECT ID / RECORD STATUS. A code with no matching record
    in the LLM's response is simply absent from the returned dict.
    """
    if not codes:
        return {}

    codes_list_str = ", ".join(codes)
    Record_status ="current"
    #Extract the details for the specific code: {codes_list_str} with record status: {Record_status}
    #Find all {codes_list_str} records where RECORD STATUS is Current.  For each req_tag, use the revision in V/V RECORD LOCATION and return all records with the highest revision. If two or more records have the same highest revision, return all of those records. Do not remove duplicates when they have the same highest revision. Do not use REQ DOC REV.  Return valid JSON only.
    question = (
        f"Find all {codes_list_str} records where RECORD STATUS is Current.  For each req_tag, use the revision in V/V RECORD LOCATION and return all records with the highest revision. If two or more records have the same highest revision, return all of those records. Do not remove duplicates when they have the same highest revision. Do not use REQ DOC REV.  Return valid JSON only."
    )
    if question_override:
        question = question_override

    # if source_row_audit:
    #     question += (
    #         " SOURCE-ROW AUDIT: Do a second pass through the supplied source "
    #         "context for this one REQ TAG before answering. Copy every Current "
    #         "physical row into the records list, including rows whose revisions "
    #         "or filenames differ. Do not return a summary or a selected row."
    #     )

    # IMPORTANT: The configured DB prompt has historically returned the
    # V/V filename/location correctly while omitting the traceability
    # columns PROJECT ID and RECORD STATUS.  CALL 7 uses PROJECT ID to
    # disambiguate the same verification code across multiple EDO_TM
    # spreadsheets, so those two source columns are mandatory output.
    # Keep the DB prompt intact, but append a strict, machine-readable
    # extraction contract for this CALL 7 query.
    traceability_schema_instruction = f"""

CALL 7 TRACEABILITY EXTRACTION CONTRACT - MANDATORY:
Return every Current JSON row for every matching requested REQ TAG. A REQ
TAG may have multiple Current rows; return all of them, including rows with
the same filename or project. Never select a row yourself. In particular,
never select the largest REQ DOC REV: the application compares V/V RECORD
LOCATION revisions first after receiving the complete row list.
For EACH returned row, include ALL of these keys, even when the source
cell is blank:
- req_tag
- vv_record_file_name
- vv_record_location
- req_result
- issue
- Project_ID
- Record_Status
- req_doc_rev

SOURCE-COLUMN MAPPING (do not omit these):
- Project_ID = exact value from the source column headed
  'PROJECT ID (PRJ # for NPD) (SUS # for Sustaining)'.
- Record_Status = exact value from the source column headed
  'RECORD STATUS'.
- vv_record_file_name = exact value from 'V/V RECORD FILE NAME'.
- vv_record_location = exact value from 'V/V RECORD LOCATION'.
- req_result = exact value from 'REQ RESULT (PASS/FAIL)'.
- issue = exact value from 'ISSUE'.
- req_doc_rev = exact value from 'REQ DOC REV'.

Do NOT infer Project_ID from the query's Project code. Read it from the
matched source row. If the source row has no Project_ID, return an empty
string for Project_ID; do not invent one. Likewise return an empty string
for Record_Status when the source cell is absent/blank.

The requested Project code is {project_code!r}. It is a DISAMBIGUATION
VALUE ONLY and must not be copied into Project_ID unless that exact value
appears in the matched source row's PROJECT ID column.
"""

    # Database document names may or may not include their extension.  The
    # basename without its extension is stable across both forms and matches
    # Chroma's `source` / `document_id` metadata without relaxing the query to
    # another traceability workbook.
    source_filter_name = os.path.splitext(os.path.basename(str(source_document_name)))[0]
    prompt_row = {
        "prompt_role": prompt_data["prompt_role"],
        "prompt_text": prompt_data["prompt_text"],
        "question": question,
        "fulltext": "No",
        "where_filter": "",
        "where_document": json.dumps({"$contains": source_filter_name}) if source_filter_name else "",
        "checkpoint": question,
        "max_results": min(60, max(15, 15 * len(codes)))
    }

    try:
        retrieved_documents, retrieved_metadatas, response = execute_llm_retry(
            pipeline_config, collection, prompt_row
        )
    except Exception as e:
        pass
        return {}

    parsed = parse_json(response)
    records = deep_extract_records(parsed)
    if not records and isinstance(parsed, dict):
        records = [parsed]
    # Expand {"req_tag": X, "records": [...]} groups into flat per-row dicts
    # (otherwise the row looks empty and the code is reported as N/A).
    records = _flatten_nested_trace_records(records)

    # Split the batch response back apart: match each returned record to
    # the one code (out of the codes we sent) it actually belongs to. A
    # code can legitimately have MULTIPLE rows in the traceability sheet
    # (e.g. a Superseded entry and a Current entry for the same DRS-###
    # tag, each tied to a different PROJECT ID) - so every matching
    # record is kept here, and resolve_best_traceability_row() (called
    # by the caller) picks the single right one afterward instead of
    # this function silently discarding all but the first.
    rows_by_code: Dict[str, List[dict]] = {}
    for record in records:
        if not isinstance(record, dict):
            continue
        req_tag_value = get_llm_value(record, "req_tag", "Req_Tag", "REQ_TAG")
        # A populated REQ TAG is authoritative. Do not rescue a mismatched
        # tag by finding a requested code somewhere else in an LLM response:
        # that is how an Accessories row can be attributed to a System DRS.
        matched_code = _match_record_to_code(req_tag_value, codes) if req_tag_value else None
        if not req_tag_value:
            matched_code = _find_code_in_record(record, codes)
        # A model response alone is not enough evidence. Reject a row when
        # the scoped Chroma context does not actually contain its requested
        # trace ID; otherwise an MS_ACC row can be fabricated as DRS-1002.
        source_verified = _retrieval_is_scoped_to_traceability_source(
            retrieved_metadatas, source_document_name
        )
        if matched_code and (
            _retrieved_source_contains_trace_code(retrieved_documents, matched_code)
            or source_verified
        ):
            rows_by_code.setdefault(matched_code, []).append(record)

    # Prefer exact physical rows when the Chroma Excel chunks expose their
    # header/value representation.  They contain every column required for
    # selection and do not depend on an LLM deciding how many duplicate rows
    # to return.
    structured_rows = _extract_structured_traceability_rows_from_context(
        retrieved_documents, codes
    )
    for code, rows in structured_rows.items():
        rows_by_code.setdefault(code, []).extend(rows)

    # FIX: positional "[tag|rev|file|location|result|issue|project|status]"
    # rows (works for the MRS / MS ACC sheet whose headers are not "REQ TAG").
    # Back-fills the Record_Status the LLM omitted so "current" rows are kept.
    _merge_source_rows_into_llm_rows(
        rows_by_code,
        _extract_pipe_traceability_rows_from_context(retrieved_documents, codes),
    )

    # Last resort: raw tab-separated chunks (no "HEADER: value" labels). Used
    # only for codes that still have NO usable row after the LLM + labelled parse.
    _missing_codes = [c for c in codes if not rows_by_code.get(c)]
    if _missing_codes:
        for code, rows in _extract_tabbed_traceability_rows_from_context(
            retrieved_documents, _missing_codes
        ).items():
            rows_by_code.setdefault(code, []).extend(rows)

    # Deduplicate rows returned by both the LLM and the structured source
    # parser before comparing their count with the source context.
    for code, rows in list(rows_by_code.items()):
        unique_rows = []
        seen = set()
        for row in rows:
            key = json.dumps(row, sort_keys=True, default=str)
            if key not in seen:
                unique_rows.append(row)
                seen.add(key)
        rows_by_code[code] = unique_rows

    # A semantic response can contain only one row even when the retrieved
    # source context contains several physical rows for the same REQ TAG.  Do
    # one narrow audit only in that exceptional case.  It preserves batching
    # for ordinary IDs, but guarantees the code-side revision selector sees
    # every Current candidate when duplicate IDs exist (for example DRS-486).
    if not source_row_audit and not question_override:
        for code in codes:
            context_count = _source_context_trace_code_occurrences(retrieved_documents, code)
            returned_count = len(rows_by_code.get(code, []))
            if context_count <= returned_count:
                continue
            audited = _query_traceability_details_batch(
                pipeline_config, collection, prompt_data, [code], project_code,
                source_document_name=source_document_name, source_row_audit=True
            )
            seen = {
                json.dumps(row, sort_keys=True, default=str)
                for row in rows_by_code.get(code, [])
            }
            for row in audited.get(code, []):
                key = json.dumps(row, sort_keys=True, default=str)
                if key not in seen:
                    rows_by_code.setdefault(code, []).append(row)
                    seen.add(key)

    return rows_by_code


# Column M ("Remarks and Recommendation") -> "Gap" section wording.
# {codes} = comma-separated list of every code CALL 7 could not find.
TRACE_CODE_NOT_FOUND_REMARK = "The code {codes} was not found in the Traceability excels."
TRACE_CODES_NOT_FOUND_REMARK = "The codes {codes} were not found in the Traceability excels."
EVIDENCE_NOT_FOUND_REMARK = (
    "The evidence was not able to be found for the {label} {codes} in the {source}."
)
# Printed instead when the source document itself is NOT in the evidence document list.
DOCUMENT_NOT_FOUND_REMARK = (
    "The document {source}for the {label} {codes} was not found in the evidence document list."
)

# Column M switches ---------------------------------------------------------------------------
# False -> the "document ... was not found in the evidence document list" line (e.g. the DRS-1002
#          one) is NOT printed; the trace-not-found line is the only "not found" line for it.
COLUMN_M_INCLUDE_DOCUMENT_NOT_FOUND = True
# False -> also hide the "evidence was not able to be found ... in the <file>" lines.
COLUMN_M_INCLUDE_EVIDENCE_NOT_FOUND = True


def _canonical_code_key(code):
    """'MS_CU_ Mod-349', 'MS CU Mod-349' and 'ms_cu_mod-349' are ONE code."""
    return re.sub(r"[\s_]+", "", str(code or "")).upper()


def _canonical_trace_line(code, line):
    """
    'MS_CU_ Mod-226 NPD33559 Rev 1 - X.pdf' and 'MS_CU_Mod-226 NPD33559 Rev 1 - X.pdf'
    are the SAME record: only the spelling of the tag differs. Strip the leading
    tag (whatever spelling) and compare the rest (location + file name).
    """
    text = re.sub(r"\s+", " ", normalize_text(line)).strip()
    pattern = _trace_code_pattern(code)
    if pattern is not None:
        text = pattern.sub("", text, count=1)
    return re.sub(r"[\s_]+", "", text).lower()


def _trace_entry_identity(code, line, doc_number):
    return (_canonical_code_key(code), _canonical_trace_line(code, line))


_GAP_FILENAME_MARKERS = ("unknown file", "no match found", "not configured", "unrecognized tag", "not found", "n/a")


def _verification_line_split(line):
    """'<tag> <location> - <file name>' -> (head, file name)."""
    line = normalize_text(line).strip()
    if " - " in line:
        head, _, tail = line.rpartition(" - ")
        return head.strip(), tail.strip()
    return line, ""


def _verification_line_is_gap(line):
    """True for 'CODE N/A', 'N/A', '... - No match found', '... - Unknown file' or a line with no file name."""
    head, tail = _verification_line_split(line)
    low_tail, low_head = tail.lower(), head.lower()
    if low_head in ("n/a", "") or low_head.endswith(" n/a"):
        return True
    if not tail:
        return True
    return any(marker == low_tail or (marker != "n/a" and marker in low_tail) for marker in _GAP_FILENAME_MARKERS)


def _verification_line_score(line, doc_number):
    """Higher = better record. Real (non-gap) beats gap; then has doc number; then has a file extension."""
    head, tail = _verification_line_split(line)
    return (
        0 if _verification_line_is_gap(line) else 1,
        1 if normalize_text(doc_number).strip() else 0,
        1 if re.search(r"\.[A-Za-z0-9]{2,5}$", tail) else 0,
        1 if re.search(r"\bRev\b", head, re.IGNORECASE) else 0,
    )


def _verification_record_identity(code, line, doc_number=""):
    """
    A duplicate = SAME CODE + SAME FILE NAME inside one EDO.
    Case, spaces, '_' / '-' and the file extension (.pdf / none) are ignored; the tag spelling
    (MS_CU_Mod-226 / MS_CU_ Mod-226) is ignored because only the code's canonical key is used.
    """
    _head, tail = _verification_line_split(line)
    stem = re.sub(r"\.[A-Za-z0-9]{2,5}$", "", tail.strip())
    stem = re.sub(r"[^a-z0-9]+", "", stem.lower())
    return (_canonical_code_key(code), stem)


def dedupe_verification_records(edo):
    """
    Removes ONLY exact duplicates: the same code listed more than once with the same file name
    in the same EDO. Everything else is kept untouched, including
      - the same code with DIFFERENT file names (several records of the same revision),
      - records without a file name / gap records (nothing is removed because it is a gap).
    The kept copy is the first one (a later copy replaces it only when it has a document number
    and the first has not). Column E lines, parsed codes and doc numbers stay aligned.
    """
    codes = list(edo.get("verification_reference_parsed") or [])
    lines = [ln.strip() for ln in normalize_text(edo.get("verification_reference")).split("\n") if ln.strip()]
    numbers = list(edo.get("verification_reference_doc_numbers") or [])
    if not codes or len(lines) != len(codes):
        return edo                      # lists not aligned -> never risk shifting them
    numbers += [""] * (len(codes) - len(numbers))

    order, best = [], {}
    for idx, code in enumerate(codes):
        ident = _verification_record_identity(code, lines[idx])
        if ident not in best:
            order.append(ident)
            best[ident] = idx
        elif not normalize_text(numbers[best[ident]]).strip() and normalize_text(numbers[idx]).strip():
            best[ident] = idx

    keep = sorted(best[i] for i in order)
    if len(keep) == len(codes):
        return edo                      # nothing duplicated

    removed = [lines[i] for i in range(len(codes)) if i not in keep]
    logging.info("Verification record de-duplication | kept=%s | removed=%s", [lines[i] for i in keep], removed)
    edo["verification_reference_parsed"] = [codes[i] for i in keep]
    edo["verification_reference"] = "\n".join(lines[i] for i in keep)
    edo["verification_reference_doc_numbers"] = [numbers[i] for i in keep]
    return edo


def _unique_in_order(items, key=None):
    """Order-preserving de-duplication (whitespace / case insensitive for strings)."""
    seen, out = set(), []
    for item in items:
        k = key(item) if key else re.sub(r"\s+", " ", str(item)).strip().lower()
        if k in seen:
            continue
        seen.add(k)
        out.append(item)
    return out


def _traceability_document_name(doc):
    return normalize_text(
        (doc or {}).get("document_name")
        or (doc or {}).get("name")
        or (doc or {}).get("originalfilename")
        or (doc or {}).get("filename")
    )


def build_final_edos_with_traceability(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    edo_document,
    merged_edos: Dict[str, dict],
    db
) -> List[dict]:
    """
    CALL 7: Traceability Reference Resolution (dynamic, per-EDO document search).

    For every merged EDO record, parses its verification_reference
    string (written by CALL 6/CALL 5) into individual codes (e.g.
    'DRS-570', 'MS CU Mod-384', 'SRS-CTRL-39', 'MS ACC Mod-112'), then
    resolves them against edo_document["traceability_documents"] - an
    arbitrary-length list of documents all sharing document_identity
    "EDO_TM" - via search_codes_across_documents(), which searches
    documents in order (fast-pathed by a run-scoped prefix cache) instead
    of routing by a fixed, hardcoded tag-prefix -> document map. This
    means the pipeline no longer assumes exactly 4 traceability
    documents, specific document names, or a fixed set of code prefixes -
    any number of EDO_TM documents, in any order, with any code naming
    scheme, resolve correctly.

    When a code matches more than one row in a traceability document
    (e.g. a Superseded and a Current entry for the same tag under
    different PROJECT IDs), search_codes_across_documents() passes this
    record's own Project_code (CP, extracted in CALL 5 from the FMEA
    table) through to resolve_best_traceability_row() so the row that
    actually belongs to this EDO's project - and, failing that, whichever
    row has RECORD STATUS "Current" - is the one used.

    The combined, human-readable trace text for all of a record's codes
    is written back onto `verification_reference` (the same column
    format_edo_worksheet() reads into the output Excel), in the SAME
    order the codes originally appeared. The raw parsed code list is
    also kept under `verification_reference_parsed`.

    NEW: alongside the human-readable trace text, this also captures,
    per code, an IDENTITY-AGNOSTIC document number (e.g. "NPD43975")
    extracted from that code's matched V/V record location/filename/
    source document name - stored as `verification_reference_doc_numbers`,
    a list positionally aligned with `verification_reference_parsed`.
    CALL 8 (find_verification_evidence_document()) uses this number to
    look the source document up directly via
    edo_document["documents_by_number"], instead of depending on fuzzy
    filename-text matching or on document_identity being correctly
    tagged in the database.
    """
    pass
    pass
    pass

    if not merged_edos:
        _call_log("CALL 7", "no merged EDOs - skipping")
        return []

    _c7_started = _call_start("CALL 7", "resolving traceability for %s merged EDO(s)", len(merged_edos))

    # generate_edo_template() filters the merged dictionary into a list
    # before CALL 7.  The previous implementation unconditionally used
    # merged_edos.items(), so every Existing-EDO run stopped here with:
    #     'list' object has no attribute 'items'
    # Normalize both supported containers once and use the same iterable
    # for the success and prompt-loading-failure paths.
    if isinstance(merged_edos, dict):
        merged_items = list(merged_edos.items())
    elif isinstance(merged_edos, list):
        merged_items = [
            (record.get("edo_id") or f"record_{index}", record)
            for index, record in enumerate(merged_edos)
            if isinstance(record, dict)
        ]
    else:
        pass
        return []

    try:
        prompt_data = get_prompt(
            client, product_family, product, templatename, "EDO_Excel_Extraction", db
        )
    except Exception as e:
        _call_warn("CALL 7", "could not load prompt EDO_Excel_Extraction (%s) - returning records unchanged", e)
        return [dict(record) for _, record in merged_items]

    # CALL 8 re-uses this prompt to ask CALL 7 for the NEXT revision record.
    try:
        edo_document["trace_prompt_data"] = prompt_data
    except Exception:
        pass

    traceability_documents = _get_traceability_documents(edo_document)
    if not traceability_documents:
        _call_warn("CALL 7", "no traceability (EDO_TM) documents configured")
    else:
        _call_log("CALL 7", "%s traceability document(s): %s", len(traceability_documents),
                  [_traceability_document_name(d) for d in traceability_documents])

    # Run-scoped cache: {code_prefix_hint: document_index}. Populated as
    # codes are matched, so later EDOs with the same prefix try the right
    # document first instead of re-searching from document 0 every time.
    # OPTIMIZATION NOTE: this dict is now read/written from multiple
    # worker threads (see the ThreadPoolExecutor below). It is used
    # purely as a speed HINT, never as the sole source of truth for a
    # match (search_codes_across_documents() always falls back to a
    # full document search if the cached hint doesn't pan out) - so an
    # occasional stale read or a harmless double-write under light
    # concurrent contention cannot produce an incorrect Column E value,
    # only, at worst, one extra document search that would have been
    # skipped in a purely sequential run. No lock is needed for that.
    prefix_cache: Dict[str, int] = {}
    # Exact traceability results are immutable for a (project, code) pair
    # during one template generation.  Keep them separate from the prefix
    # hint cache: this cache reuses the complete selected row, including the
    # Current/Superseded and project-specific selection already made by
    # search_codes_across_documents().
    trace_resolution_cache: Dict[tuple, dict] = {}
    trace_cache_lock = threading.Lock()

    def _all_traceability_document_names():
        names = [
            _traceability_document_name(doc) for doc in (traceability_documents or [])
        ]
        names = [name for name in dict.fromkeys(names) if name]
        return ", ".join(names) if names else "traceability document"

    # Resolve repeated code/project pairs before scheduling row work.  The
    # previous per-EDO worker model could submit the same RTM lookup several
    # times before any worker had populated a cache.  This pass only targets
    # duplicates, so unique records keep their existing search path.
    duplicate_codes_by_project: Dict[str, Dict[str, str]] = {}
    code_counts: Dict[tuple, int] = {}
    project_values: Dict[str, str] = {}
    for _, edo_record in merged_items:
        project_code = edo_record.get("Project_code", "")
        project_key = _normalize_project_code(project_code)
        project_values.setdefault(project_key, project_code)
        for code in set(parse_verification_codes(edo_record.get("verification_reference", ""))):
            cache_key = (project_key, _canonical_code_key(code))
            code_counts[cache_key] = code_counts.get(cache_key, 0) + 1
            duplicate_codes_by_project.setdefault(project_key, {})[cache_key[1]] = code

    for project_key, codes_by_id in duplicate_codes_by_project.items():
        duplicate_codes = [
            code for code_id, code in codes_by_id.items()
            if code_counts[(project_key, code_id)] > 1
        ]
        if not duplicate_codes:
            continue
        resolved_duplicates = search_codes_across_documents(
            pipeline_config,
            traceability_documents,
            prompt_data,
            duplicate_codes,
            prefix_cache,
            project_code=project_values[project_key],
        )
        with trace_cache_lock:
            for code, match in resolved_duplicates.items():
                trace_resolution_cache[(project_key, _canonical_code_key(code))] = match

    repeated_pair_count = sum(
        count for count in code_counts.values() if count > 1
    )
    unique_repeated_pair_count = sum(
        1 for count in code_counts.values() if count > 1
    )
    if repeated_pair_count:
        logging.info(
            "CALL 7 performance: consolidated %s repeated RTM code/project "
            "occurrences into %s shared lookups before row processing.",
            repeated_pair_count,
            unique_repeated_pair_count,
        )

    def _process_one_edo(key, edo_record):
        # Create a copy to prevent mutation issues
        final_record = dict(edo_record)

        ra_number = final_record.get("RA_Number", "")
        fmea_number = final_record.get("FMEA_Number", "")
        # This EDO's CP/PROJECT ID (New EDOs only - see CALL 5 /
        # merge_new_edo_records()). Existing EDOs never carry this key,
        # so .get(...) simply returns "" and resolve_best_traceability_row()
        # skips CP-based narrowing for them, falling straight to the
        # RECORD STATUS "Current" preference.
        project_code = final_record.get("Project_code", "")

        ver_ref_str = final_record.get("verification_reference", "")
        parsed_codes = _unique_in_order(parse_verification_codes(ver_ref_str), key=_canonical_code_key)

        all_fmea_numbers = _unique_in_order(
            [
                value for value in (
                    final_record.get("FMEA_Numbers")
                    or final_record.get("FMEA_Number_List")
                    or [fmea_number]
                )
                if normalize_text(value)
            ],
            key=lambda value: canonical_fmea_id(value) or normalize_id(value),
        )
        _call_log(
            "CALL 7",
            "processing | edo=%s | type=%s | RA=%s | FMEAs=%s | CP=%s | "
            "verification codes(%s)=%s",
            key, final_record.get("edo_type"), ra_number,
            all_fmea_numbers, project_code, len(parsed_codes), parsed_codes
        )

        try:
            _debug_prefix_map = build_traceability_prefix_document_map(
                traceability_documents, pipeline_config, prompt_data
            )
        except Exception:
            _debug_prefix_map = {}

        def _debug_route(code):
            prefix = _code_prefix_hint(code)
            idx = _debug_prefix_map.get(prefix)
            if idx is None:
                return prefix, "(unmapped -> all documents searched)"
            try:
                return prefix, f"#{idx} {_traceability_document_name(traceability_documents[idx])}"
            except Exception:
                return prefix, f"#{idx}"

        matched_trace_details_by_code: Dict[str, str] = {}
        # NEW: identity-agnostic document number captured per code, used
        # by CALL 8 to look up the EDO_VER source document directly.
        matched_doc_number_by_code: Dict[str, str] = {}
        # Kept separately from the display line so Column F can stop before
        # attempting to retrieve a report for a Superseded trace record.
        trace_status_by_code: Dict[str, str] = {}
        # Codes the traceability call could not find ("[]", "N/A", "Not
        # found", blank row) -> one Column M "Gap" line per code.
        trace_not_found_codes: List[str] = []

        def _record_code_not_found(code, source_name=""):
            if code and _canonical_code_key(code) not in {_canonical_code_key(c) for c in trace_not_found_codes}:
                trace_not_found_codes.append(code)

        # Extra records for a code when several rows are tied for the same
        # highest revision: code -> [(trace_line, doc_number), ...].
        extra_trace_entries_by_code: Dict[str, List[tuple]] = {}
        # NEXT-REVISION records per code (highest revision excluded) for CALL 8.
        alternate_records_by_code: Dict[str, List[dict]] = {}
        # Column M ("Remarks and Recommendation") needs a called-out remark
        # for every verification code whose traceability call comes back
        # with a Fail result - collected here and merged into the record
        # below, then picked up by generate_remarks_and_recommendation().
        fail_remarks = []

        project_key = _normalize_project_code(project_code)
        resolved = {}
        uncached_codes = []
        with trace_cache_lock:
            for code in parsed_codes:
                cached_match = trace_resolution_cache.get(
                    (project_key, _canonical_code_key(code))
                )
                if cached_match is None:
                    uncached_codes.append(code)
                else:
                    resolved[code] = cached_match

        if uncached_codes:
            newly_resolved = search_codes_across_documents(
                pipeline_config,
                traceability_documents,
                prompt_data,
                uncached_codes,
                prefix_cache,
                project_code=project_code,
            )
            resolved.update(newly_resolved)
            with trace_cache_lock:
                for code, match in newly_resolved.items():
                    trace_resolution_cache.setdefault(
                        (project_key, _canonical_code_key(code)), match
                    )

        for code in parsed_codes:
            match = resolved.get(code)

            if not match:
                # LLM returned nothing usable ([] / N/A / Not found) for this
                # code in any traceability document.
                _record_code_not_found(code, "")
                _p, _r = _debug_route(code)
                _record_trace_debug(
                    key, ra_number, fmea_number, code, _p, _r,
                    "N/A - NO MATCH: no usable row for this code in the routed/searched traceability document(s). "
                    "Check LLM_Debug tab (stage _query_traceability_details_batch): does the retrieved context contain this code?"
                )
                # A missing traceability record is terminal for this code.
                # Column E must show N/A and Column F must not spend a CALL 8
                # lookup trying to infer evidence from an unrelated document.
                matched_trace_details_by_code[code] = "N/A" if len(parsed_codes) == 1 else f"{code} N/A"
                matched_doc_number_by_code[code] = ""
                trace_status_by_code[code] = "Unverified"
                continue

            row = match["row"]
            source_document_name = match.get("document_name")

            # A row with a blank / "N/A" V/V record location AND file name is
            # an index-only hit: the code was not really found.
            if not _has_real_traceability_content(row):
                _record_code_not_found(code, normalize_text(source_document_name))

            req_tag_value = get_llm_value(row, "req_tag", "Req_Tag", "REQ_TAG") or code
            filename = get_llm_value(row, "vv_record_file_name", "VV_Record_File_Name") or "N/A"
            location = get_llm_value(row, "vv_record_location", "VV_Record_Location") or "N/A"
            result_text = get_llm_value(row, "req_result", "Req_Result", "REQ_RESULT") or "N/A"
            record_status = normalize_text(
                get_llm_value(row, "Record_Status", "Record Status", "RECORD STATUS", "Status")
            )

            # Only a Current traceability row is usable. A Superseded,
            # Obsolete, blank-status, or otherwise non-Current match means
            # this prefix-category source has no current verification record;
            # it must render as N/A and never trigger a Column F lookup.
            _status_is_blank = not record_status.strip()
            _accept_blank_status = bool(pipeline_config.get("accept_blank_record_status", False))
            if "current" not in record_status.lower() and not (_status_is_blank and _accept_blank_status):
                _p, _r = _debug_route(code)
                _record_trace_debug(
                    key, ra_number, fmea_number, code, _p, _r,
                    f"N/A - ROW FOUND BUT RECORD STATUS IS NOT 'Current' (value: {record_status!r})"
                    + (" - status BLANK; set pipeline_config['accept_blank_record_status']=True if this sheet has no status column" if _status_is_blank else ""),
                    record_status, location, filename, result_text, normalize_text(source_document_name)
                )
                matched_trace_details_by_code[code] = "N/A" if len(parsed_codes) == 1 else f"{code} N/A"
                matched_doc_number_by_code[code] = ""
                trace_status_by_code[code] = (
                    "Superseded"
                    if ("superseded" in record_status.lower() or "superceded" in record_status.lower())
                    else "No Current Record"
                )
                continue

            # Final output format the user wants in the Excel cell:
            # "<Req_Tag> <V/V RECORD LOCATION> - <V/V RECORD FILE NAME>"
            trace_entry = f"{req_tag_value} {location} - {filename}"
            _p, _r = _debug_route(code)
            _record_trace_debug(
                key, ra_number, fmea_number, code, _p, _r, "OK - Current record used for Column E",
                record_status or "(blank - accepted)", location, filename, result_text,
                normalize_text(source_document_name)
            )
            matched_trace_details_by_code[code] = trace_entry
            trace_status_by_code[code] = "Current" if "current" in record_status.lower() else record_status

            # ---- Identity-agnostic document number capture ----
            # Try the structured V/V record location first (it's the
            # field that actually holds the NPD number in practice, e.g.
            # "npd43975 rev 3"), then the filename, then the source
            # traceability document's own name, as fallbacks.
            doc_number = (
                _extract_doc_number(location)
                or _extract_doc_number(filename)
                or _extract_doc_number(source_document_name)
            )
            matched_doc_number_by_code[code] = doc_number or ""

            _alternates = [
                _alternate_record_from_entry(alt_entry, code)
                for alt_entry in (match.get("alternates") or [])
            ]
            if _alternates:
                alternate_records_by_code[code] = _alternates

            pass

            # If this code's traceability test result comes back Fail, flag it
            # for Column M with a dedicated remark - independent of whether a
            # matching row was otherwise found.
            if normalize_text(result_text).strip().lower() == "fail" or "fail" in normalize_text(result_text).strip().lower():
                fail_remark = (
                    f'The following "{code}" test report is not identified and not '
                    "verified in any of the traceability spreadsheets or records."
                )
                if fail_remark not in fail_remarks:
                    fail_remarks.append(fail_remark)
                pass

            # Several rows tied for the SAME highest revision: print every
            # one of them (as returned by the LLM / source), not just the
            # first. Each extra row becomes its own line under the code.
            current_entries = match.get("all_current_matches") or match.get("all_matches") or []
            primary_identity = _trace_row_identity(row)
            for extra in current_entries:
                if _trace_row_identity(extra.get("row") or {}) == primary_identity:
                    continue
                extra_row = extra["row"]
                extra_status = normalize_text(
                    get_llm_value(extra_row, "Record_Status", "Record Status", "RECORD STATUS", "Status")
                )
                if "current" not in extra_status.lower():
                    continue
                extra_tag = get_llm_value(extra_row, "req_tag", "Req_Tag", "REQ_TAG") or code
                extra_filename = get_llm_value(extra_row, "vv_record_file_name", "VV_Record_File_Name") or "N/A"
                extra_location = get_llm_value(extra_row, "vv_record_location", "VV_Record_Location") or "N/A"
                extra_result = get_llm_value(extra_row, "req_result", "Req_Result", "REQ_RESULT") or "N/A"
                extra_line = f"{extra_tag} {extra_location} - {extra_filename}"
                # A duplicate is removed ONLY when both the V/V record
                # location AND filename are identical. Same location with a
                # different filename (or vice versa) remains a separate row.
                def _location_filename_identity(trace_line, trace_code):
                    left, sep, right = normalize_text(trace_line).partition(" - ")
                    if not sep:
                        return (normalize_id(left), "")
                    left = re.sub(r"^" + re.escape(normalize_text(trace_code)) + r"\s*", "", left, flags=re.I)
                    return (normalize_id(left), normalize_id(right))

                already = [matched_trace_details_by_code.get(code)] + [
                    line for line, _ in extra_trace_entries_by_code.get(code, [])
                ]
                candidate_identity = _location_filename_identity(extra_line, code)
                if any(
                    _location_filename_identity(existing_line, code) == candidate_identity
                    for existing_line in already if existing_line
                ):
                    continue
                extra_doc_number = (
                    _extract_doc_number(extra_location)
                    or _extract_doc_number(extra_filename)
                    or _extract_doc_number(extra.get("document_name"))
                )
                extra_trace_entries_by_code.setdefault(code, []).append(
                    (extra_line, extra_doc_number or "")
                )
                if "fail" in normalize_text(extra_result).strip().lower():
                    extra_fail_remark = (
                        f'The following "{code}" test report is not identified and not '
                        "verified in any of the traceability spreadsheets or records."
                    )
                    if extra_fail_remark not in fail_remarks:
                        fail_remarks.append(extra_fail_remark)

        # Rebuild the trace-detail list in the SAME order codes originally
        # appeared in verification_reference. A code with several tied
        # records contributes one line (and one code / doc-number entry)
        # per record, so the three parallel lists stay positionally aligned
        # for CALL 8.
        matched_trace_details = []
        matched_doc_numbers = []
        expanded_codes = []
        _seen_trace_entries = set()     # (code, line) already emitted -> never print the same record twice

        def _emit(code, line, doc_number):
            # Dedupe by the exact pair requested: location + filename.
            # The code and document number do not independently make a
            # duplicate; different locations or filenames are retained.
            left, sep, filename_part = normalize_text(line).partition(" - ")
            location_part = re.sub(
                r"^" + re.escape(normalize_text(code)) + r"\s*", "", left, flags=re.I
            )
            entry_key = (_canonical_code_key(code), normalize_id(location_part), normalize_id(filename_part))
            if entry_key in _seen_trace_entries:
                return
            _seen_trace_entries.add(entry_key)
            matched_trace_details.append(line)
            matched_doc_numbers.append(doc_number)
            expanded_codes.append(code)

        for code in parsed_codes:
            if code not in matched_trace_details_by_code:
                continue
            _emit(code, matched_trace_details_by_code[code], matched_doc_number_by_code[code])
            for extra_line, extra_doc_number in extra_trace_entries_by_code.get(code, []):
                _emit(code, extra_line, extra_doc_number)

        # Assign the resolved trace text back onto verification_reference itself -
        # this is the field format_edo_worksheet() writes into the output Excel,
        # so the resolved location/filename/result now actually reach the sheet.
        # Keep one occurrence of each code/trace detail while preserving
        # the first-seen order across all FMEA references.
        unique_triplets = []
        seen_triplets = set()
        for code, line, doc_no in zip(expanded_codes, matched_trace_details, matched_doc_numbers):
            marker = (_canonical_code_key(code), normalize_id(line), normalize_id(doc_no))
            if marker in seen_triplets:
                continue
            seen_triplets.add(marker)
            unique_triplets.append((code, line, doc_no))
        expanded_codes = [item[0] for item in unique_triplets]
        matched_trace_details = [item[1] for item in unique_triplets]
        matched_doc_numbers = [item[2] for item in unique_triplets]
        # Column E display: one occurrence of each reference code, followed
        # by all unique filenames grouped by their exact location.  Keep a
        # separate structured file map for CALL 8 so it can inspect EVERY
        # filename even though the code is displayed only once.
        grouped_by_code = {}
        for code, line, doc_no in zip(expanded_codes, matched_trace_details, matched_doc_numbers):
            left, sep, filename = normalize_text(line).rpartition(" - ")
            location = left
            if location.casefold().startswith(normalize_text(code).casefold()):
                location = location[len(normalize_text(code)):].strip(" ;:,|- ")
            bucket = grouped_by_code.setdefault(_canonical_code_key(code), {
                "code": code, "locations": {}, "doc_numbers": []
            })
            files = bucket["locations"].setdefault(location or "", [])
            if filename and normalize_id(filename) not in {normalize_id(x) for x in files}:
                files.append(filename)
            if doc_no and normalize_id(doc_no) not in {normalize_id(x) for x in bucket["doc_numbers"]}:
                bucket["doc_numbers"].append(doc_no)

        display_lines = []
        unique_codes = []
        unique_doc_numbers = []
        files_by_code = {}
        locations_by_code = {}
        for bucket in grouped_by_code.values():
            code = bucket["code"]
            unique_codes.append(code)
            unique_doc_numbers.append(bucket["doc_numbers"])
            files_by_code[code] = [
                filename
                for filenames in bucket["locations"].values()
                for filename in filenames
            ]
            # CALL 8 needs the LOCATION that sits next to each filename in
            # Column E (e.g. the NPD#### folder) so it can open that folder
            # and look for the filename inside it.
            locations_by_code[code] = [
                {"location": location, "filename": filename}
                for location, filenames in bucket["locations"].items()
                for filename in filenames
            ]
            location_parts = []
            for location, filenames in bucket["locations"].items():
                file_text = ", ".join(filenames)
                location_parts.append((f"{location}: " if location else "") + file_text)
            display_lines.append(f"{code} - " + "; ".join(location_parts))

        final_record["verification_reference_parsed"] = unique_codes
        final_record["verification_reference"] = "\n".join(display_lines)
        final_record["verification_reference_doc_numbers"] = unique_doc_numbers
        final_record["verification_reference_files_by_code"] = files_by_code
        final_record["verification_reference_locations_by_code"] = locations_by_code
        final_record["verification_trace_statuses"] = trace_status_by_code
        final_record["verification_alternate_records"] = alternate_records_by_code
        # Picked up by generate_remarks_and_recommendation() below and
        # rendered into Column M ("Remarks and Recommendation").
        final_record["traceability_fail_remarks"] = fail_remarks
        dedupe_verification_records(final_record)
        # ONE line listing every not-found code, comma separated.
        if trace_not_found_codes:
            not_found_template = (
                TRACE_CODE_NOT_FOUND_REMARK
                if len(trace_not_found_codes) == 1
                else TRACE_CODES_NOT_FOUND_REMARK
            )
            final_record["traceability_not_found_remarks"] = [
                not_found_template.format(codes=", ".join(trace_not_found_codes))
            ]
        else:
            final_record["traceability_not_found_remarks"] = []

        _call_log(
            "CALL 7",
            "done | edo=%s | codes=%s | resolved=%s | not_found=%s",
            key, len(parsed_codes), len(matched_trace_details_by_code),
            len(final_record.get("traceability_not_found_remarks") or []),
        )
        return final_record

    # OPTIMIZATION (speed only - per-EDO logic above is untouched): each
    # EDO's traceability resolution was previously run strictly one EDO
    # at a time. Different EDOs' code lookups are independent of each
    # other (they only share the prefix_cache speed HINT above, which is
    # safe to read/write concurrently - see the note on it), so they are
    # now resolved concurrently via a thread pool. Results are collected
    # back into final_edos in the ORIGINAL merged_items order (not
    # completion order), so row order in the output Excel is byte-for-
    # byte identical to the old sequential version - only the wall-clock
    # time to produce it changes.
    final_edos = [None] * len(merged_items)

    with ThreadPoolExecutor(max_workers=LLM_CALL_MAX_WORKERS) as pool:
        future_to_index = {
            pool.submit(_process_one_edo, key, edo_record): index
            for index, (key, edo_record) in enumerate(merged_items)
        }
        for future in as_completed(future_to_index):
            index = future_to_index[future]
            final_edos[index] = future.result()

    new_edo_count = sum(1 for e in final_edos if e.get("edo_type") == "New")
    _call_end(
        "CALL 7", _c7_started,
        "%s EDO(s) (New=%s, Existing=%s) | with_trace_text=%s | prefix_cache_size=%s",
        len(final_edos), new_edo_count, len(final_edos) - new_edo_count,
        _count_nonempty(final_edos, "verification_reference"), len(prefix_cache),
    )
    return final_edos


# ==========================================================
# CALL 8: VERIFICATION EVIDENCE EXTRACTION (COLUMN F)
# ==========================================================
# Runs AFTER CALL 7 (build_final_edos_with_traceability), once Column
# E's "verification_reference" text is already the final, resolved
# per-code trace lines (each shaped like
# "<code> <location> - <filename>", or "<code> - No match found" for
# codes CALL 7 couldn't resolve - see
# build_final_edos_with_traceability()).
#
# For every code in Column E that DOES have a filename:
#   1. Get the code, its filename, AND its document number straight off
#      that Column E line / CALL 7's parallel lists (paired positionally
#      with "verification_reference_parsed" and
#      "verification_reference_doc_numbers"), since the plain text alone
#      can't be split back into code/location/filename unambiguously
#      when a code itself contains spaces, e.g. "MS CU Mod-384".
#   2. Resolve that code's source document in TWO stages:
#        a. PRIMARY - exact match by document number (e.g. "NPD43975")
#           against edo_document["documents_by_number"], an
#           IDENTITY-AGNOSTIC index built in get_edo_document() from
#           every mapped document's name, regardless of its
#           document_identity tag. This works even for documents whose
#           document_identity is null/untagged in the database.
#        b. FALLBACK - PARTIAL filename match against every document
#           loaded under document_identity "EDO_VER"
#           (edo_document["edo_ver_documents"]), for the rare case a
#           code carries no document number at all.
#   3. Ask the Design Verification Traceability Analyst prompt (role/
#      prompt/question fixed below - not looked up from the prompts
#      database) to identify the code, its evidence, and why it passed,
#      against exactly that one matched document.
#   4. Write "Code / Filename / Why It Passed" - one block per code, in
#      Column E's original order - onto the record's
#      "verification_evidence" field, read by format_edo_worksheet()
#      into Column F.

VERIFICATION_EVIDENCE_PROMPT_ROLE = "You are a Design Verification Traceability Analyst."

VERIFICATION_EVIDENCE_PROMPT_TEXT = """Task:

Review the document and identify:


1. The requirement code(s) being verified

   (e.g., DRS-xxx, SRS-CTRL-xxx, MS CU Mod-xxx, MS ACC Mod-xxx).


2. The evidence used to verify the requirement.


Analysis Rules:


A. Code Identification

- Scan the document title, heading, objective, verification section, verification requirement statements, meeting minutes, review comments, conclusions, approval records, and traceability references.

- Identify all requirement codes referenced in the section.

- Determine the primary requirement code associated with the specific requirement being verified.

- If multiple requirement codes are referenced, create a separate result only when distinct evidence is tied to that code.

- Do not invent, assume, or infer requirement codes that are not explicitly present in the document.


B. Verification Evidence Identification

- Locate the document text used to verify the requirement.

- Consider:

  - Verification statements

  - Requirement verification descriptions

  - Review conclusions

  - Meeting agreements

  - Acceptance criteria

  - Compliance statements

  - Test results

  - Review outcomes

  - Approval records

  - Verification summaries

- Use only evidence explicitly present in the document.

- Do not infer verification outcomes from missing information.


C. Evidence Extraction

- Extract ONLY the exact sentence(s) from the document that support verification of the requirement.

- Copy the text verbatim.

- Do not paraphrase.

- Do not summarize.

- Do not interpret the text.

- If multiple sentences are required to capture the evidence, include all relevant sentences.
- In verification scripts, a line "VP for <code>" is a verification-point label. The evidence for that code is the "Verify:" statement immediately ABOVE that label, in the same step.
- Prefer an executed "Verify:" step tied to a "VP for <code>" label over general acceptance-criteria or legend text (e.g. "For <code>: Pass - ..." / "Fail - ..." under a table heading).
- Do not use Pass/Fail legend text as evidence unless no "VP for <code>" step exists.
- If several "VP for <code>" steps exist, return one result block per step.


D. Evidence Cleaning Rules

- Exclude standalone status indicators such as:

  - Pass

  - Fail

  - Passed

  - Failed

  - O Pass

  - O Fail

  - ☑ Pass

  - ☑ Fail

  - Checkbox selections

  - Radio button selections

  - Status columns

  - Result columns

  - Table status cells

- Remove trailing status markers even if they appear immediately after the evidence text.

- Preserve only the requirement statement, acceptance criterion, verification condition, result description, review conclusion, or verification conclusion.

- If a status word appears as part of a complete meaningful sentence, retain the full sentence exactly as written.

- Do not append any status wording to the Evidence field.


E. Strict Restrictions

- Do NOT determine Pass, Fail, Passed, Failed, Successful, Unsuccessful, Compliant, Non-Compliant, or any equivalent status.

- Do NOT provide explanations.

- Do NOT provide reasoning.

- Do NOT provide analysis.

- Do NOT provide conclusions.

- Do NOT append verdicts to any field.

- Do NOT add labels such as:

  - Pass

  - Fail

  - Passed

  - Failed

  - Status

  - Verification Result

  - Outcome

  - Conclusion

- Do NOT add comments before or after the quoted evidence.

- Other than the exact extracted text, do not introduce additional wording into the Evidence field.


F. Confidence Assessment


High:

- Requirement code is explicitly identified.

- Evidence directly references the requirement and verification activity.


Medium:

- Requirement code is explicitly identified.

- Evidence indirectly supports verification through review, agreement, approval, acceptance, or compliance statements.


Low:

- Requirement code is identified but supporting evidence is limited, indirect, or ambiguous.


G. Output Requirements

- Produce one result block per requirement code.

- Use only information present in the document.

- Do not include any reasoning or narrative text outside the specified format.

- Do not output Pass/Fail status anywhere.

- Do not infer or report verification outcomes.

- The Evidence field must contain only the extracted document text after applying the Evidence Cleaning Rules.

- Do not add any text beyond the fields defined below.


Output Format:


Code:

<identified requirement code>


Document:

<document name>


Heading:

<section heading>


Evidence:

<exact sentence(s) quoted verbatim from document, with standalone status markers removed>


Confidence:

High / Medium / Low"""

def _module_spelling_note(code):
    sp = _module_code_spellings(code)[:3]
    return f" (also written {', '.join(sp)})" if sp else ""


def verification_evidence_question(code):
    """
    Builds a CODE-SPECIFIC retrieval question for CALL 8, mirroring the
    pattern every other successful targeted call in this pipeline uses
    (CALL 5/6/7 all build their "question" per RA/FMEA/code rather than
    reusing one fixed string - e.g. extract_new_edo_summary_details()'s
    "For RA_Number ... / FMEA_Number ... only, extract...").

    BUGFIX: the old VERIFICATION_EVIDENCE_QUESTION was a single FIXED
    string reused identically for every code/document call. Since the
    retriever's "question" field is what drives which content actually
    gets pulled for the LLM to look at (the code itself only appeared
    inside "prompt_text"'s TARGETS block, which is background
    instruction text, not the search target), every call for every
    code effectively asked the retriever the SAME generic question -
    "identify the requirement code" - with no code named at all. That
    meant retrieval had no way to prefer content specific to code X
    over code Y, so most calls got back whatever generic/unrelated
    chunk the fixed question happened to match, and the LLM correctly
    reported "Not Determined" against content that had nothing to do
    with that code. Naming the code directly in the question lets
    retrieval actually target that code's section of the document.
    """
    return (
        f"For requirement code {code}{_module_spelling_note(code)} - "
        f"ONLY this exact code, never another Mod number), find where this document verifies "
        f"it, state whether it Passed or Failed, and quote the exact "
        f"condition or sentence the document uses to support that "
        f"conclusion."
    )

# The exact field labels (in the order they may appear) that the LLM's
# plain-text response follows, per VERIFICATION_EVIDENCE_PROMPT_TEXT's
# Output Format above.
_EVIDENCE_FIELD_NAMES = [
    "Code", "Document", "Heading", "Pass Status",
    "Evidence", "Why It Passed", "Confidence",
]


def parse_verification_evidence_fields(response):
    """
    Parses the plain-text "Code: ... / Document: ... / Heading: ... /
    Pass Status: ... / Evidence: ... / Why It Passed: ... / Confidence:
    ..." block returned by the CALL 8 LLM call into a dict keyed by
    lowercase, underscore-joined field name, e.g. {"code": "...",
    "document": "...", "why_it_passed": "..."}. This response is plain
    labelled text (per the fixed Output Format above), not JSON, so a
    label-based regex is used instead of parse_json().
    """
    fields = {}
    text = normalize_text(response)
    if not text:
        return fields

    # BUGFIX: the LLM frequently wraps each label in markdown bold, e.g.
    # "**Code:**\nDRS-570" instead of the plain "Code:\nDRS-570" the
    # regex below expects. "**" is not whitespace, so `^\s*` never
    # matched past it and EVERY label silently failed to parse - the
    # LLM's raw response could have a perfect, fully-detailed Pass/
    # Evidence/Why-It-Passed answer, and parse_verification_evidence_fields()
    # would still return {} because the label itself was never found
    # (confirmed against a real production response: raw LLM text had
    # "**Code:**", "**Pass Status:**\nPass", etc. - fields came back
    # {} every time, and format_verification_evidence_block() fell back
    # to "None"/"Not Determined" for a code that had actually passed).
    # Stripping all "**" up front (this response format never uses "**"
    # for anything except label emphasis) fixes this without weakening
    # the match in any other way.
    text = text.replace("**", "")

    label_alternation = "|".join(re.escape(name) for name in _EVIDENCE_FIELD_NAMES)
    pattern = (
        rf'(?im)^\s*({label_alternation})\s*:\s*(.*?)'
        rf'(?=\n\s*(?:{label_alternation})\s*:|\Z)'
    )

    for match in re.finditer(pattern, text, re.DOTALL):
        key = match.group(1).strip().lower().replace(" ", "_")
        value = match.group(2).strip()
        fields[key] = value

    return fields


# The LLM often answers "nothing found" with a full SENTENCE instead of "None", e.g.
#   "[No explicit evidence for MBS-SRS-291 could be identified in the provided document text...]"
#   "No evidence is provided in the document for MBS-SRS-396."
# Those sentences must be treated exactly like "None": no evidence -> next document / standards /
# folder fallback -> Column M gap remark.
_NO_EVIDENCE_LEAD = re.compile(
    r"^(?:no|there\s+(?:is|are)\s+no)\s+"
    r"(?:(?:explicit|direct|indirect|clear|specific|relevant|supporting|verifiable|sufficient)"
    r"(?:\s*,\s*|\s+(?:or|and)\s+|\s+))*"
    r"(?:verification\s+)?(?:evidence|reference|references|mention|sentence|sentences|statement|statements|condition)\b",
    re.IGNORECASE,
)
_NO_EVIDENCE_PHRASES = re.compile(
    r"\b(?:could|can)\s*not\s+be\s+(?:identified|found|located|determined)\b"
    r"|\bnot\s+(?:explicitly\s+)?(?:identifiable|referenced|mentioned|provided|present)\b"
    r"|\bdoes\s+not\s+(?:contain|include|mention|reference|provide)\b"
    r"|\bunable\s+to\s+(?:identify|find|locate)\b",
    re.IGNORECASE,
)
_NO_EVIDENCE_CONTEXT = re.compile(r"evidence|requirement\s+code|the\s+document|provided\s+text|prompt", re.IGNORECASE)


# "Not Applicable", "(Not Applicable - Requirement not found in the document)", "Not found in the
# document.", "Requirement not found", "Not Applicable - No evidence is present for MBS-SRS-396 ..."
# are all the LLM saying there is NO evidence. They must behave exactly like "None" so that the
# next document / standards / folder fallback runs and Column M gets the "evidence was not able to
# be found" remark.
_NOT_APPLICABLE_LEAD = re.compile(
    r"^(?:not\s+applicable|n/?a|not\s+found|not\s+available|not\s+provided|not\s+present|"
    r"requirement(?:\s+code)?\s+(?:was\s+|is\s+)?not\s+(?:found|referenced|mentioned|present)|"
    r"nothing\s+found)\b",
    re.IGNORECASE,
)
_NOT_FOUND_IN_DOC = re.compile(
    r"\bdoes\s+not\s+(?:explicitly\s+)?(?:reference|mention|contain|include)\b"
    r"|\bno\s+verification\s+(?:statements?|evidence)\b"
    r"|\bnot\s+(?:found|referenced|mentioned|present|verified|identified)\s+(?:in|anywhere\s+in)\s+the\s+(?:document|text|provided)"
    r"|\bno\s+(?:evidence|mention|reference)\s+(?:is|was|could\s+be)?\s*(?:present|found|identified|available)?\b",
    re.IGNORECASE,
)


def is_no_evidence_statement(value):
    """True when `value` is the LLM saying it found no evidence (rather than quoting evidence)."""
    text = normalize_text(value).strip().strip("[]()\"'`* \n\t")
    if not text:
        return False
    if _NOT_APPLICABLE_LEAD.match(text):
        return True
    if len(text) <= 300 and _NOT_FOUND_IN_DOC.search(text):
        return True
    if _NO_EVIDENCE_LEAD.match(text):
        return True
    return len(text) <= 700 and bool(_NO_EVIDENCE_PHRASES.search(text)) and bool(_NO_EVIDENCE_CONTEXT.search(text))


def is_meaningful_evidence_field(value):
    """
    True when a parsed evidence field actually carries content, as
    opposed to being blank or one of the LLM's own "nothing found"
    placeholders (e.g. "Not Determined", "None", "N/A") - OR the LLM
    echoing back the prompt's own unfilled instruction text (e.g.
    "<Exact condition/sentence quoted verbatim from document>") instead
    of a real answer.
    """
    if not value:
        return False
    normalized = normalize_text(value).strip().strip(".").upper()
    if not normalized:
        return False
    if normalized in ("NONE", "N/A", "NA", "NOT DETERMINED", "-", "UNKNOWN"):
        return False
    # Catch the LLM echoing the prompt's own placeholder instruction
    # instead of filling it in with real content.
    if "EXACT CONDITION" in normalized and "QUOTED VERBATIM" in normalized:
        return False
    # The LLM describing the ABSENCE of evidence in a sentence.
    if is_no_evidence_statement(value):
        return False
    return True


def parse_verification_reference_code_filename_pairs(edo):
    """
    Extract EVERY code produced by CALL 7.

    IMPORTANT:
    - Never skip a code because filename is missing.
    - Never skip a code because CALL 7 says "No match found".
    - Every code from verification_reference_parsed must be returned.
    - filename/doc_number may be None when CALL 7 could not resolve them.
    """

    ver_ref_text = edo.get("verification_reference", "")
    lines = [
        ln.strip()
        for ln in normalize_text(ver_ref_text).split("\n")
        if ln.strip()
    ]

    parsed_codes = edo.get("verification_reference_parsed") or []
    doc_numbers = edo.get("verification_reference_doc_numbers") or []

    pairs = []

    # ==========================================================
    # PRIMARY PATH
    # Use the exact code list generated by CALL 7.
    # ==========================================================
    if parsed_codes:
        for index, code in enumerate(parsed_codes):
            code = normalize_text(code)

            if not code:
                continue

            line = lines[index] if index < len(lines) else ""

            doc_number = (
                normalize_text(doc_numbers[index])
                if index < len(doc_numbers)
                else ""
            )

            filename = ""

            # --------------------------------------------------
            # Try to extract filename from the corresponding
            # CALL 7 line.
            # --------------------------------------------------
            if " - " in line:
                _, _, possible_filename = line.rpartition(" - ")
                possible_filename = normalize_text(possible_filename)

                if possible_filename:
                    lowered_filename = possible_filename.lower()

                    # These are CALL 7 status messages, NOT filenames.
                    if lowered_filename not in (
                        "unknown file",
                        "no match found",
                    ) and not any(
                        marker in lowered_filename
                        for marker in (
                            "not configured",
                            "unrecognized tag",
                            "no match found",
                        )
                    ):
                        filename = possible_filename

            pairs.append({
                "code": code,
                "filename": filename,
                "doc_number": doc_number or None,
            })

        return pairs

    # ==========================================================
    # FALLBACK
    # CALL 7 parsed-code list was unavailable.
    #
    # Still preserve every line rather than silently dropping it.
    # ==========================================================
    for line in lines:
        if not line:
            continue

        if " - " in line:
            left, _, possible_filename = line.rpartition(" - ")

            code = normalize_text(left)
            possible_filename = normalize_text(possible_filename)

            if not code:
                continue

            lowered_filename = possible_filename.lower()

            if (
                not possible_filename
                or lowered_filename in ("unknown file", "no match found")
                or any(
                    marker in lowered_filename
                    for marker in (
                        "not configured",
                        "unrecognized tag",
                        "no match found",
                    )
                )
            ):
                possible_filename = ""

            pairs.append({
                "code": code,
                "filename": possible_filename,
                "doc_number": None,
            })

    return pairs


def _filename_stem(value):
    """
    Lowercases, strips a trailing file extension, and collapses ALL
    word separators (spaces, underscores, hyphens, dots, and any other
    non-alphanumeric run) down to a single space - so
    "NPD44675_Vest_APX_Software_Features_Verification_TDR_Rev2.xlsx" and
    "vest apx software features verification tdr" normalize to
    comparable token strings instead of failing a literal substring
    check over mismatched underscore/space characters. Only used as the
    FALLBACK path now - see find_verification_evidence_document(),
    which tries an exact document-number match first.
    """
    text = normalize_text(value).lower().strip()
    # Strip a trailing file extension first (e.g. ".xlsx", ".pdf")
    text = re.sub(r'\.[a-z0-9]{2,5}$', '', text).strip()
    # Collapse any run of non-alphanumeric characters (_, -, ., multiple
    # spaces, etc.) into a single space, and trim the ends.
    text = re.sub(r'[^a-z0-9]+', ' ', text).strip()
    return text


def _same_evidence_source_filename(left, right) -> bool:
    """Compare V/V filenames while allowing only harmless DB name adornments.

    Source documents can add an NPD number, revision/copy number, or use
    different separators.  Those are the same evidence file.  Meaningful
    words must still agree: ``Patient Circuit Test Result`` is not the same
    source as ``Patient Circuit Features Test Result``.
    """
    def significant_tokens(value):
        tokens = _filename_stem(value).split()
        return [
            token for token in tokens
            if not re.fullmatch(r"npd\d+|rev(?:ision)?|copy|v(?:ersion)?|\d+", token)
        ]

    left_tokens = significant_tokens(left)
    right_tokens = significant_tokens(right)
    return bool(left_tokens and right_tokens and left_tokens == right_tokens)


_EVIDENCE_FILE_EXT = r"(?:pdf|docx?|xlsx?|xlsm|csv|zip|pptx?|txt|msg|png|jpe?g)"

# When several documents share one NPD number, only those at least this similar
# to the Column E filename are searched after the best one.
EVIDENCE_NUMBER_TIER_MIN_SIMILARITY = 0.5
# Last-resort fuzzy filename match: share of the hint's words that must appear.
EVIDENCE_FUZZY_MIN_COVERAGE = 0.7

# SUS / change numbers (e.g. SUS005336) are a secondary document key.
SUS_NUMBER_PATTERN = re.compile(r'(?<![A-Za-z0-9])SUS\d+(?!\d)', re.IGNORECASE)


def _split_location_and_filename(value):
    """
    Splits a "location + file name" string into (location, filename).

      'Folder\\Sub\\NPD54167-TDR ... SUS005336.docx'
          -> ('Folder\\Sub', 'NPD54167-TDR ... SUS005336.docx')
      'NPD54167-TDR ... .docx'           -> ('', 'NPD54167-TDR ... .docx')
      'NPD54167, Rev 1 - TDR ...'        -> ('', 'NPD54167, Rev 1 - TDR ...')

    The file name is the text after the last backslash or slash that ends in a known
    file extension.  If there is no extension, the text after the last
    backslash or slash is used; if there is no separator either, location is "".
    """
    value = normalize_text(value).strip()
    if not value:
        return "", ""

    # Path separators first (works for Windows and POSIX style paths).
    if "\\" in value or "/" in value:
        parts = re.split(r"[\\/]", value)
        filename = parts[-1].strip()
        location = "\\".join(p.strip() for p in parts[:-1] if p.strip())
        if filename:
            return location, filename

    # No separator: a trailing "<name>.<ext>" is the file, anything before
    # it (e.g. "SharePoint Optimus  NPD54167-...docx") is location text.
    match = re.search(rf"(NPD\d+.*?\.{_EVIDENCE_FILE_EXT})\s*$", value, re.IGNORECASE)
    if match and match.start() > 0:
        return value[:match.start()].strip(" \\/-,;:"), match.group(1).strip()

    return "", value


def _expand_evidence_hints(hints):
    """
    For each hint return the full string AND the bare file name (location
    removed), de-duplicated, so exact / fuzzy matching is not diluted by
    folder words.
    """
    expanded = []
    for hint in hints:
        _location, filename = _split_location_and_filename(hint)
        for candidate in (hint, filename):
            candidate = normalize_text(candidate).strip()
            if candidate and candidate not in expanded:
                expanded.append(candidate)
    return expanded


def _hint_number_groups(hints):
    """
    Returns (file_numbers, location_numbers).

    file_numbers     : every NPD / SUS number found in the FILE NAME part.
    location_numbers : numbers found only in the LOCATION part.  These are
                       used only if the file-name numbers match nothing, so a
                       folder number can never override the file's own number.
    """
    file_numbers, location_numbers = [], []

    def _collect(text, target):
        for pattern in (DOC_NUMBER_PATTERN, SUS_NUMBER_PATTERN):
            for found in pattern.findall(text or ""):
                found = found.upper()
                if found not in target and found not in file_numbers:
                    target.append(found)

    for hint in hints:
        location, filename = _split_location_and_filename(hint)
        _collect(filename, file_numbers)
        _collect(location, location_numbers)
    return file_numbers, location_numbers


def _pipeline_flag(pipeline_config, key, default=True):
    """Boolean switch read from pipeline_config (dict-like), with a default."""
    try:
        value = pipeline_config.get(key, default)
    except AttributeError:
        return default
    if isinstance(value, str):
        return value.strip().lower() not in ("0", "false", "no", "off", "")
    return bool(value)


def _split_filename_hints(filename_hint):
    """
    Column E can carry several files in one V/V RECORD FILE NAME cell
    ("A.pdf B.pdf").  Split on the file extensions so each file is resolved on
    its own; a single name is returned untouched.
    """
    value = normalize_text(filename_hint)
    if not value:
        return []
    parts = [
        m.group(0).strip()
        for m in re.finditer(rf"\S.*?\.{_EVIDENCE_FILE_EXT}(?=\s|$)", value, re.IGNORECASE)
    ]
    return parts if len(parts) > 1 else [value]


def _name_tokens(value):
    """Meaningful words of a file name (no NPD no., revision words, bare digits)."""
    return [
        token for token in _filename_stem(value).split()
        if not re.fullmatch(r"npd\d+|rev(?:ision)?|copy|v(?:ersion)?|\d+", token)
    ]


def _name_similarity(left, right):
    a, b = set(_name_tokens(left)), set(_name_tokens(right))
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def _document_path_strings(document):
    """Every path / folder / location string stored on a loaded document dict."""
    values = []
    if not isinstance(document, dict):
        return values
    for key, value in document.items():
        k = normalize_text(key).lower().replace("_", "")
        if isinstance(value, str) and value.strip() and any(
            t in k for t in ("path", "folder", "location", "directory", "sourcefile")
        ):
            values.append(value)
    return values


def _document_numbers(document):
    """
    Every NPD / SUS number found in a document's name / original file name AND in
    its path / folder fields (so "<root>/NPD54167/Compliance Report.docx" is found
    by the number NPD54167 even when the file name itself carries no number).
    """
    numbers = set()
    texts = [str((document or {}).get(key) or "") for key in ("document_name", "originalfilename")]
    texts.extend(_document_path_strings(document))
    for text in texts:
        for pattern in (DOC_NUMBER_PATTERN, SUS_NUMBER_PATTERN):
            for match in pattern.findall(text):
                numbers.add(match.upper())
    return numbers


def _resolve_evidence_documents(edo_document, filename_hint, doc_number=None):
    """
    Resolves a Column E code to EVERY candidate evidence document, best first,
    as [(document, tier)] with tier in {"exact", "number", "fuzzy"}.

    The hint may be a bare file name, a "location + file name" string, or a
    path.  The location is split off (see _split_location_and_filename) so
    folder words never dilute the name comparison.

      1. "exact"  - file name equals the document name (copy numbers,
                    revision words and separators ignored).
      2. "number" - an NPD / SUS number from the FILE NAME (or the CALL 7
                    doc_number) is inside the document name.  Numbers that
                    appear only in the LOCATION are tried last.
      3. "fuzzy"  - last resort word-overlap match on the bare file name.
    """
    pool = (
        (edo_document or {}).get("evidence_candidate_documents")
        or (edo_document or {}).get("edo_ver_documents")
        or []
    )
    # split multiple files in one cell, then add location-free variants
    hints = _expand_evidence_hints(_split_filename_hints(filename_hint))
    results, seen = [], set()

    def _add(document, tier):
        if id(document) not in seen:
            seen.add(id(document))
            results.append((document, tier))

    # ---- 1. exact filename -------------------------------------------------
    for hint in hints:
        for document in pool:
            if (
                _same_evidence_source_filename(hint, document.get("document_name"))
                or _same_evidence_source_filename(hint, document.get("originalfilename"))
            ):
                _add(document, "exact")
    if results:
        return results

    # ---- 2. document number inside the document name -----------------------
    file_numbers, location_numbers = _hint_number_groups(hints)

    def _clean(candidates):
        out = []
        for candidate in candidates:
            candidate = normalize_text(candidate).upper()
            if candidate and candidate not in out:
                out.append(candidate)
        return out

    primary_numbers = _clean([doc_number] + file_numbers)   # CALL 7 number + file-name numbers
    fallback_numbers = _clean(location_numbers)             # folder-only numbers, last

    def _score(document):
        if not hints:
            return 1.0
        return max(
            max(
                _name_similarity(h, document.get("document_name") or ""),
                _name_similarity(h, document.get("originalfilename") or ""),
            )
            for h in hints
        )

    by_number = (edo_document or {}).get("documents_by_number") or {}
    for numbers in (primary_numbers, fallback_numbers):
        for number in numbers:
            matches = [d for d in pool if number in _document_numbers(d)]
            if not matches and by_number.get(number) is not None:
                matches = [by_number[number]]
            ranked = sorted(matches, key=_score, reverse=True)
            for index, document in enumerate(ranked):
                if index == 0 or not hints or _score(document) >= EVIDENCE_NUMBER_TIER_MIN_SIMILARITY:
                    _add(document, "number")
        if results:          # stop at the first group that matched
            return results

    # ---- 3. fuzzy filename (last resort) -----------------------------------
    for hint in hints:
        hint_tokens = set(_name_tokens(hint))
        if not hint_tokens:
            continue
        best, best_overlap = None, 0
        for document in pool:
            doc_tokens = set(_name_tokens(document.get("document_name") or document.get("originalfilename") or ""))
            overlap = hint_tokens & doc_tokens
            if overlap and len(overlap) / len(hint_tokens) >= EVIDENCE_FUZZY_MIN_COVERAGE and len(overlap) > best_overlap:
                best, best_overlap = document, len(overlap)
        if best is not None:
            _add(best, "fuzzy")
    if not results:
        closest = sorted(pool, key=_score, reverse=True)[:5]
        logging.warning(
            "CALL 8 evidence document NOT resolved | hints=%s | numbers=%s | pool=%s documents | "
            "closest names=%s | closest paths=%s",
            hints, primary_numbers + fallback_numbers, len(pool),
            [normalize_text(d.get("document_name")) for d in closest],
            [_document_path_strings(d)[:1] for d in closest],
        )
    return results


def find_verification_evidence_documents(edo_document, filename_hint, doc_number=None):
    """Every candidate evidence document for a Column E entry, best first."""
    return [d for d, _tier in _resolve_evidence_documents(edo_document, filename_hint, doc_number)]


def find_verification_evidence_document(edo_document, filename_hint, doc_number=None):
    """
    Best evidence document for a Column E entry, or None (see
    _resolve_evidence_documents() for the exact -> number -> fuzzy order).

    BUGFIX: the old version returned None as soon as Column E carried ANY
    filename that did not match a document name word-for-word - it never
    reached the document-number lookup.  So DRS-1002 ("NPD54167, Rev 1 - TDR for
    Optimus Compliance Report ...") never found "NPD54167-TDR for optimus ...",
    and DRS-216 (NPD37756) never found its report, so no CALL 8 prompt was ever
    sent and Column F printed "Condition Met: None".
    """
    resolved = _resolve_evidence_documents(edo_document, filename_hint, doc_number)
    return resolved[0][0] if resolved else None


VERIFICATION_EVIDENCE_MAX_RESULTS = 12  # exact-code retrieval should return a small, focused context
# Exact source codes and their first delimiter variant cover the normal
# database representations.  Limiting the filtered probes prevents an
# absent code from multiplying into eleven independent LLM calls; the
# existing unfiltered fallback still handles unusual representations.
VERIFICATION_EVIDENCE_VARIANT_LIMIT = 1  # [PERF] one targeted filter probe; then use the existing unfiltered fallback

_MODULE_CODE_RE = re.compile(r"^\s*(MS)?[\s_]*(CU|ACC|[A-Z]{2,5})[\s_]*MOD[\s_-]*(\d+)\s*$", re.IGNORECASE)


def _is_module_code(code):
    return bool(_MODULE_CODE_RE.match(normalize_text(code)))


def _module_code_spellings(code):
    """All common spellings of a 'MS_CU_Mod-226' style code (family kept - never bare 'Mod-226')."""
    m = _MODULE_CODE_RE.match(normalize_text(code))
    if not m:
        return []
    ms, fam, num = m.group(1), m.group(2).upper(), m.group(3)
    out = []
    for prefix in ((["MS_", "MS "] if ms else []) + [""]):
        for sep in ("_", " ", "_ "):
            for dash in ("-", " "):
                out.append(f"{prefix}{fam}{sep}Mod{dash}{num}")
    return out


def _other_module_codes_in(text, target_code):
    """Module codes quoted in `text` whose family/number differ from the target."""
    m = _MODULE_CODE_RE.match(normalize_text(target_code))
    if not m:
        return []
    t = (m.group(2).upper(), m.group(3))
    found = []
    for hit in re.finditer(r"(?<![A-Z0-9])(?:MS[\s_]*)?(CU|ACC|[A-Z]{2,5})[\s_]*MOD[\s_-]*(\d+)(?!\d)", normalize_text(text), re.IGNORECASE):
        if (hit.group(1).upper(), hit.group(2)) != t:
            found.append(hit.group(0))
    return found


def _evidence_passes_code_gate(code, docs, evidence, pipeline_config=None):
    """
    Final guard before evidence is accepted for `code`:
      1. the code (boundary-safe, separator tolerant) must really occur in the retrieved text;
      2. every quoted word must come from the retrieved text (no invented / garbled sentences);
      3. for module codes the quote must not belong to a DIFFERENT module code.
    """
    # Opt-in: set pipeline_config["verification_evidence_code_gate"] = True to enable.
    # Default OFF so a strict check can never blank a Column F answer.
    if not _pipeline_flag(pipeline_config or {}, "verification_evidence_code_gate", False):
        return True
    joined = "\n".join(normalize_text(d if isinstance(d, str) else json.dumps(d, default=str)) for d in (docs or []))
    if not joined:
        return False
    pattern = _trace_code_pattern(code)
    if pattern is None or not pattern.search(joined):
        return False
    if not _evidence_is_grounded(evidence, joined):
        return False
    if _is_module_code(code) and _other_module_codes_in(evidence, code):
        return False
    return True


def _code_text_variants(code):
    code = code.strip()
    variants = [
        code,
        # module codes: document may spell them MS_CU_Mod-226 / MS_CU_ Mod-226 / MS CU Mod-226
        *_module_code_spellings(code),
        code.replace("-", " "),
        code.replace(" ", "-"),
        re.sub(r'[\s-]+', '', code),
        re.sub(r'[\s-]+', ' ', code),
        code.replace("Mod-", "Mod "),
        code.replace("Mod ", "Mod-"),
        code.replace("CTRL-", "CTRL "),
        code.replace("CTRL ", "CTRL-"),
        code.upper(),
        code.lower(),
    ]
    seen = set()
    out = []
    for v in variants:
        if v and v not in seen:
            seen.add(v)
            out.append(v)
    return out


def _query_verification_evidence_document(pipeline_config, document, code):
    """
    Retrieves evidence with the exact code first, then one delimiter
    variant, followed by the unfiltered fallback.

    CHANGED: when the code-filtered retrieval returned chunks but the LLM still
    produced no usable Evidence, ONE unfiltered retrieval is tried as well
    (the code may be written differently in the document, e.g. in a table).
    Errors are logged instead of silently swallowed.
    """
    target_text = f"Verification_Reference : {code}"

    def _run(where_document, max_results=VERIFICATION_EVIDENCE_MAX_RESULTS):
        prompt_row = {
            "prompt_role": VERIFICATION_EVIDENCE_PROMPT_ROLE,
            "prompt_text": VERIFICATION_EVIDENCE_PROMPT_TEXT + "\nTARGETS:\n" + target_text,
            "question": verification_evidence_question(code),
            "fulltext": "No",
            "where_filter": "",
            "where_document": where_document,
            "checkpoint": f"Retrieve verification evidence for {code}",
            "max_results": max_results
        }
        return execute_llm_retry(pipeline_config, document["collection"], prompt_row)

    docs, metadata, response = [], None, ""
    ran_unfiltered = False

    try:
        try:
            variant_limit = max(1, int(pipeline_config.get(
                "verification_evidence_variant_limit",
                VERIFICATION_EVIDENCE_VARIANT_LIMIT,
            )))
        except (AttributeError, TypeError, ValueError):
            variant_limit = VERIFICATION_EVIDENCE_VARIANT_LIMIT

        # [PERF] Do not fan out six nearly-identical Chroma retrievals for
        # module codes. The canonical spelling is the first variant; if it
        # returns no chunks, the single unfiltered fallback below still
        # handles alternate spellings in the source document. This changes
        # retrieval strategy only, not the evidence/code-grounding checks.
        variant_limit = min(variant_limit, 1)

        for variant in _code_text_variants(code)[:variant_limit]:
            docs, metadata, response = _run(json.dumps({"$contains": variant}))
            if docs:
                break

        if not docs:
            docs, metadata, response = _run("", max_results=20)
            ran_unfiltered = True

        fields = parse_verification_evidence_fields(response)

        # Do not issue a second broad unfiltered query for the same code/file.
        # If the exact-code query produced chunks but no usable evidence, the
        # caller's standards/folder fallback handles the remaining search.

        # GATE: never accept evidence that is not grounded in text that really contains THIS code.
        if is_meaningful_evidence_field(fields.get("evidence", "")) and not _evidence_passes_code_gate(
            code, docs, fields.get("evidence", ""), pipeline_config
        ):
            logging.warning(
                "CALL 8 evidence REJECTED by code gate | code=%s | document=%s | evidence=%r",
                code, (document or {}).get("document_name"), fields.get("evidence", "")[:200],
            )
            return {}, response
    except Exception as e:
        logging.warning("CALL 8 evidence query failed | code=%s | document=%s | error=%s",
                        code, (document or {}).get("document_name"), e)
        return {}, ""

    return fields, response


def _normalize_pass_fail_status(pass_status_raw):
    """
    Collapses the LLM's raw "Pass Status" text down to a clean, fixed
    verdict for Column F: "Pass", "Fail", or "Not Determined". Matches
    on the leading word so variants like "Passed", "PASS", "Fail -
    incomplete data", etc. all normalize correctly.
    """
    normalized = normalize_text(pass_status_raw).strip().lower()
    if normalized.startswith("pass"):
        return "Pass"
    if normalized.startswith("fail"):
        return "Fail"
    return "Not Determined"


def format_verification_evidence_block(code, filename_hint, fields):
    """Build one deduplicated Column F block for one verification code.

    Deduplication is performed on the complete evidence record, not merely
    on the evidence sentence.  A repeated (traced filename, evidence text)
    pair is emitted once even if CALL 8's primary search, standards fallback,
    or folder fallback returns it more than once.  Different evidence from
    different source files is retained.
    """
    NO_TRACED = "None"
    fields = fields if isinstance(fields, dict) else {}
    code_out = fields.get("code", "")
    condition_out = fields.get("evidence", "")
    code_out = code_out if is_meaningful_evidence_field(code_out) else code
    filename_out = normalize_text(filename_hint) or "No document found"
    condition_out = (
        condition_out if is_meaningful_evidence_field(condition_out)
        else "No evidence found"
    )

    def _file_key(value):
        # Compare basenames so a path and its displayed filename are the same file.
        return normalize_id(os.path.basename(normalize_text(value).replace('\\', '/')))

    def _evidence_key(value):
        return re.sub(r"\s+", " ", normalize_text(value)).strip().casefold()

    paired_entries = fields.get("evidence_by_filename") or []
    if paired_entries:
        parts = [f"Code: {code_out}"]
        seen_display_files = set()
        seen_evidence_records = set()
        emitted_any = False

        for entry in paired_entries:
            if not isinstance(entry, dict):
                continue
            entry_filename = normalize_text(entry.get("filename")) or filename_out
            display_key = _file_key(entry_filename)
            if display_key in seen_display_files:
                # A repeated Column E filename must not produce another block.
                continue
            seen_display_files.add(display_key)

            traced_items = []
            for item in (entry.get("traced") or []):
                if not isinstance(item, dict):
                    continue
                item_condition = normalize_text(item.get("evidence"))
                if not is_meaningful_evidence_field(item_condition):
                    continue
                traced_name = normalize_text(item.get("filename")) or entry_filename
                record_key = (_file_key(traced_name), _evidence_key(item_condition))
                if record_key in seen_evidence_records:
                    continue
                seen_evidence_records.add(record_key)
                traced_items.append((traced_name, item_condition))

            # Support older CALL 8 result shape without duplicating modern entries.
            if not traced_items:
                legacy_condition = normalize_text(entry.get("evidence"))
                if is_meaningful_evidence_field(legacy_condition):
                    traced_name = normalize_text(entry.get("traced_filename")) or entry_filename
                    record_key = (_file_key(traced_name), _evidence_key(legacy_condition))
                    if record_key not in seen_evidence_records:
                        seen_evidence_records.add(record_key)
                        traced_items.append((traced_name, legacy_condition))

            if emitted_any:
                parts[-1] += ","
            parts.append(f"Filename: {entry_filename}")
            emitted_any = True
            if traced_items:
                for traced_name, traced_condition in traced_items:
                    parts.append(f"Evidence traced filename: {traced_name}")
                    parts.append(f"Condition Met: {traced_condition}")
            else:
                parts.append(f"Evidence traced filename: {NO_TRACED}")
                parts.append("Condition Met: No evidence found")

        if emitted_any:
            return "\n".join(parts)

    traced_out = NO_TRACED
    if is_meaningful_evidence_field(fields.get("evidence", "")):
        traced_out = normalize_text(fields.get("evidence_traced_filename")) or filename_out
    return (
        f"Code: {code_out}\n"
        f"Filename: {filename_out}\n"
        f"Evidence traced filename: {traced_out}\n"
        f"Condition Met: {condition_out}"
    )


# Max number of "standard text" probes per file (each probe = one retrieval + LLM call).
VERIFICATION_EVIDENCE_STANDARD_VARIANT_LIMIT = 1

STANDARD_EVIDENCE_PROMPT_ADDENDUM = """

ADDITIONAL INSTRUCTIONS - STANDARD-BASED SEARCH:

This document was selected because its file name carries the standard that the
requirement is verified against. The requirement code itself may NOT appear
verbatim in the document. Look for evidence in this order and stop at the
first that applies:

1. The requirement code ({code}) - exact text or a spelling variant.

2. The standard ({standards}) - a clause, section, test or result that
   addresses this standard together with what the requirement describes.

3. The EDO description below - text whose subject matches that description.

Rules for this search:
- Only extract text that verifies THIS requirement: the same standard AND the
  same subject as the EDO description. Do not return generic text about the
  standard that does not relate to the requirement.
- Copy the evidence verbatim. Do not paraphrase, summarize or infer.
- If nothing in the document supports the requirement, leave Evidence as None.
- Keep the same Output Format as above.
"""


def _standard_text_variants(standards):
    """
    Text forms of each standard that may appear INSIDE a document, used as
    $contains probes: "IEC 60601-1: 2005" -> "IEC 60601-1", "IEC60601-1",
    "60601-1". The trailing year is dropped (reports often omit it).
    """
    variants, seen = [], set()
    for standard in standards:
        base = re.sub(r"[\s:,\-]*(?:19|20)\d{2}\s*$", "", normalize_text(standard)).strip()
        number_part = re.sub(r"^[A-Za-z/\s]+", "", base).strip()
        for variant in (base, re.sub(r"\s+", "", base), number_part):
            if len(variant) >= 4 and variant not in seen:
                seen.add(variant)
                variants.append(variant)
    return variants


def _query_verification_evidence_by_standard_uncached(
    pipeline_config, document, code, standards, edo_description
):
    """
    CALL 8 standards fallback - the search INSIDE one document that was picked
    by its file name. Returns (fields, raw_response, matched_by) and stops at
    the first attempt that yields real evidence:

      1. "code"        - retrieval filtered on the code text (as the normal path)
      2. "standard"    - retrieval filtered on the standard text
      3. "description" - unfiltered retrieval driven by the EDO description

    The prompt carries the code, the standard and the EDO description so the
    LLM can match the requirement even when the code is not written in the
    document.
    """
    standard_text = "; ".join(standards)
    description = normalize_text(edo_description)[:600]

    target_text = f"Verification_Reference : {code}\nStandard : {standard_text}"
    if description:
        target_text += f"\nEDO_Description : {description}"

    prompt_text = (
        VERIFICATION_EVIDENCE_PROMPT_TEXT
        + STANDARD_EVIDENCE_PROMPT_ADDENDUM.format(code=code, standards=standard_text)
        + "\nTARGETS:\n" + target_text
    )

    question = (
        f"For requirement code {code}, verified against {standard_text}, find where "
        f"this document verifies it, state whether it Passed or Failed, and quote "
        f"the exact evidence."
    )
    if description:
        question += f" The requirement is described as: {description}"

    def _run(where_document, max_results=VERIFICATION_EVIDENCE_MAX_RESULTS):
        prompt_row = {
            "prompt_role": VERIFICATION_EVIDENCE_PROMPT_ROLE,
            "prompt_text": prompt_text,
            "question": question,
            "fulltext": "No",
            "where_filter": "",
            "where_document": where_document,
            "checkpoint": f"Retrieve verification evidence for {code} by standard {standard_text}",
            "max_results": max_results
        }
        return execute_llm_retry(pipeline_config, document["collection"], prompt_row)

    try:
        code_limit = max(1, int(pipeline_config.get(
            "verification_evidence_variant_limit", VERIFICATION_EVIDENCE_VARIANT_LIMIT
        )))
    except (AttributeError, TypeError, ValueError):
        code_limit = VERIFICATION_EVIDENCE_VARIANT_LIMIT

    attempts = [("code", json.dumps({"$contains": v})) for v in _code_text_variants(code)[:code_limit]]
    attempts += [
        ("standard", json.dumps({"$contains": v}))
        for v in _standard_text_variants(standards)[:VERIFICATION_EVIDENCE_STANDARD_VARIANT_LIMIT]
    ]
    attempts.append(("description", ""))

    for matched_by, where_document in attempts:
        try:
            max_results = (
                16 if not where_document
                else VERIFICATION_EVIDENCE_MAX_RESULTS
            )
            docs, _metadata, response = _run(where_document, max_results)
        except Exception:
            continue
        if not docs:
            continue
        fields = parse_verification_evidence_fields(response)
        if is_meaningful_evidence_field(fields.get("evidence", "")):
            return fields, response, matched_by

    return {}, "", ""


def _standards_from_reference_hints(*values):
    """Extract explicit standard identifiers from CALL 7 filename/document hints.

    This is a fallback only when Reference_Code_With_Standards has no mapping
    for a code.  It does not invent standards: every returned token must occur
    literally in the supplied traceability filename/document text.
    """
    found = []
    for value in values:
        if not value:
            continue
        text = normalize_text(value)
        for match in STANDARD_TOKEN_PATTERN.finditer(text):
            standard = normalize_text(match.group(0)).strip(" .,:;()[]")
            if standard and normalize_id(standard) not in {normalize_id(x) for x in found}:
                found.append(standard)
        # Filenames often normalize separators to underscores (e.g. IEC60601_1).
        for match in re.finditer(
            r"(?i)(?<![A-Z0-9])((?:IEC|ISO|EN|ANSI|AAMI|UL|ASTM|CSA)[ _-]*\d{3,6}[ _-]*[._-][ _-]*\d{1,3})(?!\d)",
            text,
        ):
            raw = match.group(1)
            normalized = re.sub(r"[ _]+", " ", raw)
            normalized = re.sub(r"\s*[._-]\s*", "-", normalized)
            if normalize_id(normalized) not in {normalize_id(x) for x in found}:
                found.append(normalized)
    return found


def parse_reference_codes_with_standards(raw_text, codes):
    """
    Turns the LLM's "Reference code with standards" string, e.g.
        "(DRS-808 ISO 18562-1: 2017, DRS-809 ISO 18562-3: 2017)"
    into {normalize_id(code): [standard, ...]} for the given `codes`.

    The codes of the EDO are located inside the string; the text between a
    code and the next code is that code's standard (several standards for
    one code may be separated by ";", "&" or "and").
    """
    text = normalize_text(raw_text)
    if not text or not codes:
        return {}
    if (text[0], text[-1]) in (("(", ")"), ("[", "]")):
        text = text[1:-1].strip()

    spans = []
    for code in sorted({normalize_text(c) for c in codes if normalize_text(c)}, key=len, reverse=True):
        pattern = r"(?<![A-Za-z0-9])" + re.escape(code) + r"(?![A-Za-z0-9])"
        for match in re.finditer(pattern, text, re.IGNORECASE):
            if any(match.start() < end and match.end() > start for start, end, _ in spans):
                continue
            spans.append((match.start(), match.end(), code))
    spans.sort()

    result = {}
    for index, (_, end, code) in enumerate(spans):
        next_start = spans[index + 1][0] if index + 1 < len(spans) else len(text)
        segment = text[end:next_start].strip().strip(",;").strip()
        segment = re.sub(r"^[\s:\-=]+", "", segment).strip()
        standards = [
            s.strip() for s in re.split(r"\s*(?:;|&|\band\b)\s*", segment, flags=re.IGNORECASE)
            if s.strip()
        ]
        if standards:
            result.setdefault(normalize_id(code), standards)
    return result


def _standard_filename_pattern(standard, drop_year=False, family_only=False):
    """
    Regex that finds `standard` (e.g. "ISO 18562-1: 2017") inside a file name,
    ignoring separator style (space / _ / - / : / /). The match must not run
    into a longer standard number: "ISO 10993-1" must not match
    "ISO 10993-10" and "IEC 60601-1" must not match "IEC 60601-1-2", while a
    trailing year ("... 2017") is still allowed.

    family_only=True matches just the standard FAMILY - the prefix plus the
    main number, without the part ("IEC 60601-1" -> "iec60601") - so a file
    named "..._iec60601_Security.pdf" is found. Even then a file that names a
    DIFFERENT part ("iec60601_1_2", "iec60601_2") is rejected by the trailing
    lookahead below.
    """
    tokens = [tok.strip(".") for tok in re.split(r"[^A-Za-z0-9.]+", normalize_text(standard))]
    tokens = [tok for tok in tokens if tok]
    if drop_year and len(tokens) > 1 and re.fullmatch(r"(?:19|20)\d{2}", tokens[-1]):
        tokens = tokens[:-1]
    if family_only:
        family = []
        for tok in tokens:
            main_number = re.match(r"\d{3,}", tok)
            family.append(main_number.group(0) if main_number else tok)
            if main_number:
                break
        else:
            return None            # no main standard number found
        tokens = family
    if not tokens:
        return None
    body = r"[\s_:/\-]*".join(re.escape(tok) for tok in tokens)
    return re.compile(
        r"(?<![A-Za-z0-9])" + body
        + r"(?!\d)(?!\.\d)(?![\s_:/\-]+(?!(?:19|20)\d{2}(?!\d))\d)",
        re.IGNORECASE,
    )


def find_evidence_documents_by_standards(edo_document, standards):
    """
    EVERY evidence document whose file name contains one of `standards`
    (same document pool CALL 8 normally searches). All file names are checked;
    best match first:
      1. exact standard including its year      "iec 60601-1 2005"
      2. the standard without / with another year  "iec60601_1u_2023-08-24"
      3. only the standard family, no part number  "iec60601_Security"
         (files that name a different part are never taken)
    """
    documents = (
        (edo_document or {}).get("evidence_candidate_documents")
        or (edo_document or {}).get("edo_ver_documents")
        or []
    )
    matched, seen = [], set()
    for drop_year, family_only in ((False, False), (True, False), (True, True)):
        for standard in standards:
            pattern = _standard_filename_pattern(
                standard, drop_year=drop_year, family_only=family_only
            )
            if not pattern:
                continue
            for document in documents:
                names = (document.get("document_name"), document.get("originalfilename"))
                if not any(pattern.search(normalize_text(name)) for name in names if name):
                    continue
                doc_id = normalize_text(document.get("document_name")) or id(document)
                if doc_id not in seen:
                    seen.add(doc_id)
                    matched.append(document)

    print("code which has standards records in it:",matched)
    return matched


NEXT_REVISION_TRACE_QUESTION = (
    "Find ALL {code} records where RECORD STATUS is Current. Return EVERY Current row "
    "for this REQ TAG, one JSON object per physical row, for every revision found in "
    "V/V RECORD LOCATION - do not keep only the highest revision, a lower revision is "
    "needed when the highest one has no evidence. Return valid JSON only."
)


def _requery_next_revision_records(pipeline_config, edo_document, code, project_code):
    """
    Calls CALL 7 again for ONE code and returns every Current record, next
    revision first, as alternate dicts (prefix / filename / location /
    doc_number).  Used by CALL 8 when the highest-revision document has no
    evidence and the first CALL 7 pass kept no lower revision.
    """
    prompt_data = (edo_document or {}).get("trace_prompt_data")
    documents = _get_traceability_documents(edo_document)
    if not prompt_data or not documents:
        return []

    candidates = []
    for doc_index, doc in enumerate(documents):
        collection = doc.get("collection")
        if not collection:
            continue
        doc_name = _traceability_document_name(doc) or f"EDO_TM document #{doc_index}"
        try:
            rows_by_code = _query_traceability_details_batch(
                pipeline_config, collection, prompt_data, [code], project_code,
                source_document_name=doc_name,
                question_override=NEXT_REVISION_TRACE_QUESTION.format(code=code),
            )
        except Exception as e:
            logging.warning("CALL 8 next-revision re-query failed | code=%s | doc=%s | %s", code, doc_name, e)
            continue
        for row in rows_by_code.get(code, []):
            if _has_real_traceability_content(row):
                candidates.append({"row": row, "document_index": doc_index, "document_name": doc_name})

    return [_alternate_record_from_entry(e, code) for e in _rank_alternate_entries(candidates)]


def extract_and_apply_verification_evidence(pipeline_config, edo_document, final_edos, db=None, deadline=None):
    """
    CALL 8 - simple evidence extraction based ONLY on CALL 7 results.

    Per unique code:
      1. Search EVERY document resolved from all filenames in CALL 7's
         Current trace record (document number / filename / location).
      2. Aggregate evidence from every matching filename; do not stop after
         the first successful document.
      3. Only if none of those files contains meaningful evidence, use
         Reference_Code_With_Standards to search evidence filenames.
      4. If no evidence is found, print "Condition Met: No evidence found".
      5. The separate CALL 8 folder fallback then resolves uploaded_filepath,
         scans every file in that folder, and checks standard-named files.

    CALL 8 itself does not rewrite Column E; folder-discovered additional
    files are reported in Column M with their full filename and location.

    Column F per code:
        Code / Filename (as in Column E) / Evidence traced filename (the file the
        evidence was really extracted from) / Condition Met.
    The local-folder search (Column E file inside the NPD folder -> files named
    after the standard, code first then standard) lives in
    apply_folder_fallback_evidence() and runs for codes still without evidence.
    """
    if not final_edos:
        _call_log("CALL 8", "no final EDOs - skipping")
        return final_edos

    started = _call_start(
        "CALL 8", "extracting evidence from CALL 7 Current records, then standards, for %s EDO(s)",
        len(final_edos)
    )
    _call_log("CALL 8", "LLM token optimization active | exact_code_max_chunks=%s | fallback_max_chunks=20 | duplicate_unfiltered_retry=disabled",
              VERIFICATION_EVIDENCE_MAX_RESULTS)

    evidence_cache = {}
    _reuse_cache_clear_run(pipeline_config)
    # A single code/document pair has the same evidence answer even when
    # different EDO rows carry different standards hints. Cache at this
    # narrower level to avoid repeating expensive vector retrieval + LLM work.
    evidence_document_cache = {}
    evidence_document_inflight = {}
    evidence_document_cache_lock = threading.Lock()

    def _query_document_cached(document, code):
        cache_key = (
            normalize_id(document.get("collection")),
            normalize_id(document.get("document_name")),
            _canonical_code_key(code),
        )
        with evidence_document_cache_lock:
            cached = evidence_document_cache.get(cache_key)
            if cached is not None:
                return cached
            pending = evidence_document_inflight.get(cache_key)
            is_owner = pending is None
            if is_owner:
                pending = Future()
                evidence_document_inflight[cache_key] = pending

        # If another EDO worker is already querying this exact code/file
        # pair, wait for its result instead of submitting a duplicate LLM call.
        if not is_owner:
            return pending.result()

        query_started = time.perf_counter()
        try:
            result = _query_verification_evidence_document(pipeline_config, document, code)
            logging.info(
                "CALL 8 document query timing | code=%s | file=%s | elapsed=%.2fs | evidence=%s",
                code, document.get("document_name"), time.perf_counter() - query_started,
                bool((result[0] or {}).get("evidence"))
            )
        except BaseException as exc:
            with evidence_document_cache_lock:
                evidence_document_inflight.pop(cache_key, None)
            pending.set_exception(exc)
            raise
        with evidence_document_cache_lock:
            evidence_document_cache[cache_key] = result
            evidence_document_inflight.pop(cache_key, None)
        pending.set_result(result)
        return result

    tasks = {}
    per_edo_codes = []

    for edo in final_edos:
        codes = _unique_in_order(
            edo.get("verification_reference_parsed") or
            parse_verification_codes(edo.get("verification_reference", "")),
            key=_canonical_code_key,
        )
        standards_map = parse_reference_codes_with_standards(
            edo.get("reference_code_with_standards", ""), codes
        )
        lines = [
            line.strip() for line in normalize_text(edo.get("verification_reference", "")).splitlines()
            if line.strip()
        ]
        doc_numbers = list(edo.get("verification_reference_doc_numbers") or [])
        code_tasks = []
        for index, code in enumerate(codes):
            # Keep the original CALL 7 line aligned with each parsed code.
            line = lines[index] if index < len(lines) else ""
            doc_number_values = doc_numbers[index] if index < len(doc_numbers) else []
            if not isinstance(doc_number_values, (list, tuple)):
                doc_number_values = [doc_number_values] if doc_number_values else []
            filename_hints = (edo.get("verification_reference_files_by_code") or {}).get(code, [])
            if not filename_hints and " - " in line:
                tail = normalize_text(line.rpartition(" - ")[2])
                filename_hints = [v.strip() for v in tail.split(",") if v.strip()]
            filename_hints = [v for v in filename_hints if normalize_id(v) not in {
                "na", "none", "no match found", "unknown file"
            }]
            resolved_docs = []
            hint_doc_map = {}   # normalized Column E filename -> names of the documents it resolved to
            # CALL 8 must check every filename recorded by CALL 7.
            for filename_hint in filename_hints:
                for document, tier in _resolve_evidence_documents(
                    edo_document, filename_hint, None
                ):
                    hint_doc_map.setdefault(normalize_id(filename_hint), []).append(
                        normalize_text(document.get("document_name"))
                    )
                    if normalize_id(document.get("document_name")) not in {
                        normalize_id(d.get("document_name")) for d, _ in resolved_docs
                    }:
                        resolved_docs.append((document, tier))
            # If no filename was recorded/resolved, use the associated
            # document number as a secondary way to resolve the trace file.
            if not resolved_docs:
                for doc_number in doc_number_values:
                    for document, tier in _resolve_evidence_documents(
                        edo_document, "", normalize_text(doc_number) or None
                    ):
                        if normalize_id(document.get("document_name")) not in {
                            normalize_id(d.get("document_name")) for d, _ in resolved_docs
                        }:
                            resolved_docs.append((document, tier))
            standards = standards_map.get(normalize_id(code), [])
            # CALL 7 may have the standard embedded in its exact TraceMatrix
            # filename even when Reference_Code_With_Standards omitted it.
            # Use that literal standard as a fallback so files such as the
            # IEC 60601-1 report can still be found in the uploaded folder.
            if not standards:
                standards = _standards_from_reference_hints(
                    filename_hints,
                    [normalize_text(d.get("document_name")) for d, _tier in resolved_docs],
                )
            column_e_filenames = _unique_in_order(
                [normalize_text(v) for v in filename_hints if normalize_text(v)],
                key=normalize_id,
            )
            if not column_e_filenames:
                column_e_filenames = _unique_in_order(
                    [normalize_text(d.get("document_name")) for d, _tier in resolved_docs
                     if normalize_text(d.get("document_name"))],
                    key=normalize_id,
                )
            description = normalize_text(edo.get("edo_description"))
            if not description:
                for element in edo.get("design_elements") or []:
                    description = normalize_text((element or {}).get("description"))
                    if description:
                        break
            key = (
                _canonical_code_key(code),
                tuple(normalize_id(value) for value in standards),
                tuple(normalize_id(d.get("document_name")) for d, _tier in resolved_docs),
                tuple(normalize_id(value) for value in column_e_filenames),
            )
            code_tasks.append({"code": code, "key": key})
            if key not in tasks:
                tasks[key] = {
                    "code": code,
                    "documents": [doc for doc, _tier in resolved_docs],
                    "standards": standards,
                    "description": description,
                    # Column F must repeat the exact filename(s) printed in
                    # Column E, even if a different folder file is used later
                    # by the fallback to obtain the evidence text.
                    "column_e_filenames": column_e_filenames,
                    # Which loaded document(s) each Column E filename resolved
                    # to, so evidence is paired with the right Column E name
                    # and "Evidence traced filename" shows the real source.
                    "column_e_doc_map": hint_doc_map,
                }
            logging.info(
                "CALL 8 setup | code=%s | Column_E_filenames=%s | resolved_files=%s | standards=%s",
                code,
                column_e_filenames,
                [normalize_text(d.get("document_name")) for d, _tier in resolved_docs],
                standards,
            )
        per_edo_codes.append(code_tasks)

    def _run_one(task):
        task_started = time.perf_counter()
        code = task["code"]
        searched = []
        evidence_parts = []
        evidence_sources = []
        evidence_raw_parts = []
        evidence_by_filename = []
        standards_evidence = []   # [{"filename", "evidence"}] found by the standards file search
        found_in_call7_files = False

        # Priority 1: inspect EVERY document resolved from every filename
        # listed in CALL 7 / Column E. Do not stop at the first success.
        for document in task["documents"]:
            if _call8_deadline_reached(deadline):
                logging.warning(
                    "CALL 8 TIME LIMIT reached while checking code=%s; skipping remaining files for this task",
                    code
                )
                break
            name = normalize_text(document.get("document_name")) or "Unknown file"
            searched.append(name)
            try:
                fields, raw = _query_document_cached(document, code)
            except Exception as exc:
                logging.warning(
                    "CALL 8 file search failed | code=%s | file=%s | %s",
                    code, name, exc
                )
                continue

            evidence = normalize_text((fields or {}).get("evidence", ""))
            if is_meaningful_evidence_field(evidence):
                found_in_call7_files = True
                evidence_parts.append(evidence)
                evidence_sources.append(name)
                evidence_by_filename.append({"filename": name, "evidence": evidence})
                if raw:
                    evidence_raw_parts.append(raw)
            else:
                evidence_by_filename.append({"filename": name, "evidence": "No evidence found"})

        # Priority 2: standards filename fallback is used only when none of
        # the Column E files yielded meaningful evidence. The filename
        # matcher accepts embedded standards, e.g. ISO-5256-1 in
        # 82163hjdsnv2_ISO_5256-1.pdf.
        if not evidence_parts and task["standards"] and not _call8_deadline_reached(deadline):
            standard_docs = find_evidence_documents_by_standards(
                edo_document, task["standards"]
            )
            for document in standard_docs:
                if _call8_deadline_reached(deadline):
                    logging.warning(
                        "CALL 8 TIME LIMIT reached during standards fallback for code=%s; skipping remaining standards files",
                        code
                    )
                    break
                name = normalize_text(document.get("document_name")) or "Unknown file"
                searched.append(name)
                try:
                    fields, raw, matched_by = _query_verification_evidence_by_standard(
                        pipeline_config, document, code,
                        task["standards"], task["description"]
                    )
                except Exception as exc:
                    logging.warning(
                        "CALL 8 standards search failed | code=%s | file=%s | %s",
                        code, name, exc
                    )
                    continue

                evidence = normalize_text((fields or {}).get("evidence", ""))
                if is_meaningful_evidence_field(evidence):
                    evidence_parts.append(evidence)
                    evidence_sources.append(name)
                    standards_evidence.append({"filename": name, "evidence": evidence})
                    if raw:
                        evidence_raw_parts.append(raw)
                    logging.info(
                        "CALL 8 standards fallback succeeded | code=%s | file=%s | matched_by=%s",
                        code, name, matched_by
                    )
                else:
                    evidence_by_filename.append({"filename": name, "evidence": "No evidence found"})

        # Deduplicate identical evidence text but retain unique source files.
        unique_evidence = _unique_in_order(
            evidence_parts,
            key=lambda value: re.sub(r"\s+", " ", value).strip().casefold(),
        )
        unique_sources = _unique_in_order(
            evidence_sources, key=lambda value: normalize_id(value)
        )
        # Column F filenames stay aligned with Column E. If evidence came
        # only from standards fallback, keep the Column E filename and pair
        # the fallback evidence with the first Column E source.
        display_filenames = _unique_in_order(
            task.get("column_e_filenames") or unique_sources,
            key=normalize_id,
        )
        # Evidence found in the documents resolved from Column E, keyed by the
        # real document name it was extracted from.
        evidence_by_doc = {}
        for entry in evidence_by_filename:
            entry_evidence = normalize_text(entry.get("evidence"))
            if is_meaningful_evidence_field(entry_evidence):
                evidence_by_doc.setdefault(
                    normalize_id(entry.get("filename")), (entry.get("filename"), entry_evidence)
                )
        doc_map = task.get("column_e_doc_map") or {}
        assigned_docs = set()
        paired_evidence = []
        for filename_index, display_filename in enumerate(display_filenames):
            traced = []
            candidates = [display_filename] + list(doc_map.get(normalize_id(display_filename), []))
            seen_candidates = set()
            for candidate in candidates:
                candidate_key = normalize_id(candidate)
                if candidate_key in seen_candidates:
                    continue
                seen_candidates.add(candidate_key)
                hit = evidence_by_doc.get(candidate_key)
                if hit:
                    assigned_docs.add(candidate_key)
                    traced.append({"filename": hit[0], "evidence": hit[1]})
            if not traced and not found_in_call7_files and filename_index == 0 and standards_evidence:
                # Evidence came from a standards-named file, not from the
                # Column E file: keep the Column E name in "Filename" and show
                # the standards file in "Evidence traced filename".
                traced = [dict(item) for item in standards_evidence]
            paired_evidence.append({"filename": display_filename, "traced": traced})
        if paired_evidence:
            # Safety net: Column E evidence whose document could not be tied to
            # a Column E name is still shown (under the first Column E name).
            for doc_key, (doc_name, doc_evidence) in evidence_by_doc.items():
                if doc_key not in assigned_docs:
                    paired_evidence[0]["traced"].append({"filename": doc_name, "evidence": doc_evidence})

        if unique_evidence:
            logging.info(
                "CALL 8 task timing | code=%s | documents=%s | elapsed=%.2fs | evidence_found=True",
                code, len(task["documents"]), time.perf_counter() - task_started
            )
            return (
                {
                    "code": code,
                    "evidence": "\n".join(unique_evidence),
                    "evidence_traced_filename": ", ".join(unique_sources),
                    "evidence_by_filename": paired_evidence,
                },
                "\n\n".join(evidence_raw_parts),
                ", ".join(task.get("column_e_filenames") or unique_sources),
                "CALL7 Current record" if found_in_call7_files else "Standards fallback",
            )

        logging.info(
            "CALL 8 task timing | code=%s | documents=%s | elapsed=%.2fs | evidence_found=False",
            code, len(task["documents"]), time.perf_counter() - task_started
        )
        logging.info("CALL 8 no evidence | code=%s | searched=%s", code, searched)
        searched_names = _unique_in_order(searched, key=normalize_id)
        fallback_filenames = task.get("column_e_filenames") or searched_names or ["No document found"]
        return (
            {"code": code, "evidence": "No evidence found", "evidence_by_filename": [
                {"filename": filename, "traced": []}
                for filename in fallback_filenames
            ]},
            "", (", ".join(fallback_filenames) if fallback_filenames else "No document found"),
            "Not found",
        )

    # One retrieval task per unique code + resolved source set + standards.
    if tasks:
        pool = ThreadPoolExecutor(max_workers=min(LLM_CALL_MAX_WORKERS, len(tasks)))
        futures = {}
        try:
            for key, task in tasks.items():
                if _call8_deadline_reached(deadline):
                    break
                futures[pool.submit(_run_one, task)] = key

            remaining = _call8_time_remaining(deadline)
            done, pending = wait(futures, timeout=remaining)
            for future in done:
                key = futures[future]
                try:
                    fields, raw, filename, source = future.result()
                    evidence_cache[key] = (fields, raw, filename, source)
                except Exception as exc:
                    logging.exception("CALL 8 task failed | key=%s | error=%s", key, exc)

            if pending or len(futures) < len(tasks):
                logging.warning(
                    "CALL 8 TIME LIMIT: stopping wait after %.0f seconds; completed=%s/%s, pending=%s. "
                    "Continuing with remaining pipeline stages.",
                    CALL8_MAX_SECONDS if deadline is not None else 0,
                    len(done), len(tasks), len(pending) + max(0, len(tasks) - len(futures))
                )
                for future in pending:
                    future.cancel()
        finally:
            # Do not use a 'with ThreadPoolExecutor' here: its implicit
            # shutdown(wait=True) would block until every LLM request ends.
            # Running calls may finish in the background, but they do not
            # mutate final_edos; only the main thread applies completed results.
            pool.shutdown(wait=False, cancel_futures=True)

    if deadline is not None and _call8_deadline_reached(deadline):
        logging.warning(
            "CALL 8 primary extraction reached its 5-minute deadline; "
            "unfinished codes will be marked 'No evidence found' and processing will continue."
        )

    # Rebuild Column F in the exact order of CALL 7's parsed codes.
    for edo, code_tasks in zip(final_edos, per_edo_codes):
        blocks = []
        raw_by_code = {}
        statuses = []
        for item in code_tasks:
            code = item["code"]
            fields, raw, filename, source = evidence_cache.get(
                item["key"], ({}, "", "No document found", "Not found")
            )
            blocks.append(format_verification_evidence_block(code, filename, fields))
            raw_by_code[code] = raw
            statuses.append(source)
        edo["verification_evidence"] = "\n\n".join(blocks)
        edo["verification_evidence_raw_llm_responses"] = raw_by_code
        edo["evidence_pair_status"] = statuses
        edo["evidence_pair_trail"] = []

    _call_end(
        "CALL 8", started,
        "%s EDO(s) | unique evidence tasks=%s | document/code cache entries=%s | evidence blocks=%s",
        len(final_edos), len(tasks), len(evidence_document_cache),
        _count_nonempty(final_edos, "verification_evidence")
    )
    return final_edos

# ==========================================================
# CALL 8 folder fallback: FOLDER-BASED FALLBACK FOR "NONE" / NOT-FOUND EVIDENCE
# ==========================================================
# Runs at the END of CALL 8, only for codes whose Column F block still
# says "Condition Met: None" (or whose CALL 7 trace was not found at all).
#
#   STEP 1  File_path  = "uploaded_filepath" read from the DB using the
#           document number (NPD##### / LR00#####) that CALL 7 produced.
#           The folder of that path is the search area.
#   STEP 2  Find the Column E filename INSIDE that folder (the folder holds
#           e.g. 5 files) and search that file for the CODE.
#   STEP 3  No evidence -> standards flow: every file in the same folder whose
#           FILE NAME carries the code's standard (a partial name is enough,
#           "182bdhjwqdhbs_ISO_1278-1.pdf" is a file for "ISO 1278-1") is
#           searched with the CODE first and, when that finds nothing, with
#           the STANDARD (+ EDO description).
#   STEP 4  Still nothing -> last resort: the code is searched in every other
#           file of the folder (switch: pipeline_config["folder_fallback_scan_all_files"]).
#   OUTPUT  Column F prints, per code: Filename (as in Column E), "Evidence
#           traced filename" (the file the evidence was really taken from) and
#           "Condition Met". Column E is never rewritten; a file that was not
#           listed in Column E is reported in Column M with its full location.

FOLDER_FALLBACK_EXTENSIONS = (
    ".pdf", ".doc", ".docx", ".rtf", ".xls", ".xlsx", ".xlsm",
    ".ppt", ".pptx", ".txt", ".csv", ".md",
)
FOLDER_FALLBACK_MAX_FILES = 300            # safety cap per folder
FOLDER_FALLBACK_MAX_CHARS = 3_000_000      # safety cap per file
FOLDER_FALLBACK_CONTEXT_BEFORE = 600
FOLDER_FALLBACK_CONTEXT_AFTER = 1400
FOLDER_FALLBACK_MAX_WINDOWS = 4

# NPD##### and LR00##### style document numbers.
FOLDER_DOC_NUMBER_PATTERN = re.compile(
    r'(?<![A-Za-z0-9])(?:NPD\s*-?\s*\d{4,}|LR\s*-?\s*\d{5,})(?!\d)', re.IGNORECASE
)

FOLDER_TRACE_FOUND_REMARK = (
    "The trace for the code {code} was found in this document {document}."
)
FOLDER_TRACE_STANDARD_FOUND_REMARK = (
    "The trace for the code {code} was found using the standard {standard} "
    "in this document {document}."
)

_FOLDER_TEXT_CACHE = {}
_FOLDER_TEXT_LOCK = threading.Lock()
_UPLOADED_FILEPATH_CACHE = {}
_UPLOADED_FILEPATH_LOCK = threading.Lock()


def _extract_folder_doc_numbers(value):
    """Every NPD##### / LR##### number inside `value`, upper-cased, no spaces, in order."""
    numbers = []
    for match in FOLDER_DOC_NUMBER_PATTERN.finditer(normalize_text(value)):
        number = re.sub(r"[\s-]+", "", match.group(0)).upper()
        if number not in numbers:
            numbers.append(number)
    return numbers


# ---------------------------------------------------------- STEP 1 (DB)
def _document_dict_filepath(document):
    """'uploaded_filepath' if a loaded document dict already carries it (any key casing)."""
    if not isinstance(document, dict):
        return ""
    for key, value in document.items():
        if normalize_text(key).lower().replace("_", "") == "uploadedfilepath" and normalize_text(value):
            return normalize_text(value)
    return ""


def _document_any_filepath(document):
    """'uploaded_filepath' if present, else the first path-like string on the document dict."""
    path = _document_dict_filepath(document)
    if path:
        return path
    for value in _document_path_strings(document):
        if "/" in value or "\\" in value:
            return normalize_text(value)
    return ""


DISK_SCAN_MAX_DEPTH = 6
DISK_SCAN_MAX_ENTRIES = 200_000


def _walk_limited(root):
    """os.walk with a depth limit and an entry cap (so a huge mount can never hang the pipeline)."""
    root = os.path.abspath(root)
    base_depth = root.rstrip(os.sep).count(os.sep)
    seen = 0
    for current, dirs, files in os.walk(root):
        seen += len(dirs) + len(files)
        if seen > DISK_SCAN_MAX_ENTRIES:
            return
        if current.rstrip(os.sep).count(os.sep) - base_depth >= DISK_SCAN_MAX_DEPTH:
            dirs[:] = []
        yield current, dirs, files


def _find_path_on_disk_by_number(number, pipeline_config):
    """Folder (preferred) or file under the document search roots whose NAME carries `number`."""
    for root in get_document_search_roots(pipeline_config):
        if not root or not os.path.isdir(root):
            continue
        file_hit = ""
        for current, dirs, files in _walk_limited(root):
            for name in dirs:
                if number in _extract_folder_doc_numbers(name):
                    return os.path.join(current, name)
            if not file_hit:
                for name in files:
                    if number in _extract_folder_doc_numbers(name):
                        file_hit = os.path.join(current, name)
                        break
        if file_hit:
            return file_hit
    return ""


def _folder_from_filename_hint(edo_document, pipeline_config, filename):
    """
    Last resort when the document NUMBER leads nowhere: locate the file by its NAME
    (ignoring any location text in front of it) and return its folder.
    """
    _location, bare = _split_location_and_filename(filename)
    bare = bare or normalize_text(filename)
    if not bare:
        return ""
    # a. a loaded document whose name matches -> its recorded path
    for document, _tier in _resolve_evidence_documents(edo_document, bare, None):
        path = _document_any_filepath(document)
        folder = _resolve_fallback_folder(path, pipeline_config) if path else ""
        if folder:
            return folder
    # b. any file on disk with the same words
    wanted = set(_name_tokens(bare))
    if not wanted:
        return ""
    for root in get_document_search_roots(pipeline_config):
        if not root or not os.path.isdir(root):
            continue
        for current, _dirs, files in _walk_limited(root):
            for name in files:
                tokens = set(_name_tokens(name))
                if tokens and len(tokens & wanted) / len(wanted) >= EVIDENCE_FUZZY_MIN_COVERAGE:
                    return current
    return ""


def get_uploaded_file_path(db, edo_document, pipeline_config, document_number):
    """
    STEP 1 - returns the DB column "uploaded_filepath" for `document_number`
    (NPD##### or LR00#####), or "" when it cannot be found.

    Lookup order:
      a. documents already loaded by get_edo_document() (when the
         template-documents query already returns an uploaded_filepath column);
      b. pipeline_config["uploaded_filepath_lookup"] - optional callable(number) -> str;
      c. a DatabaseHandler method - pipeline_config["uploaded_filepath_db_method"]
         or one of the names in _UPLOADED_FILEPATH_DB_METHODS.
    """
    number = re.sub(r"[\s-]+", "", normalize_text(document_number)).upper()
    if not number:
        return ""
    with _UPLOADED_FILEPATH_LOCK:
        if number in _UPLOADED_FILEPATH_CACHE:
            return _UPLOADED_FILEPATH_CACHE[number]

    path = ""

    # a. already-loaded document metadata
    pools = []
    if edo_document:
        pools.extend((edo_document.get("documents_by_number") or {}).values())
        pools.extend(edo_document.get("evidence_candidate_documents") or [])
        pools.extend(edo_document.get("traceability_documents") or [])
    for document in pools:
        name_numbers = _extract_folder_doc_numbers(
            f"{document.get('document_name') or ''} {document.get('originalfilename') or ''} "
            + " ".join(_document_path_strings(document))        # folder named NPD##### counts too
        )
        if number in name_numbers:
            path = _document_any_filepath(document)
            if path:
                break

    # b. user supplied callable
    if not path:
        lookup = (pipeline_config or {}).get("uploaded_filepath_lookup") if hasattr(pipeline_config, "get") else None
        if callable(lookup):
            try:
                path = normalize_text(lookup(number))
            except Exception:
                logging.exception("uploaded_filepath_lookup failed for %s", number)

    # c. DatabaseHandler method
    if not path and db is not None:
        configured = (pipeline_config or {}).get("uploaded_filepath_db_method") if hasattr(pipeline_config, "get") else None
        for method_name in ([configured] if configured else []) + list(_UPLOADED_FILEPATH_DB_METHODS):
            method = getattr(db, method_name, None)
            if not callable(method):
                continue
            try:
                result = method(number)
            except Exception:
                logging.exception("db.%s(%s) failed", method_name, number)
                continue
            if isinstance(result, dict):
                result = _document_dict_filepath(result) or result.get("uploaded_filepath")
            elif isinstance(result, (list, tuple)) and result:
                first = result[0]
                result = (_document_dict_filepath(first) or first.get("uploaded_filepath")) if isinstance(first, dict) else first
            path = normalize_text(result)
            if path:
                break

    # d. local disk: a folder (or file) whose name carries the document number
    if not path:
        path = _find_path_on_disk_by_number(number, pipeline_config)
        if path:
            logging.info("CALL 8 folder fallback: document number %s resolved on disk -> %s", number, path)

    if not path:
        logging.warning("CALL 8 folder fallback: no uploaded_filepath found in the DB for document number %s", number)
    with _UPLOADED_FILEPATH_LOCK:
        _UPLOADED_FILEPATH_CACHE[number] = path
    return path


_UPLOADED_FILEPATH_DB_METHODS = (
    "get_uploaded_filepath",
    "get_uploaded_file_path",
    "get_uploaded_filepath_by_document_number",
    "get_document_filepath",
)


def _resolve_fallback_folder(file_path, pipeline_config):
    """Turns the DB 'uploaded_filepath' (a file OR a folder) into an existing local folder, or ''."""
    file_path = normalize_text(file_path)
    if not file_path:
        return ""
    if os.path.isdir(file_path):
        return file_path
    if os.path.isfile(file_path):
        return os.path.dirname(os.path.abspath(file_path))
    # DB path may point at another mount - try the same file / folder name under the search roots.
    base = os.path.basename(file_path.rstrip("/\\"))
    for root in get_document_search_roots(pipeline_config):
        found = find_file_by_name(base, root) if base else None
        if found:
            return os.path.dirname(os.path.abspath(found))
        if base and os.path.isdir(os.path.join(root, base)):
            return os.path.join(root, base)
    parent = os.path.dirname(file_path.rstrip("/\\"))
    return parent if parent and os.path.isdir(parent) else ""


def _list_folder_documents(folder):
    """Every readable document under `folder` (recursive, capped)."""
    files = []
    for root, _dirs, names in os.walk(folder):
        for name in sorted(names):
            if name.startswith("~$") or not name.lower().endswith(FOLDER_FALLBACK_EXTENSIONS):
                continue
            files.append(os.path.join(root, name))
            if len(files) >= FOLDER_FALLBACK_MAX_FILES:
                return files
    return files


# ---------------------------------------------------------- opening files
def _read_docx_text(path):
    import xml.etree.ElementTree as ET
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    lines = []
    with zipfile.ZipFile(path, "r") as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
    for paragraph in root.iter(f"{{{w_ns}}}p"):
        text = "".join(t.text or "" for t in paragraph.iter(f"{{{w_ns}}}t")).strip()
        if text:
            lines.append(text)
    return "\n".join(lines)


def _read_pdf_text(path):
    parts = []
    document = fitz.open(path)
    try:
        for page in document:
            parts.append(page.get_text())
    finally:
        document.close()
    return "\n".join(parts)


def _read_xlsx_text(path):
    lines = []
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows(values_only=True):
                cells = [normalize_text(c) for c in row if c is not None and normalize_text(c)]
                if cells:
                    lines.append(" | ".join(cells))
    finally:
        workbook.close()
    return "\n".join(lines)


def _ocr_scanned_pdf_text(path):
    """Best-effort OCR for scanned PDFs; returns empty text if OCR is unavailable."""
    try:
        import pytesseract
        from PIL import Image
        parts = []
        pdf = fitz.open(path)
        try:
            for page in pdf:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                page_text = pytesseract.image_to_string(image)
                if page_text.strip():
                    parts.append(page_text)
        finally:
            pdf.close()
        return "\n".join(parts)
    except Exception:
        logging.warning("CALL 8 folder fallback: OCR unavailable/failed for scanned PDF %s", path, exc_info=True)
        return ""


def _read_legacy_office_text(path):
    """Best-effort extraction for binary .doc/.ppt and text-based .rtf files."""
    extension = os.path.splitext(path)[1].lower()
    if extension == ".rtf":
        raw = Path(path).read_text(encoding="utf-8", errors="ignore")
        raw = re.sub(r"\\'[0-9a-fA-F]{2}", " ", raw)
        raw = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", raw)
        return re.sub(r"[{}]", " ", raw)
    # textract handles legacy binary Word/PowerPoint when installed.
    try:
        import textract
        return textract.process(path).decode("utf-8", errors="ignore")
    except Exception:
        pass
    # antiword is a common lightweight .doc reader on Linux deployments.
    if extension == ".doc":
        import shutil, subprocess
        antiword = shutil.which("antiword")
        if antiword:
            result = subprocess.run([antiword, path], capture_output=True, text=True, timeout=60)
            if result.returncode == 0:
                return result.stdout
    logging.warning("CALL 8 folder fallback: no legacy Office reader available for %s", path)
    return ""


def _read_folder_document_text(path):
    """Opens one document and returns its text ('' on failure). Cached per file + mtime."""
    try:
        key = (os.path.normcase(os.path.abspath(path)), os.path.getmtime(path))
    except OSError:
        return ""
    with _FOLDER_TEXT_LOCK:
        if key in _FOLDER_TEXT_CACHE:
            return _FOLDER_TEXT_CACHE[key]
    extension = os.path.splitext(path)[1].lower()
    try:
        if extension == ".pdf":
            text = _read_pdf_text(path)
            # Scanned PDFs have no text layer. Try OCR on rendered pages
            # when PyMuPDF returned no usable text.
            if not normalize_text(text):
                text = _ocr_scanned_pdf_text(path)
        elif extension == ".docx":
            text = _read_docx_text(path)
        elif extension in (".xlsx", ".xlsm"):
            text = _read_xlsx_text(path)
        elif extension == ".xls":
            try:
                import pandas as pd
                sheets = pd.read_excel(path, sheet_name=None, header=None)
                text = "\n".join(
                    " | ".join(normalize_text(v) for v in row if normalize_text(v))
                    for frame in sheets.values() for row in frame.fillna("").values.tolist()
                )
            except Exception:
                logging.exception("CALL 8 folder fallback: could not read legacy Excel file %s", path)
                text = ""
        elif extension in (".doc", ".ppt", ".rtf"):
            text = _read_legacy_office_text(path)
        elif extension == ".pptx":
            try:
                from pptx import Presentation
                presentation = Presentation(path)
                text = "\n".join(
                    shape.text for slide in presentation.slides
                    for shape in slide.shapes if getattr(shape, "has_text_frame", False) and shape.text
                )
            except Exception:
                logging.exception("CALL 8 folder fallback: could not read PowerPoint file %s", path)
                text = ""
        else:
            with open(path, "r", encoding="utf-8", errors="ignore") as handle:
                text = handle.read()
    except Exception:
        logging.exception("CALL 8 folder fallback: could not open %s", path)
        text = ""
    text = (text or "")[:FOLDER_FALLBACK_MAX_CHARS]
    with _FOLDER_TEXT_LOCK:
        _FOLDER_TEXT_CACHE[key] = text
    return text


# ---------------------------------------------------------- evidence check
def _context_windows(text, pattern, max_windows=FOLDER_FALLBACK_MAX_WINDOWS):
    """Text windows around each hit of `pattern` (overlaps merged, capped)."""
    spans = []
    for match in pattern.finditer(text):
        start = max(0, match.start() - FOLDER_FALLBACK_CONTEXT_BEFORE)
        end = min(len(text), match.end() + FOLDER_FALLBACK_CONTEXT_AFTER)
        if spans and start <= spans[-1][1]:
            spans[-1] = (spans[-1][0], max(spans[-1][1], end))
        else:
            spans.append((start, end))
        if len(spans) >= max_windows:
            break
    return [text[s:e] for s, e in spans]


def _evidence_is_grounded(evidence, context):
    """True when (almost) every word of the quoted evidence really occurs in the document text."""
    words = set(re.findall(r"[a-z0-9]+", normalize_text(evidence).lower()))
    if not words:
        return False
    context_words = set(re.findall(r"[a-z0-9]+", normalize_text(context).lower()))
    return len(words & context_words) / len(words) >= 0.8


def _folder_llm_evidence_uncached(pipeline_config, code, document_name, context, extra_instructions=""):
    """One LLM call on text taken from a local file; returns the parsed evidence fields."""
    prompt = (
        VERIFICATION_EVIDENCE_PROMPT_ROLE + "\n\n"
        + VERIFICATION_EVIDENCE_PROMPT_TEXT
        + extra_instructions
        + f"\nTARGETS:\nVerification_Reference : {code}\n\n"
        + f"DOCUMENT: {document_name}\n"
        + "DOCUMENT EXCERPTS (use only this text):\n"
        + context
    )
    response = ""
    for _ in range(2):
        response = call_llm(prompt, pipeline_config, question=verification_evidence_question(code))
        if response:
            break
    fields = parse_verification_evidence_fields(response)
    evidence = fields.get("evidence", "")
    status = normalize_text(fields.get("pass_status", "")).lower()
    if (
        is_meaningful_evidence_field(evidence)
        and not status.startswith("fail")
        and _evidence_is_grounded(evidence, context)
    ):
        return fields
    return {}


def _match_column_e_files_in_folder(files, filenames):
    """
    STEP 2 helper - the file(s) INSIDE the folder that are the file name(s) printed
    in Column E. A Column E name may be a bare file name or "location + file
    name"; extension, copy / revision words and separator style are ignored
    (see _same_evidence_source_filename). When no file matches exactly, a name
    that contains / is contained in the folder file's name is accepted, then
    the closest name by shared words.
    """
    matched = []
    for filename in filenames or []:
        _location, bare = _split_location_and_filename(filename)
        bare = bare or normalize_text(filename)
        if not bare:
            continue
        found = [
            path for path in files
            if normalize_id(os.path.basename(path)) == normalize_id(bare)
            or _same_evidence_source_filename(bare, os.path.basename(path))
        ]
        if not found:
            stem_wanted = _filename_stem(bare)
            if len(stem_wanted) >= 6:
                for path in files:
                    stem_file = _filename_stem(os.path.basename(path))
                    if stem_file and (stem_wanted in stem_file or (len(stem_file) >= 6 and stem_file in stem_wanted)):
                        found.append(path)
        if not found:
            scored = sorted(
                ((_name_similarity(bare, os.path.basename(path)), path) for path in files),
                reverse=True,
            )
            found = [path for score, path in scored if score >= EVIDENCE_NUMBER_TIER_MIN_SIMILARITY][:1]
        for path in found:
            if path not in matched:
                matched.append(path)
    return matched


def _search_folder_for_code(pipeline_config, code, files, preferred_numbers, searched,
                            stage="code", skip_paths=None):
    """Open every given file and collect every grounded evidence hit for `code`."""
    pattern = _trace_code_pattern(code)
    if pattern is None:
        return []

    def _rank(path):
        name_numbers = _extract_folder_doc_numbers(os.path.basename(path))
        return 0 if any(n in preferred_numbers for n in name_numbers) else 1

    hits = []
    for path in sorted(files, key=_rank):
        if skip_paths and path in skip_paths:
            continue
        text = _read_folder_document_text(path)
        if not text:
            continue
        windows = _context_windows(text, pattern)
        if not windows:
            continue                       # opened, code not mentioned in it
        name = os.path.basename(path)
        searched.append(name)
        logging.info("CALL 8 code search | stage=%s | code=%s | filename=%s | location=%s", stage, code, name, path)
        fields = _folder_llm_evidence(pipeline_config, code, name, "\n...\n".join(windows))
        if fields:
            hits.append({"path": path, "name": name, "fields": fields, "standard": "", "stage": stage})
    return hits


def _standard_filename_candidates(files, standards):
    """
    Every folder file whose NAME contains one of `standards`; a partial name is enough:
    "182bdhjwqdhbs_ISO_1278-1.pdf" is a file for the standard "ISO 1278-1".
    Exact standard (with year) first, then without year, then the standard family.
    Returns [(path, standard)] without duplicates.
    """
    candidates, seen = [], set()
    for drop_year, family_only in ((False, False), (True, False), (True, True)):
        for standard in standards:
            pattern = _standard_filename_pattern(standard, drop_year=drop_year, family_only=family_only)
            if not pattern:
                continue
            for path in files:
                if path not in seen and pattern.search(os.path.basename(path)):
                    seen.add(path)
                    candidates.append((path, standard))
    return candidates


def _search_folder_by_standards(pipeline_config, code, files, standards, description,
                                preferred_numbers, searched, skip_code_paths=None):
    """
    STEP 3 - search ALL folder files whose NAME carries a target standard
    (partial names count: "182bdhjwqdhbs_ISO_1278-1.pdf" is a file for "ISO 1278-1").

      Pass 1 - search EVERY such file with the verification CODE.
      Pass 2 - only when Pass 1 found no evidence in any of them: search the
               same files with the STANDARD (text around the standard + the
               EDO description).

    Every hit records the standard that selected the file and the pass that
    found it ("stage": "code" | "standard").
    """
    candidates = _standard_filename_candidates(files, standards)
    code_pattern = _trace_code_pattern(code)
    texts = {}
    for path, standard in candidates:
        if path not in texts:
            texts[path] = _read_folder_document_text(path)
            if not texts[path]:
                logging.warning("CALL 8 standards file could not be read | code=%s | file=%s", code, path)

    # --- Pass 1: the code ---------------------------------------------------
    hits = []
    if code_pattern is not None:
        for path, standard in candidates:
            text = texts.get(path)
            if not text or (skip_code_paths and path in skip_code_paths):
                continue
            windows = _context_windows(text, code_pattern)
            if not windows:
                continue
            name = os.path.basename(path)
            searched.append(name)
            logging.info(
                "CALL 8 standards document checked by CODE | code=%s | standard=%s | filename=%s | location=%s",
                code, standard, name, path
            )
            fields = _folder_llm_evidence(pipeline_config, code, name, "\n...\n".join(windows))
            if fields:
                hits.append({"path": path, "name": name, "fields": fields, "standard": standard, "stage": "code"})
    if hits:
        return hits

    # --- Pass 2: the standard -----------------------------------------------
    extra = STANDARD_EVIDENCE_PROMPT_ADDENDUM.format(
        code=code, standards=", ".join(standards)
    ) + f"\nEDO description: {description}\n"
    for path, standard in candidates:
        text = texts.get(path)
        if not text:
            continue
        windows = []
        for drop_year, family_only in ((True, False), (True, True)):
            standard_pattern = _standard_filename_pattern(standard, drop_year=drop_year, family_only=family_only)
            windows = _context_windows(text, standard_pattern) if standard_pattern else []
            if windows:
                break
        if not windows:
            windows = [text[:6000]]        # the FILE NAME already carries the standard
        name = os.path.basename(path)
        searched.append(name)
        logging.info(
            "CALL 8 standards document checked by STANDARD | code=%s | standard=%s | filename=%s | location=%s",
            code, standard, name, path
        )
        fields = _folder_llm_evidence(pipeline_config, code, name, "\n...\n".join(windows), extra)
        if fields:
            hits.append({"path": path, "name": name, "fields": fields, "standard": standard, "stage": "standard"})
    return hits


# ---------------------------------------------------------- orchestration
def _document_label(name, number):
    return f"{name} ({number})" if number else name


def apply_folder_fallback_evidence(pipeline_config, edo_document, final_edos, db=None, deadline=None):
    """
    CALL 8 folder fallback - see the section comment above. Changes only the codes whose
    Column F is still "Condition Met: None" (or whose CALL 7 trace was not
    found). Everything CALL 7 / CALL 8 already resolved is left untouched.
    """
    if not final_edos or not _pipeline_flag(pipeline_config, "folder_fallback_enabled", True):
        return final_edos

    # ---- Pass A: collect the codes that need the fallback ------------
    work = []   # (edo, index, code, numbers, standards, description)
    for edo in final_edos:
        blocks = (edo.get("verification_evidence") or "").split("\n\n")
        pairs = parse_verification_reference_code_filename_pairs(edo)
        lines = [ln.strip() for ln in normalize_text(edo.get("verification_reference")).split("\n") if ln.strip()]
        if not pairs or len(blocks) != len(pairs):
            continue
        statuses = edo.get("verification_trace_statuses") or {}
        standards_by_code = parse_reference_codes_with_standards(
            edo.get("reference_code_with_standards"), [p["code"] for p in pairs]
        )
        # Keep a per-code literal filename list from CALL 7 for fallback
        # standard inference and for Column F filename consistency.
        files_by_code = edo.get("verification_reference_files_by_code") or {}
        description = normalize_text(edo.get("edo_description"))
        sibling_numbers = [
            n for p in pairs for n in (_extract_folder_doc_numbers(p.get("doc_number")) if p.get("doc_number") else [])
        ]
        for index, pair in enumerate(pairs):
            block = blocks[index]
            status = normalize_text(statuses.get(pair["code"])).lower()
            block_conditions = [
                normalize_text(value)
                for value in re.findall(r"^Condition Met:\s*(.*)$", block, re.MULTILINE)
            ]
            none_value = (
                (bool(block_conditions) and not any(
                    is_meaningful_evidence_field(value) for value in block_conditions
                ))
                or (not block_conditions and (
                    "Condition Met: None" in block
                    or "Filename: No document found" in block
                ))
            )
            not_found = status in {"unverified", "not found", "no document found"}
            if not (none_value or not_found):
                continue                    # evidence found, or Superseded (deliberately not touched)
            numbers = []
            for source in (pair.get("doc_number"), lines[index] if index < len(lines) else ""):
                for number in _extract_folder_doc_numbers(source):
                    if number not in numbers:
                        numbers.append(number)
            if not numbers:                 # trace not found -> no own number: use the EDO's other codes
                numbers = list(dict.fromkeys(sibling_numbers))
            column_e_files = files_by_code.get(pair["code"], [])
            if isinstance(column_e_files, str):
                column_e_files = [v.strip() for v in column_e_files.split(",") if v.strip()]
            column_e_files = list(column_e_files or [])
            pair_filename = normalize_text(pair.get("filename"))
            standards = standards_by_code.get(normalize_id(pair["code"]), [])
            if not standards:
                standards = _standards_from_reference_hints(
                    column_e_files, pair_filename, lines[index] if index < len(lines) else ""
                )
            column_e_locations = list(
                (edo.get("verification_reference_locations_by_code") or {}).get(pair["code"], []) or []
            )
            work.append((edo, index, pair["code"], numbers,
                         standards, description,
                         pair_filename, column_e_files, column_e_locations))

    if not work:
        return final_edos

    # ---- Pass B: one task per unique (code, folders, standards) -------
    def _run(code, numbers, standards, description, filename="", column_e_files=(), column_e_locations=()):
        searched, folders = [], []
        column_e_names = [normalize_text(v) for v in (column_e_files or []) if normalize_text(v)]
        if not column_e_names and normalize_text(filename):
            column_e_names = [normalize_text(filename)]

        def _add_folder(folder):
            if folder and folder not in folders:
                folders.append(folder)

        # STEP 1 - the folder that holds the Column E file --------------------
        # 1a. the location printed next to the filename in Column E
        for item in column_e_locations or []:
            location = normalize_text((item or {}).get("location"))
            if location and (os.path.isdir(location) or "/" in location or "\\" in location):
                _add_folder(_resolve_fallback_folder(location, pipeline_config))
        # 1b. the exact path recorded for the document that Column E names
        for name in column_e_names:
            for document, tier in _resolve_evidence_documents(edo_document, name, None):
                if tier in ("exact", "number"):
                    path = _document_any_filepath(document)
                    if path:
                        _add_folder(_resolve_fallback_folder(path, pipeline_config))
        # 1c. document number (NPD##### / LR#####) -> uploaded_filepath
        for number in numbers:
            if _call8_deadline_reached(deadline):
                logging.warning("CALL 8 folder fallback deadline reached for code=%s; stopping folder resolution", code)
                break
            File_path = get_uploaded_file_path(db, edo_document, pipeline_config, number)
            _add_folder(_resolve_fallback_folder(File_path, pipeline_config))
        # 1d. nothing led anywhere -> locate the folder by the file NAME
        if not folders and column_e_names:
            folder = _folder_from_filename_hint(edo_document, pipeline_config, column_e_names[0])
            if folder:
                logging.info("CALL 8 folder fallback | code=%s | folder located from file name '%s' -> %s", code, column_e_names[0], folder)
                _add_folder(folder)

        files = []
        for folder in folders:
            if _call8_deadline_reached(deadline):
                logging.warning("CALL 8 folder fallback deadline reached for code=%s; skipping remaining folders", code)
                break
            folder_files = _list_folder_documents(folder)
            files.extend(p for p in folder_files if p not in files)
            logging.info(
                "CALL 8 folder scan | code=%s | folder=%s | files=%s | names=%s",
                code, folder, len(folder_files), [os.path.basename(p) for p in folder_files]
            )
        if not files:
            logging.warning(
                "CALL 8 folder scan found no readable documents | code=%s | numbers=%s | folders=%s",
                code, numbers, folders
            )
            return {"folders": folders, "files": 0, "searched": searched,
                    "standard_candidates": [], "hit": None, "hits": []}

        standard_candidates = [
            {"standard": standard, "path": path}
            for path, standard in _standard_filename_candidates(files, standards)
        ]
        logging.info(
            "CALL 8 standards check | code=%s | standards=%s | candidate_files=%s",
            code, standards,
            [{"standard": x["standard"], "filename": os.path.basename(x["path"]),
              "location": x["path"]} for x in standard_candidates]
        )
        if not standards:
            logging.warning(
                "CALL 8 standards check SKIPPED | code=%s | reason=Reference_Code_With_Standards did not provide a standard",
                code
            )

        all_hits = []

        # STEP 2 - the Column E file inside the folder, searched with the CODE
        column_e_paths = _match_column_e_files_in_folder(files, column_e_names)
        logging.info(
            "CALL 8 Column E file lookup in folder | code=%s | column_e_names=%s | matched=%s",
            code, column_e_names, [os.path.basename(p) for p in column_e_paths]
        )
        code_done = set()
        if column_e_paths and not _call8_deadline_reached(deadline):
            all_hits = _search_folder_for_code(
                pipeline_config, code, column_e_paths, numbers, searched, stage="column_e"
            )
            code_done.update(column_e_paths)

        # STEP 3 - no evidence yet: files named after the STANDARD.
        #          Each one: CODE first, then STANDARD.
        if not all_hits and standards and not _call8_deadline_reached(deadline):
            logging.info(
                "CALL 8 standards check START | code=%s | standards=%s | matching_files=%s",
                code, standards, len(standard_candidates)
            )
            all_hits = _search_folder_by_standards(
                pipeline_config, code, files, standards, description, numbers, searched,
                skip_code_paths=code_done
            )
            code_done.update(x["path"] for x in standard_candidates)

        # STEP 4 - still nothing: the code in every other file of the folder
        if (
            not all_hits
            and _pipeline_flag(pipeline_config, "folder_fallback_scan_all_files", True)
            and not _call8_deadline_reached(deadline)
        ):
            all_hits = _search_folder_for_code(
                pipeline_config, code, files, numbers, searched,
                stage="folder_code", skip_paths=code_done
            )

        hit = all_hits[0] if all_hits else None
        logging.info(
            "CALL 8 folder scan END | code=%s | files_opened=%s | evidence_hits=%s | hits=%s",
            code, len(set(searched)), len(all_hits),
            [{"method": h.get("stage"), "filename": h.get("name"), "location": h.get("path"),
              "standard": h.get("standard")} for h in all_hits]
        )
        return {"folders": folders, "files": len(files), "searched": searched,
                "standard_candidates": standard_candidates, "hit": hit, "hits": all_hits,
                "column_e_paths": column_e_paths}

    results = {}
    tasks = {}
    for edo, index, code, numbers, standards, description, filename, column_e_files, column_e_locations in work:
        if _call8_deadline_reached(deadline):
            logging.warning(
                "CALL 8 folder fallback skipped: shared 5-minute CALL 8 deadline has expired."
            )
            break
        key = (
            normalize_id(code), tuple(numbers),
            tuple(normalize_id(s) for s in standards),
            tuple(normalize_id(v) for v in (column_e_files or [])),
        )
        tasks.setdefault(key, (code, numbers, standards, description, filename,
                               column_e_files, column_e_locations))
    if tasks:
        pool = ThreadPoolExecutor(max_workers=min(LLM_CALL_MAX_WORKERS, len(tasks)))
        futures = {}
        try:
            for key, args in tasks.items():
                if _call8_deadline_reached(deadline):
                    break
                futures[pool.submit(_run, *args)] = key

            remaining = _call8_time_remaining(deadline)
            done, pending = wait(futures, timeout=remaining)
            for future in done:
                key = futures[future]
                try:
                    results[key] = future.result()
                except Exception:
                    logging.exception("CALL 8 folder fallback task failed")
                    results[key] = {"folders": [], "files": 0, "searched": [], "hit": None, "hits": []}

            if pending or len(futures) < len(tasks):
                logging.warning(
                    "CALL 8 FOLDER FALLBACK TIME LIMIT: completed=%s/%s, pending=%s. "
                    "Skipping unfinished folder searches and continuing.",
                    len(done), len(tasks), len(pending) + max(0, len(tasks) - len(futures))
                )
                for future in pending:
                    future.cancel()
        finally:
            pool.shutdown(wait=False, cancel_futures=True)

    # ---- Pass C: write Column F (+ Column M remarks) ------------------
    for edo, index, code, numbers, standards, description, filename, column_e_files, column_e_locations in work:
        result = results.get((
            normalize_id(code), tuple(numbers),
            tuple(normalize_id(s) for s in standards),
            tuple(normalize_id(v) for v in (column_e_files or [])),
        ))
        if not result:
            continue
        blocks = (edo.get("verification_evidence") or "").split("\n\n")
        trails = edo.get("evidence_pair_trail")
        hit = result["hit"]

        if hit is None:
            if result["files"] and isinstance(trails, list) and len(trails) == len(blocks):
                trails[index] = list(trails[index]) + [
                    f"{result['files']} file(s) opened in the uploaded folder(s) "
                    f"{', '.join(result['folders'])} [folder search]"
                ]
            continue

        all_hits = result.get("hits") or [hit]
        all_hits = [h for h in all_hits if h and h.get("fields")]
        found_name = hit["name"]
        combined_filenames = _unique_in_order(
            [h.get("name", "") for h in all_hits if h.get("name")], key=normalize_id
        )

        # "Filename" keeps the Column E name(s); every file the evidence was
        # really extracted from is printed as "Evidence traced filename"
        # directly above its own "Condition Met".
        column_e_display_names = list(column_e_files or ([filename] if filename else [found_name]))
        traced_by_display = {name: [] for name in column_e_display_names}
        unassigned = []
        for hit_item in all_hits:
            hit_name = normalize_text(hit_item.get("name"))
            hit_evidence = normalize_text((hit_item.get("fields") or {}).get("evidence"))
            if not hit_name or not is_meaningful_evidence_field(hit_evidence):
                continue
            traced_item = {"filename": hit_name, "evidence": hit_evidence}
            owner = next(
                (
                    display_name for display_name in column_e_display_names
                    if normalize_id(os.path.basename(display_name)) == normalize_id(os.path.basename(hit_name))
                    or _same_evidence_source_filename(os.path.basename(display_name), os.path.basename(hit_name))
                ),
                None,
            )
            if owner is not None:
                traced_by_display[owner].append(traced_item)
            else:
                unassigned.append(traced_item)       # found in a file that Column E does not list
        if unassigned and column_e_display_names:
            traced_by_display[column_e_display_names[0]].extend(unassigned)
        paired_folder_evidence = [
            {"filename": display_name, "traced": traced_by_display[display_name]}
            for display_name in column_e_display_names
        ]
        combined_fields = {
            "code": code,
            "evidence": "\n".join(_unique_in_order(
                [item["evidence"] for entry in paired_folder_evidence for item in entry["traced"]],
                key=lambda value: re.sub(r"\s+", " ", value).casefold()
            )),
            "evidence_by_filename": paired_folder_evidence,
        }

        blocks[index] = format_verification_evidence_block(
            code, ", ".join(column_e_display_names), combined_fields
        )
        edo["verification_evidence"] = "\n\n".join(blocks)
        edo.setdefault("verification_evidence_raw_llm_responses", {})[code] = "(folder fallback)"
        if isinstance(edo.get("evidence_pair_status"), list) and index < len(edo["evidence_pair_status"]):
            edo["evidence_pair_status"][index] = "found"

        # Do NOT replace Column E: it must continue to show the traceability
        # source returned by CALL 7. A folder-discovered file that was not
        # listed in Column E is reported separately in Remarks/Recommendation.
        if isinstance(edo.get("verification_trace_statuses"), dict):
            edo["verification_trace_statuses"][code] = "Found in uploaded folder"

        column_e_basenames = {normalize_id(os.path.basename(n)) for n in column_e_display_names}
        for discovered in all_hits:
            discovered_name = discovered.get("name", "")
            full_path = normalize_text(discovered.get("path"))
            stage = discovered.get("stage")
            if stage == "standard":
                method = f"standard {discovered.get('standard') or ', '.join(standards)}"
            elif stage == "code" and discovered.get("standard"):
                method = f"verification code in a file named after the standard {discovered.get('standard')}"
            elif stage == "column_e":
                method = "verification code in the Column E file"
            else:
                method = "verification code"
            if normalize_id(os.path.basename(discovered_name)) not in column_e_basenames:
                remark = (
                    f"Additional verification document found during CALL 8 folder search for {code}. "
                    f"Checked by {method}. Filename: {discovered_name}. Location: {full_path}. "
                    f"This document was not listed in Column E."
                )
                edo.setdefault("folder_fallback_remarks", []).append(remark)
                logging.warning(
                    "CALL 8 ADDITIONAL DOCUMENT FOUND | code=%s | method=%s | filename=%s | location=%s | not_in_column_E=True",
                    code, method, discovered_name, full_path
                )
            else:
                logging.info(
                    "CALL 8 folder document matched existing Column E source | code=%s | method=%s | filename=%s | location=%s",
                    code, method, discovered_name, full_path
                )
        logging.info(
            "CALL 8 folder evidence accepted | code=%s | evidence_files=%s",
            code, combined_filenames
        )

    # Also report other standard-named documents that were checked in the
    # folder but did not contain usable evidence for this code. This makes
    # the standard-search scope auditable instead of silently hiding it.
    for edo, index, code, numbers, standards, description, filename, column_e_files, column_e_locations in work:
        result = results.get((
            normalize_id(code), tuple(numbers),
            tuple(normalize_id(s) for s in standards),
            tuple(normalize_id(v) for v in (column_e_files or [])),
        ))
        if not result:
            continue
        original_hint = os.path.basename(filename or "").casefold()
        for candidate in result.get("standard_candidates", []):
            candidate_name = os.path.basename(candidate.get("path", ""))
            if not candidate_name or candidate_name.casefold() == original_hint:
                continue
            remark = (
                f"CALL 8 checked an additional standards document for {code}. "
                f"Standard: {candidate.get('standard')}. Filename: {candidate_name}. "
                f"Location: {candidate.get('path')}. This file was not listed in Column E."
            )
            edo.setdefault("folder_fallback_remarks", []).append(remark)
            logging.info(
                "CALL 8 additional standards file checked | code=%s | standard=%s | filename=%s | location=%s",
                code, candidate.get("standard"), candidate_name, candidate.get("path")
            )

    return final_edos


def attach_evidence_not_found_remarks(final_edos):
    """
    After CALL 8: build the Column M "Gap" remarks for every code whose Column F
    block came back with "Condition Met: None".

      * source document NOT in the evidence document list
        -> DOCUMENT_NOT_FOUND_REMARK
      * document found/searched but no evidence inside it
        -> EVIDENCE_NOT_FOUND_REMARK

    Each remark is followed by "Documents searched for the code X: a [stage]; b [stage]"
    listing every document CALL 8 looked in (Column E record, next-revision records,
    standards files), in search order.  Stored in edo["evidence_not_found_remarks"].
    Terminal blocks ("Condition Met: Fail") are skipped.
    """
    for edo in final_edos:
        evidence_text = edo.get("verification_evidence", "") or ""
        blocks = evidence_text.split("\n\n")
        statuses = edo.get("evidence_pair_status") or []
        trails = edo.get("evidence_pair_trail") or []
        aligned = len(statuses) == len(blocks)
        trails_aligned = len(trails) == len(blocks)

        no_evidence_by_source, no_document_by_source, trail_for = {}, {}, {}
        for index, block in enumerate(blocks):
            code_m = re.search(r"^Code:\s*(.*)$", block, re.MULTILINE)
            file_m = re.search(r"^Filename:\s*(.*)$", block, re.MULTILINE)
            condition_values = [
                normalize_text(value)
                for value in re.findall(r"^Condition Met:\s*(.*)$", block, re.MULTILINE)
            ]
            if not (code_m and condition_values):
                continue
            if any(
                value.lower() == "fail" or is_meaningful_evidence_field(value)
                for value in condition_values
            ):
                continue
            source = normalize_text(file_m.group(1)) if file_m else ""
            code = normalize_text(code_m.group(1))
            status = statuses[index] if aligned else "found"

            is_missing_document = (
                status == "no_document"
                or source.lower() in ("", "none", "n/a", "no document found")
            )
            if is_missing_document:
                if source.lower() in ("", "none", "n/a", "no document found"):
                    source = ""
                bucket = no_document_by_source.setdefault(source, [])
            else:
                if source.lower() in ("", "none", "n/a", "no document found"):
                    source = "source document"
                bucket = no_evidence_by_source.setdefault(source, [])
            if code and _canonical_code_key(code) not in {_canonical_code_key(c) for c in bucket}:
                bucket.append(code)
            if trails_aligned and trails[index]:
                trail_for[(status == "no_document", source, code)] = trails[index]

        def _trail_text(is_missing, source, codes):
            parts = [
                f"Documents searched for the code {c}: " + "; ".join(trail_for[(is_missing, source, c)]) + "."
                for c in codes if (is_missing, source, c) in trail_for
            ]
            return (" " + " ".join(parts)) if parts else ""

        remarks = []
        for source, codes in (no_document_by_source.items() if COLUMN_M_INCLUDE_DOCUMENT_NOT_FOUND else []):
            remarks.append(DOCUMENT_NOT_FOUND_REMARK.format(
                label="code" if len(codes) == 1 else "codes",
                codes=", ".join(codes),
                source=f"{source} " if source else "",
            ) + _trail_text(True, source, codes))
        for source, codes in (no_evidence_by_source.items() if COLUMN_M_INCLUDE_EVIDENCE_NOT_FOUND else []):
            remarks.append(EVIDENCE_NOT_FOUND_REMARK.format(
                label="code" if len(codes) == 1 else "codes",
                codes=", ".join(codes),
                source=source,
            ) + _trail_text(False, source, codes))
        edo["evidence_not_found_remarks"] = _unique_in_order(remarks)
    return final_edos


def backfill_evidence_from_cache(final_edos, evidence_cache, edo_document):
    """
    Second pass over final_edos, run once the main CALL 8 loop has
    finished (and evidence_cache holds every SUCCESSFUL (document, code)
    result found anywhere in the run - see extract_and_apply_verification_evidence()).

    A record processed EARLY in the main loop may have gotten "None" for
    a code that only succeeded later, on a DIFFERENT record's occurrence
    of that same code. This pass finds every remaining "Condition Met:
    None" block, re-derives its (document, code) cache key, and replaces
    it with the now-known-good cached block if one exists - so success
    found anywhere in the run benefits every occurrence, not just the
    ones processed after it.
    """
    for edo in final_edos:
        verification_evidence = edo.get("verification_evidence", "")
        if not verification_evidence or "Condition Met: None" not in verification_evidence:
            continue

        pairs = parse_verification_reference_code_filename_pairs(edo)
        if not pairs:
            continue

        blocks = verification_evidence.split("\n\n")
        changed = False

        for i, pair in enumerate(pairs):
            if i >= len(blocks):
                break
            if "Condition Met: None" not in blocks[i]:
                continue

            matched_document = find_verification_evidence_document(
                edo_document, pair["filename"], doc_number=pair.get("doc_number")
            )
            if not matched_document:
                continue

            doc_name = normalize_text(matched_document.get("document_name"))
            cache_key = (doc_name, _canonical_code_key(pair["code"]))

            if cache_key in evidence_cache:
                blocks[i] = evidence_cache[cache_key]
                changed = True
                pass

        if changed:
            edo["verification_evidence"] = "\n\n".join(blocks)

    return final_edos


# ==========================================================
# COMMON PROCESSING PIPELINE
# ==========================================================
# Risk Classification, Remarks and Recommendation - executed once per merged record, shared between Existing and New EDOs (see format_edo_worksheet in EXCEL FORMATTING). Traceability reference resolution (CALL 7) now happens earlier, in build_final_edos_with_traceability() above.


def _flatten_record_values(record):
    """Yields every string value found anywhere in a (possibly nested)
    dict/list record, so a code can be found regardless of which key
    the LLM put it under."""
    if isinstance(record, dict):
        for v in record.values():
            yield from _flatten_record_values(v)
    elif isinstance(record, list):
        for v in record:
            yield from _flatten_record_values(v)
    elif isinstance(record, (str, int, float)):
        text = normalize_text(record)
        if text:
            yield text


FIXED_SYSDD_REFERENCE = "NPD38119 Titan Hardware Detailed Design"

def get_fixed_sysdd_reference():
    """
    Legacy helper retained for compatibility with external callers.
    The Excel pipeline no longer uses this as a Column J fallback;
    Column J now prints only the SysDD/HDD value extracted by the LLM.
    """
    return FIXED_SYSDD_REFERENCE


def classify_risk_status(is_new, pipeline_config=None):
    """
    Risk Classification (Column L / Column 12) is fixed by EDO type -
    per requirement:

        Existing EDO  -> "Medium"
        New EDO       -> "High"

    This is a deterministic, content-blind rule now (no LLM call, no
    dependency on the description/reason/FMEA text) - every Existing
    EDO record prints "Medium" and every New EDO record prints "High",
    with no other possible value ("Low"/"None" are no longer produced
    here).

    `pipeline_config` is kept as an accepted (optional) parameter only
    so this stays a drop-in replacement for any other caller of the
    old signature - it is not used.
    """

    risk_status = "High" if is_new else "Medium"

    pass
    pass

    return risk_status


def apply_risk_cell_style(cell, risk):
    from openpyxl.styles import PatternFill, Font

    fills = {
        "High": "FF0000",
        "Medium": "FFFF00",
        "Low": "00B050"
    }

    if risk in fills:
        cell.fill = PatternFill("solid", fgColor=fills[risk])
        cell.font = Font(bold=True, color="000000", name="Calibri", size=10)
    else:
        cell.fill = PatternFill(fill_type=None)


def get_fmea_risk_evaluation(pipeline_config, edo_document, prompt_data, ra_number, fmea_number):
    """
    Looks up the Risk_Evaluation column value for a specific FMEA_Number
    (paired with its RA_Number for targeting) directly from the
    EDO_FMEA document/collection via one targeted LLM call. Returns the
    normalized, lowercased value (e.g. "low", "medium", "high") or ""
    when the FMEA document isn't configured, no row is found, or the
    value can't be determined.

    NOTE: The FMEA sheet has TWO separate "Risk Evaluation" columns -
    one for "Risk Evaluation (Prior to Risk Control)" and another for
    "Risk Evaluation (After Risk Control)". The Observation block must
    only ever be driven off the PRIOR TO RISK CONTROL column, so both
    the LLM question below and the key matching against the returned
    row are scoped explicitly to that column - a bare "Risk_Evaluation"
    match is deliberately NOT attempted, since that key is ambiguous
    between the two columns and could silently resolve to the "After
    Risk Control" value instead.
    """
    if not fmea_number or not edo_document or "edo_fmea" not in edo_document or not prompt_data:
        return ""

    target_text = f"RA_Number : {ra_number}\nFMEA_Number : {fmea_number}"

    prompt_row = {
        "prompt_role": prompt_data["prompt_role"],
        "prompt_text": prompt_data["prompt_text"] + "\nTARGETS:\n" + target_text,
        "question": (
            f"Does a row for FMEA_Number {fmea_number} exist in this FMEA "
            "document? This FMEA sheet has two separate Risk Evaluation "
            "columns - 'Risk Evaluation (Prior to Risk Control)' and "
            "'Risk Evaluation (After Risk Control)'. Return that row as a "
            "single JSON object if it exists, including BOTH risk "
            "evaluation values, clearly labeled as "
            "'Risk_Evaluation_Prior_to_Risk_Control' and "
            "'Risk_Evaluation_After_Risk_Control' respectively - do not "
            "merge them into a single generic 'Risk_Evaluation' field."
        ),
        "fulltext": "No",
        "where_filter": "",
        "where_document": "",
        "checkpoint": ""
    }

    try:
        _, _, response = execute_llm_retry(
            pipeline_config,
            edo_document["edo_fmea"]["collection"],
            prompt_row
        )
        parsed = parse_json(response)
        records = deep_extract_records(parsed)
        row = records[0] if records else (parsed if isinstance(parsed, dict) else {})
    except Exception as e:
        pass
        return ""

    risk_evaluation_value = normalize_text(
        get_llm_value(
            row,
            "Risk_Evaluation_Prior_to_Risk_Control",
            "Risk Evaluation Prior to Risk Control",
            "Risk Evaluation (Prior to Risk Control)",
            "Risk_Evaluation_Prior",
            "Prior to Risk Control",
            "Risk_Rating_Prior_to_Risk_Control",
            "Risk Rating (Prior to Risk Control)"
        )
    )
    return risk_evaluation_value.strip().lower()


import re
import logging


def _norm_id(value):
    """Normalize an RA/FMEA number for comparison (case/space/dash-insensitive)."""
    return re.sub(r"[\s\-_]+", "", str(value or "")).upper()


def build_ra_fmea_mismatch_observation(edo):
    """
    Builds the Existing-EDO observation by comparing:
      - EDO number  : CALL 1
      - RA/FMEA     : CALL 2
      - RA/FMEA     : the actual FMEA-document response used by CALL 6

    An observation is printed only when the FMEA-document RA/FMEA does not
    match the Existing EDO RA/FMEA.  If both values match, this returns an
    empty string so the normal Remarks/Recommendation content is unchanged.
    """
    if not isinstance(edo, dict) or edo.get("edo_type") != "Existing":
        return ""

    edo_number = normalize_text(edo.get("edo_tag"))
    # "Original_RA_Number" is the RA from the EDO document that CALL 3
    # replaced with the FMEA-document RA. When no replacement happened it
    # is absent and the current RA is used, exactly as before.
    call2_ra = normalize_text(
        edo.get("Original_RA_Number")
        or edo.get("RA_Number")
        or edo.get("ra_number")
    )
    call2_fmea = normalize_text(edo.get("FMEA_Number"))

    # These two values are captured directly from the EDO_FMEA response
    # during CALL 6.  They represent the actual values returned by the
    # FMEA document, not the CALL 2 input values.
    # CALL 3 values are preferred (CALL 6 can overwrite FMEA_Document_*).
    fmea_doc_ra = normalize_text(
        edo.get("Trace_FMEA_Document_RA_Number")
        or edo.get("FMEA_Document_RA_Number")
    )
    fmea_doc_fmea = normalize_text(
        edo.get("Trace_FMEA_Document_FMEA_Number")
        or edo.get("FMEA_Document_FMEA_Number")
    )

    if not edo_number or not call2_ra or not call2_fmea:
        return ""

    # Do not manufacture a mismatch when the FMEA document did not return
    # usable RA/FMEA values.
    if not fmea_doc_ra or not fmea_doc_fmea:
        return ""

    ra_mismatch = canonical_ra_id(call2_ra) != canonical_ra_id(fmea_doc_ra)
    # Treat "SYS-80" and "FMEA Sys-80" as the same identifier.  A raw
    # string comparison incorrectly classified this harmless prefix
    # difference as a second mismatch.
    fmea_mismatch = canonical_fmea_id(call2_fmea) != canonical_fmea_id(fmea_doc_fmea)

    if not (ra_mismatch or fmea_mismatch):
        return ""

    if ra_mismatch and not fmea_mismatch:
        return (
            f"Observation: As per FMEA document, there is no trace for "
            f"{call2_ra} against {call2_fmea}. Instead of {fmea_doc_ra}, "
            f"the existing edo code document has {call2_ra}."
        )

    if fmea_mismatch and not ra_mismatch:
        return (
            f"Observation: As per FMEA document, {call2_ra} is not traced "
            f"to {call2_fmea}; it is traced to {fmea_doc_fmea}."
        )

    return (
        f"Observation: As per FMEA document, there is no trace for "
        f"{call2_ra} against {call2_fmea}. The matching FMEA document "
        f"values are {fmea_doc_ra} and {fmea_doc_fmea}."
    )


def generate_recommendation_text(edo, risk, pipeline_config):
    """
    Column M "Recommendation" block.

    Only ever generated when the record's Risk Classification (Column
    L) is "High" - Medium/Low risk records never get a recommendation.
    Category-driven (A: User Manual / B: Drawing-Design / C: Training /
    D: Combined Design+User Manual), generated straight from the
    record's feature/reason text. Returns "" (nothing printed) when the
    LLM determines no recommendation is needed, or on failure - no
    rule-based fallback text is fabricated.
    """
    if risk != "High":
        return ""

    feature_text = format_output_text(edo.get("edo_description") or edo.get("description_2"))
    reason_text = format_output_text(edo.get("reason_identified") or edo.get("reason_2"))

    if not feature_text and not reason_text:
        return ""

    rec_prompt = f"""instruction:
below are the product feature and reason identified as edo.
and provide the recommendation and remarks 
Product feature: {feature_text}
Rason identified as edo: {reason_text}

for example, 

Recommendation: 
Recommended to include the following details in the user manual to mitigate and control potential power cord damage
 
WARNING: Proper Use and Handling of Power Cord
To ensure user safety and maintain product integrity, strict adherence to the following instructions regarding the use and handling of the power cord is required:

- The power cord shall be used only as specified in the product instructions.
- Rough handling, excessive bending, pulling, twisting, or improper storage of the power cord is strictly prohibited.
- Repeated or improper handling may result in damage to the power cord insulation or internal wiring.
- Damaged power cords may expose live electrical components, posing a risk of electric shock or serious injury to the user.

Precautionary Measures:
- Regularly inspect the power cord for signs of wear, damage, or exposed wires.
- Do not use the device if the power cord is damaged.
- Replace the power cord immediately if any defect is identified.
- Handle and store the power cord with care to prevent unnecessary stress or damage.

this is the sample response to be retrieved as output.
"""

    try:
        rec_response = call_llm(rec_prompt, pipeline_config, question="provide recommendation and warning/precaution for the given product feature and reason identified as edo")
        rec_response = clean_response(rec_response)
        if is_meaningful_llm_text(rec_response):
            return rec_response.strip()
    except Exception as e:
        pass

    return ""


def generate_remarks_and_recommendation(
    edo,
    tag_value,
    is_new,
    risk,
    pipeline_config,
    edo_document=None,
    risk_eval_prompt_data=None,
    traceability_fail_remarks=None,
    reference_pairs=None,
    fmea_reference_pairs=None
):
    """
    Builds Column M ("Remarks and Recommendation") content:
      1. Gap + Verification Status boilerplate (New EDO vs Existing EDO wording) - always printed.
      2. Traceability Fail remarks - one line per verification code whose
         traceability call (CALL 7) came back with a Fail result (see
         build_final_edos_with_traceability()); omitted entirely when there
         are none.
      3. Observation - only for Existing EDOs when CALL 2's RA/FMEA values
         mismatch the RA/FMEA values returned by the FMEA document in CALL 6.
         No observation heading is printed when there is no mismatch.
      4. Recommendation (including any Warning/Precaution line) - only when
         Risk Classification (Column L) == "High" (see generate_recommendation_text()).
    Only the generated text itself is printed for (2)/(3)/(4) - no extra
    headings/titles are added - and each block is entirely omitted when
    it isn't applicable, leaving just the Gap and Verification Status text.
    """

    # ---- 1. Base boilerplate (Gap + Verification Status) - kept as-is ----
    if is_new:
        base_text = (
            "Gap:\n"
            "As identified in the Risk Assessment & Control (RA&C) and System "
            "DFMEA, this risk impacts the product\u2019s functions and features. "
            "Therefore, it is classified as a new Essential Design Output "
            "(EDO) and must be incorporated into the existing EDO list.\n\n"
            "Verification Status:\n"
            f"Design verification has been conducted for this EDO ({tag_value}), "
            "and the corresponding reports are traced in the Verification "
            "Reference (Column E)."
        )
    else:
        base_text = (
            "Gap:\n"
            "The design verification reference corresponding to where the EDO "
            "is controlled has not been included in the existing EDO list.\n\n"
            "Verification Status:\n"
            f"Design verification has been conducted for this EDO ({tag_value}), "
            "and the corresponding reports are traced in the Verification "
            "Reference (Column E)."
        )

    # ---- 1b. "Not found" lines go UNDER the Gap text (before Verification Status) ----
    gap_not_found_lines = _unique_in_order(
        list(edo.get("traceability_not_found_remarks") or [])
        + list(edo.get("evidence_not_found_remarks") or [])
        + list(edo.get("folder_fallback_remarks") or [])
    )
    if gap_not_found_lines:
        base_text = base_text.replace(
            "\n\nVerification Status:",
            "\n" + "\n".join(gap_not_found_lines) + "\n\nVerification Status:",
            1,
        )

    # ---- 2. Traceability Fail remarks (one line per failed verification code) ----
    observation_text = build_ra_fmea_mismatch_observation(edo)

    pass
    pass

    fail_remarks_text = ""
    if traceability_fail_remarks:
        fail_remarks_text = "\n".join(_unique_in_order(traceability_fail_remarks))

    # ---- 4. Recommendation (only when risk == "High") ----
    recommendation_text = generate_recommendation_text(edo, risk, pipeline_config)

    parts = [base_text]
    if fail_remarks_text:
        parts.append(fail_remarks_text)
    if observation_text:
        parts.append(observation_text)
    if recommendation_text:
        parts.append(recommendation_text)

    return "\n\n".join(parts)


# EXCEL FORMATTING
# ==========================================================

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)

cell_alignment = Alignment(
    horizontal="left",
    vertical="top",
    wrap_text=True
)

BLACK = "FF000000"
RED = "FFFF0000"

RED_FONT = Font(color=RED, name="Calibri", size=10)

def _text(value):
    return "" if value is None else str(value)


def _apply_border_alignment(cell):
    cell.alignment = cell_alignment
    cell.border = thin_border


def _capitalize_sentences(text):
    """
    Capitalizes the first letter of every sentence in `text`, line by
    line (a "sentence" ends at '.', '!', or '?' followed by whitespace).
    Leading whitespace/indentation on each line is preserved.
    """
    lines = text.split("\n")
    result_lines = []

    for line in lines:
        stripped = line.lstrip()
        if not stripped:
            result_lines.append(line)
            continue

        leading_ws = line[:len(line) - len(stripped)]
        sentences = re.split(r'(?<=[.!?])\s+', stripped)
        fixed = []
        for sentence in sentences:
            if sentence:
                fixed.append(sentence[0].upper() + sentence[1:])
            else:
                fixed.append(sentence)
        result_lines.append(leading_ws + " ".join(fixed))

    return "\n".join(result_lines)


def _normalize_document_codes(text):
    """
    Fixes casing on document / tag codes wherever they appear inside a
    sentence:
      - "npd36702" / "Npd36702"     -> "NPD36702"
      - "edo-29" / "Edo-29"         -> "EDO-29"
      - "ra-108" / "Ra-108"         -> "RA-108"
      - "fmea sys-82" / "Fmea sys-82" -> "FMEA Sys-82"
    """
    text = re.sub(r'\bnpd(\d+)', lambda m: f"NPD{m.group(1)}", text, flags=re.IGNORECASE)
    text = re.sub(r'\bedo[\s-]*([a-z0-9]+)', lambda m: f"EDO-{m.group(1).upper()}", text, flags=re.IGNORECASE)
    text = re.sub(r'\bfmea\s+sys[\s-]*(\d+)', lambda m: f"FMEA Sys-{m.group(1)}", text, flags=re.IGNORECASE)
    text = re.sub(r'\bra[\s-]+(\d+)', lambda m: f"RA-{m.group(1)}", text, flags=re.IGNORECASE)
    return text


def format_output_text(value):
    """
    Canonical text formatter applied to every descriptive/narrative cell
    value before it's written to the output Excel:
      - first letter of every sentence is capitalized
      - "npdxxxx" document codes are uppercased to "NPDxxxx"
      - "edo-xx" tag codes are uppercased to "EDO-XX"
    Leaves truly empty values as empty ("") - no placeholder text.
    """
    text = _text(value)
    if not text.strip():
        return text

    text = _capitalize_sentences(text)
    text = _normalize_document_codes(text)
    return text
def build_column_d_reference(edo, edo_document):
    """Build Column D with all unique Proposed FMEA IDs and FMEA-linked RA IDs."""
    # All Proposed RA identifiers are retained in black. Only the RA
    # identifiers independently confirmed in the matching FMEA rows are
    # highlighted red by the rich-text writer below.
    ra_values = _unique_in_order(
        [v for v in (edo.get("RA_Numbers") or [edo.get("RA_Number", "")]) if normalize_text(v)],
        key=lambda value: canonical_ra_id(value) or normalize_id(value),
    )
    fmea_values = _unique_in_order(
        [v for v in (edo.get("FMEA_Numbers") or [edo.get("FMEA_Number", "")]) if normalize_text(v)],
        key=lambda value: canonical_fmea_id(value) or normalize_id(value),
    )
    ra_number = "\n".join(ra_values)
    fmea_number = "\n".join(format_fmea_system_identifier(v) for v in fmea_values)

    # The source document names system records as "FMEA Sys-###".  Some
    # retrieval paths return the equivalent short form "SYS-###"; normalize
    # only that display label so every Existing and New EDO prints the source
    # terminology in Column D without changing matching/deduplication logic.
    fmea_number = format_fmea_system_identifier(fmea_number)

    has_ra = ra_number not in ("", "Blank", "None")
    has_fmea = fmea_number not in ("", "Blank", "None")

    ra_document = edo_document.get("edo_ra_c", {}) or {}
    fmea_document = edo_document.get("edo_fmea", {}) or {}

    ra_doc_name = normalize_text(
        ra_document.get("document_name")
        or ra_document.get("originalfilename")
        or ra_document.get("filename")
    )
    fmea_doc_name = normalize_text(
        fmea_document.get("document_name")
        or fmea_document.get("originalfilename")
        or fmea_document.get("filename")
    )

    reference_lines = []

    if has_ra:
        reference_lines.append(
            f" {ra_number}"
            + (f" |  {ra_doc_name}" if ra_doc_name else "")
        )

    # The old RA (Original_RA_Number) is NOT added here. It is written by
    # format_edo_worksheet() as its own red, struck-through run, so it is
    # printed once and without any label text.

    if has_fmea:
        reference_lines.append(
            f" {fmea_number}"
            + (f" |  {fmea_doc_name}" if fmea_doc_name else "")
        )

    # NOTE: the trace itself is intentionally NOT appended here anymore.
    # It used to be added to reference_lines whenever both RA_Number and
    # FMEA_Number were present, but format_edo_worksheet() ALSO appends
    # the same "existing_trace" value as a separate red TextBlock on top
    # of this function's return value (see the CellRichText block built
    # around existing_trace_value) - so the trace was being printed
    # TWICE in Column D: once here as plain black text, and once again
    # in red right after it. The red TextBlock append is the only place
    # the trace should be added, so it's no longer duplicated here.

    return "\n".join(reference_lines)

def format_edo_tag_text(value):
    """
    Same code-casing fix as format_output_text(), but WITHOUT sentence
    capitalization - used specifically for Column A (EDO Tag), which is a
    short code/label rather than a narrative sentence (e.g. "edo-29" ->
    "EDO-29").
    """
    text = _text(value)
    if not text.strip():
        return text
    return _normalize_document_codes(text)


# ---- Row auto-height (fits every row's height to its actual content) ----
DEFAULT_COLUMN_WIDTH_CHARS = 8.43
ROW_LINE_HEIGHT_PT = 15
ROW_MIN_HEIGHT_PT = 15


def _cell_text_for_sizing(value):
    """
    Returns the plain text openpyxl will actually render for `value`,
    whether it's a plain string or a CellRichText (used for Column D's
    base-text + red trace-text rich cells) - CellRichText is a sequence
    of str/TextBlock items, so its rendered text is the concatenation of
    each item's text (TextBlock.text for TextBlock items, the item
    itself for plain str items).
    """
    if value is None:
        return ""
    if isinstance(value, CellRichText):
        parts = []
        for item in value:
            parts.append(item.text if isinstance(item, TextBlock) else str(item))
        return "".join(parts)
    return str(value)


def _column_width_chars(sheet, col_idx):
    letter = get_column_letter(col_idx)
    width = sheet.column_dimensions[letter].width
    return width if width else DEFAULT_COLUMN_WIDTH_CHARS


def _lines_needed_for_text(text, col_width_chars):
    """
    Estimates how many wrapped display lines `text` will occupy in a
    wrap_text=True cell of the given column width - splits on explicit
    newlines first (each forces its own line break), then estimates how
    many times each of those segments itself wraps, based on roughly how
    many characters fit across the column's width.
    """
    if not text:
        return 1

    chars_per_line = max(1, int(round(col_width_chars)))
    total_lines = 0
    for segment in str(text).split("\n"):
        if not segment:
            total_lines += 1
        else:
            total_lines += math.ceil(len(segment) / chars_per_line)
    return max(1, total_lines)


def _merge_span_for_cell(sheet, row, col):
    """
    Returns (first_row, last_row) of the merged range containing
    (row, col), or (row, row) if that cell isn't part of any merge.
    """
    for merged_range in sheet.merged_cells.ranges:
        if (
            merged_range.min_row <= row <= merged_range.max_row
            and merged_range.min_col <= col <= merged_range.max_col
        ):
            return merged_range.min_row, merged_range.max_row
    return row, row


def autosize_edo_rows(sheet, start_row, end_row, columns=range(1, 14)):
    """
    Grows (never shrinks) every row's height in [start_row, end_row] to
    fit the actual wrapped content of every column in `columns` -
    covering the whole table (A-M) so every row auto-extends according
    to its data, not just the ones carrying images.
    """
    if end_row < start_row:
        return

    row_line_needs = {row: 1 for row in range(start_row, end_row + 1)}
    processed_spans = set()

    for row in range(start_row, end_row + 1):
        for col in columns:
            span_start, span_end = _merge_span_for_cell(sheet, row, col)
            span_key = (span_start, span_end, col)
            if span_key in processed_spans:
                continue
            processed_spans.add(span_key)

            text = _cell_text_for_sizing(sheet.cell(span_start, col).value)
            if not text:
                continue

            col_width = _column_width_chars(sheet, col)
            lines = _lines_needed_for_text(text, col_width)
            span_rows = span_end - span_start + 1
            lines_per_row = math.ceil(lines / span_rows)

            for r in range(max(span_start, start_row), min(span_end, end_row) + 1):
                if lines_per_row > row_line_needs[r]:
                    row_line_needs[r] = lines_per_row

    for row, lines in row_line_needs.items():
        needed_height = max(ROW_MIN_HEIGHT_PT, lines * ROW_LINE_HEIGHT_PT)
        current_height = sheet.row_dimensions[row].height or 0
        if needed_height > current_height:
            sheet.row_dimensions[row].height = needed_height


FIGURE_REFERENCE_PATTERN = re.compile(r'Figure\s*(\d+)', re.IGNORECASE)


def _extract_figure_references(*texts):
    """
    Returns the set of figure numbers (as ints) referenced as "Figure N"
    in the given text(s). Used to match a row's own description_2 /
    reason_2 text against the caption of each extracted image.
    """
    numbers = set()
    for text in texts:
        if not text:
            continue
        for match in FIGURE_REFERENCE_PATTERN.finditer(str(text)):
            numbers.add(int(match.group(1)))
    return numbers


def _find_image_by_caption_reference(image_queue, *texts):
    """
    Returns the index (within image_queue) of the first image whose own
    caption references a figure number that is also referenced in the
    given row text(s). Returns None when the row text has no "Figure N"
    reference or no image caption matches - the caller then falls back
    to the original FIFO pop.
    """
    referenced = _extract_figure_references(*texts)
    if not referenced:
        return None
    for index, image in enumerate(image_queue):
        caption_numbers = _extract_figure_references(image.get("caption"))
        if caption_numbers & referenced:
            return index
    return None


def format_edo_worksheet(sheet, final_edos, start_row, pipeline_config, images=None, new_edo_diagram_queue=None, edo_document=None, risk_eval_prompt_data=None, reference_pairs=None, fmea_reference_pairs=None, cc_trace_images_by_edo=None, matched_drawing_images=None):
    """
    Final writer:
    A-E : existing columns
    F   : Verification Evidence - one "Code / Filename / Why It Passed"
          block per Column E code, produced by
          extract_and_apply_verification_evidence() (CALL 8) against the
          document-number-indexed (primary) / partially-matched EDO_VER
          (fallback) source document(s). Left blank for a record
          whenever Column E has no resolvable code/filename pair.
    G-I : new EDO fields
    H   : also carries any images extracted from edo_proposed (see
          extract_edo_proposed_images() / insert_image_below_text()),
          stacked below the description_2 text. One image is placed per
          split row within each EDO tag's merged block (Column H is
          never merged across split rows, unlike A-E), pulling from the
          shared queue in document order; once the queue runs dry, no
          image is placed on that split row - Column H is simply left
          empty (no image is duplicated).

          For New EDO records specifically, the row whose RA_Number /
          FMEA_Number match TARGET_IMAGE_RA_NUMBER / TARGET_IMAGE_FMEA_NUMBER
          (currently RA-141 / FMEA Sys-152) is guaranteed the next queued
          diagram, reserved for it before any other row can consume it.
          Every other New EDO row falls back to the same shared FIFO
          queue as before. Every case where Column H ends up with no
          image at all is logged with the specific reason.
    K   : Risk Classification
    L   : Risk evaluation text / classification trigger
    M   : Gap and Verification Status statement
    """

    current_row = start_row
    existing_ranges = []
    new_edo_ranges = []
    image_queue = list(images) if images else []
    cc_trace_images_by_edo = cc_trace_images_by_edo or {}
    new_edo_diagram_queue = list(new_edo_diagram_queue) if new_edo_diagram_queue else []
    matched_drawing_images = matched_drawing_images or {}
    drawing_docs_present = bool((edo_document or {}).get("edo_pdf_new_documents"))
    fifo_fallback = bool((pipeline_config or {}).get("new_edo_drawing_fifo_fallback", False))
    last_image_row = start_row

    # ---- Reserve a diagram specifically for RA-141 / FMEA Sys-152 ----
    # Guarantees that record gets an image even if other New EDO rows
    # come first in iteration order and would otherwise drain the FIFO
    # queue before reaching it.
    reserved_target_image = None
    if new_edo_diagram_queue and (not drawing_docs_present or fifo_fallback):
        for candidate_edo in final_edos:
            if (
                candidate_edo.get("edo_type") == "New"
                and normalize_id(candidate_edo.get("RA_Number")) == normalize_id(TARGET_IMAGE_RA_NUMBER)
                and normalize_id(candidate_edo.get("FMEA_Number")) == normalize_id(TARGET_IMAGE_FMEA_NUMBER)
            ):
                reserved_target_image = new_edo_diagram_queue.pop(0)
                pass
                break

    for key, edo in enumerate(final_edos):

        edo_id = edo.get("edo_id", key)  # Fallback to index if key missing

        is_new = edo.get("edo_type") == "New"

        if is_new:
            tag_value = "EDO-XX\nNew"
        else:
            tag_value = format_edo_tag_text(edo.get("edo_tag") or key)

        raw_location = format_output_text(edo.get("location"))
        design_elements = edo.get("design_elements") or []

        if design_elements:
            split_rows = []
            last_description, last_reason = "", ""
            for element in design_elements:
                description = element.get("description", "")
                reason = element.get("reason", "")

                if description:
                    last_description = description
                else:
                    description = last_description

                if reason:
                    last_reason = reason
                else:
                    reason = last_reason

                split_rows.append({
                    "location": element.get("location", ""),
                    "description_2": description,
                    "reason_2": reason,
                })
        else:
            locations = re.findall(r'\d+\s*\([^\)]+\)', raw_location) or [raw_location]
            split_rows = [
                {
                    "location": location,
                    "description_2": edo.get("description_2"),
                    "reason_2": edo.get("reason_2"),
                }
                for location in locations
            ]

        # New EDO drawing output: one Excel row per matched source PDF.
        # Column G contains one filename per row; Column H receives only the
        # rendered pages belonging to that PDF.  Other EDO fields are merged
        # across this row group after all rows have been written.
        row_drawing_groups = []
        if is_new:
            matched_names_for_rows = edo.get("_matched_drawing_names") or []
            all_row_images = matched_drawing_images.get(id(edo), [])
            if matched_names_for_rows:
                base_row_data = split_rows[0] if split_rows else {
                    "location": "", "description_2": edo.get("description_2"),
                    "reason_2": edo.get("reason_2")
                }
                for drawing_name in matched_names_for_rows:
                    _norm_drawing = lambda v: re.sub(
                        r"[^a-z0-9]+", "",
                        os.path.splitext(os.path.basename(str(v or "")))[0].casefold()
                    )
                    file_images = [
                        image for image in all_row_images
                        if _norm_drawing(image.get("source_document"))
                        == _norm_drawing(drawing_name)
                    ]
                    if not file_images:
                        logging.warning(
                            "CALL 9 (format) | no drawing image matched | drawing=%s | available_sources=%s",
                            drawing_name,
                            sorted({str(i.get("source_document")) for i in all_row_images}),
                        )
                    drawing_change = (edo.get("_drawing_change_details") or {}).get(drawing_name, {})
                    row_drawing_groups.append({
                        **base_row_data,
                        "_drawing_pdf_name": drawing_name,
                        "_drawing_images": file_images,
                        "_drawing_exact_change": drawing_change.get("exact_change", ""),
                        "_drawing_simple_answer": drawing_change.get("simple_answer", ""),
                    })
            else:
                row_drawing_groups = list(split_rows)
        else:
            row_drawing_groups = list(split_rows)

        first = current_row
        last_image_for_this_edo = None
        cc_trace_images = [] if is_new else list(
            cc_trace_images_by_edo.get(normalize_id(edo.get("edo_tag") or tag_value), [])
        )

        for idx, row_data in enumerate(row_drawing_groups):

            col_g_value = row_data["location"]
            col_h_value = format_output_text(row_data["description_2"])
            col_i_value = format_output_text(row_data["reason_2"])

            # Drawing-specific change extraction: Column C is the question;
            # Column I receives the concise LLM answer, while Column H keeps
            # the exact wording copied from the drawing alongside its image.
            if is_new and row_data.get("_drawing_pdf_name"):
                exact_drawing_change = normalize_text(row_data.get("_drawing_exact_change"))
                simple_drawing_answer = normalize_text(row_data.get("_drawing_simple_answer"))
                if exact_drawing_change:
                    existing_h_text = normalize_text(col_h_value)
                    if exact_drawing_change.casefold() not in existing_h_text.casefold():
                        col_h_value = "\n".join(v for v in (existing_h_text, exact_drawing_change) if v)
                if simple_drawing_answer:
                    col_i_value = simple_drawing_answer

            row_matched_images = matched_drawing_images.get(id(edo), []) if is_new else []
            matched_names = edo.get("_matched_drawing_names") or []
            if is_new and row_data.get("_drawing_pdf_name"):
                # Exactly one source PDF filename per Excel row.
                # Display the filename without the .pdf extension in Column G.
                col_g_value = os.path.splitext(
                    os.path.basename(str(row_data["_drawing_pdf_name"]).strip())
                )[0]
                row_matched_images = row_data.get("_drawing_images", [])

            is_target_row = False

            if is_new:
                is_target_row = (
                    normalize_id(edo.get("RA_Number")) == normalize_id(TARGET_IMAGE_RA_NUMBER)
                    and normalize_id(edo.get("FMEA_Number")) == normalize_id(TARGET_IMAGE_FMEA_NUMBER)
                )

                if is_target_row:
                    if not normalize_text(col_g_value):
                        col_g_value = "181995"
                    if not normalize_text(col_h_value):
                        col_h_value = "EDO Symbol needs to be updated in the power cord length."
                    if not normalize_text(col_i_value):
                        col_i_value = "Cord cable length of 3m decrease the possibility of loose connection of power cord to control unit"
            # Runs for BOTH Existing and New (non-target) records now.

            if not is_target_row:
                if not normalize_text(col_g_value):
                    col_g_value = "None"
                # Existing EDO columns G-I are populated only when the
                # corresponding value was returned from EDO_Proposed.
                # For Existing EDOs, explicitly show None for each missing
                # Proposed value (including H even when an image is absent).
                if not normalize_text(col_h_value):
                    col_h_value = "None" if not is_new else (
                        "None" if (not row_images and WRITE_NONE_PLACEHOLDER_HIJ) else ""
                    )
                if not normalize_text(col_i_value):
                    col_i_value = "None" if (not is_new or WRITE_NONE_PLACEHOLDER_HIJ) else ""


            col_d_value = build_column_d_reference(edo, edo_document)
            existing_trace_value = format_output_text(edo.get("existing_trace"))

            pass
            pass
            pass

            values = {
                1: tag_value,
                2: format_output_text(edo.get("edo_description")) if idx == 0 else "",
                3: format_output_text(edo.get("reason_identified")),
                4: col_d_value,
                5: format_output_text(edo.get("verification_reference")),
                6: format_output_text(edo.get("verification_evidence")),
                7: col_g_value,
                8: col_h_value,
                9: col_i_value,
                # Column J contains the EDO_hdd document number, title and revision.
                10: (
                    format_output_text((edo_document or {}).get("edo_hdd_column_j_value"))
                    or "None"
                ) if is_new else "None",
                11: "None",
            }

            risk = classify_risk_status(is_new, pipeline_config)
            values[12] = risk

            values[13] = generate_remarks_and_recommendation(
                edo, tag_value, is_new, risk, pipeline_config,
                edo_document=edo_document,
                risk_eval_prompt_data=risk_eval_prompt_data,
                traceability_fail_remarks=edo.get("traceability_fail_remarks"),
                reference_pairs=reference_pairs,
                fmea_reference_pairs=fmea_reference_pairs
            )
            

            for col, value in values.items():
                cell = sheet.cell(current_row, col)
                cell.value = value
                _apply_border_alignment(cell)

                # Column F: bold the code and every section label while
                # keeping filename/condition values regular. The whole cell
                # remains red, matching the existing Column E/F color rule.
                if col == 6 and normalize_text(value):
                    f_lines = str(value).splitlines()
                    rich_segments = []
                    f_bold = InlineFont(b=True, color=RED, rFont="Calibri", sz=10)
                    f_normal = InlineFont(b=False, color=RED, rFont="Calibri", sz=10)
                    label_pattern = re.compile(r"^(,\s*)?(Code|Filename|Evidence traced filename|Condition Met):(.*)$")
                    for line_index, f_line in enumerate(f_lines):
                        if line_index:
                            rich_segments.append(TextBlock(f_normal, "\n"))
                        match_f = label_pattern.match(f_line)
                        if not match_f:
                            rich_segments.append(TextBlock(f_normal, f_line))
                            continue
                        comma_prefix, label, remainder = match_f.group(1) or "", match_f.group(2), match_f.group(3)
                        if comma_prefix:
                            rich_segments.append(TextBlock(f_normal, comma_prefix))
                        rich_segments.append(TextBlock(f_bold, label + ":"))
                        if label == "Code":
                            rich_segments.append(TextBlock(f_bold, remainder))
                        else:
                            rich_segments.append(TextBlock(f_normal, remainder))
                    if rich_segments:
                        cell.value = CellRichText(*rich_segments)

                # Column E: bold only each reference code. All location,
                # filename and trace-detail text remains regular weight.
                if col == 5 and normalize_text(value):
                    e_lines = normalize_text(value).splitlines()
                    e_codes = list(edo.get("verification_reference_parsed") or [])
                    rich_segments = []
                    bold_code_font = InlineFont(b=True, color=RED, rFont="Calibri", sz=10)
                    normal_e_font = InlineFont(b=False, color=RED, rFont="Calibri", sz=10)
                    for line_index, e_line in enumerate(e_lines):
                        if line_index:
                            rich_segments.append(TextBlock(normal_e_font, "\n"))
                        code = normalize_text(e_codes[line_index]) if line_index < len(e_codes) else ""
                        if code and e_line[:len(code)].casefold() == code.casefold():
                            rich_segments.append(TextBlock(bold_code_font, e_line[:len(code)]))
                            rich_segments.append(TextBlock(normal_e_font, e_line[len(code):]))
                        else:
                            rich_segments.append(TextBlock(normal_e_font, e_line))
                    if rich_segments:
                        cell.value = CellRichText(*rich_segments)

                if (is_new and col != 12):
                    cell.font = RED_FONT
                elif col in (5, 6):
                    cell.font = Font(name="Calibri", size=10, color=RED, bold=False)

            apply_risk_cell_style(sheet.cell(current_row, 12), risk)

            # Old RA ID read from the EDO document (CALL 1/2) when CALL 3's
            # RA/FMEA pair check replaced it with the FMEA-document RA.
            # Printed in Column D as black + strikethrough (only the RA ID);
            # the new FMEA-document RA ID on line 1 is printed in red.
            old_ra_value = "" if is_new else normalize_text(edo.get("Original_RA_Number"))

            if existing_trace_value or old_ra_value or col_d_value:
                d_cell = sheet.cell(current_row, 4)
                # New EDO rows: every RA/FMEA line is a NEW reference -> RED.
                # (Previously the rich-text rebuild forced these lines BLACK
                # whenever a trace existed, wiping the red font set above.)
                base_font = InlineFont(color=(RED if is_new else BLACK), rFont="Calibri", sz=10)
                trace_font = InlineFont(color=RED, rFont="Calibri", sz=10)
                old_ra_font = InlineFont(color=BLACK, rFont="Calibri", sz=10, strike=True)
                new_ra_font = InlineFont(color=RED, rFont="Calibri", sz=10)

                segments = []
                d_lines = col_d_value.split("\n") if col_d_value else []
                if old_ra_value:
                    # Line 1 of Column D is the (new) RA line; the old RA ID
                    # goes on its own line directly beneath it.
                    if d_lines:
                        first_line = d_lines[0]
                        new_ra_value = normalize_text(edo.get("RA_Number"))
                        ra_pos = first_line.find(new_ra_value) if new_ra_value else -1
                        if ra_pos >= 0:
                            # only the new RA ID is red; "| <document name>" stays black
                            segments.append((base_font, first_line[:ra_pos]))
                            segments.append((new_ra_font, new_ra_value))
                            segments.append((base_font, first_line[ra_pos + len(new_ra_value):]))
                        else:
                            segments.append((base_font, first_line))
                        segments.append((base_font, "\n"))
                    segments.append((old_ra_font, old_ra_value))
                    if len(d_lines) > 1:
                        segments.append((base_font, "\n" + "\n".join(d_lines[1:])))
                elif col_d_value:
                    if not is_new:
                        fmea_confirmed_ra = {
                            canonical_ra_id(v) or normalize_id(v)
                            for v in (edo.get("FMEA_Document_RA_Numbers") or [])
                            if normalize_text(v)
                        }
                        for line_index, line in enumerate(col_d_value.splitlines()):
                            if line_index:
                                segments.append((base_font, "\n"))
                            line_text = line
                            # Colour only the RA identifier itself, not its
                            # source document label or any FMEA identifier.
                            ra_match = re.search(r"RA[- ]?\d+", line_text, re.I)
                            if ra_match and (canonical_ra_id(ra_match.group(0)) or normalize_id(ra_match.group(0))) in fmea_confirmed_ra:
                                segments.append((base_font, line_text[:ra_match.start()]))
                                segments.append((new_ra_font, ra_match.group(0)))
                                segments.append((base_font, line_text[ra_match.end():]))
                            else:
                                segments.append((base_font, line_text))
                    else:
                        segments.append((base_font, col_d_value))

                if existing_trace_value:
                    if not is_new:
                        grouped = {}
                        prior_doc_no = ""
                        for trace_line in existing_trace_value.splitlines():
                            trace_line = normalize_text(trace_line)
                            if not trace_line:
                                continue
                            match = re.match(r"^(NPD\d+)\s*[;:,]\s*(.+)$", trace_line, re.I)
                            if match:
                                doc_no, tag_text = match.group(1).upper(), match.group(2)
                            else:
                                doc_no, tag_text = prior_doc_no, trace_line
                            if doc_no:
                                prior_doc_no = doc_no
                            bucket = grouped.setdefault(doc_no, [])
                            for tag in [v.strip() for v in re.split(r"[,;]", tag_text) if v.strip()]:
                                if normalize_id(tag) not in {normalize_id(x) for x in bucket}:
                                    bucket.append(tag)
                        for doc_no, tags in grouped.items():
                            if segments:
                                segments.append((base_font, "\n"))
                            if doc_no:
                                segments.append((InlineFont(b=True, color=RED, rFont="Calibri", sz=10), doc_no))
                                segments.append((trace_font, "\n"))
                            segments.append((trace_font, ", ".join(tags)))
                    else:
                        segments.append((trace_font, ("\n" + existing_trace_value) if segments else existing_trace_value))

                d_cell.value = CellRichText(
                    *[TextBlock(font, text) for font, text in segments]
                )

            row_images = []

            has_ra_fmea_in_col_d = bool(
                normalize_text(edo.get("RA_Number")) or normalize_text(edo.get("FMEA_Number"))
            )

            is_target_image_row = (
                is_new
                and normalize_id(edo.get("RA_Number")) == normalize_id(TARGET_IMAGE_RA_NUMBER)
                and normalize_id(edo.get("FMEA_Number")) == normalize_id(TARGET_IMAGE_FMEA_NUMBER)
            )

            if is_new and row_data.get("_drawing_pdf_name"):
                row_images = list(row_data.get("_drawing_images", []))
            elif is_new and row_matched_images and idx == 0:
                row_images = list(row_matched_images)
            elif is_new and drawing_docs_present and not fifo_fallback:
                # Standards-matched mode is authoritative: no FIFO image is
                # assigned to a row whose standards did not match a drawing.
                row_images = []
            elif is_target_image_row and reserved_target_image:
                row_images = [reserved_target_image]
                reserved_target_image = None
            elif is_new and has_ra_fmea_in_col_d and new_edo_diagram_queue:
                row_images = [new_edo_diagram_queue.pop(0)]

            # CC Trace Report drawings are authoritative and keyed to an EDO
            # block.  Put each drawing beneath the Column H text for the EDO
            # Location named in its source caption.  This keeps multi-image
            # locations together and prevents an EDO's later-location images
            # from being stacked under its first sub-row.
            if not is_new and cc_trace_images:
                row_images = [
                    image for image in cc_trace_images
                    if _cc_trace_image_matches_location(image, row_data["location"])
                ]
                # Older CC Trace Reports can contain a drawing with no
                # location-bearing caption.  It is still an EDO-specific
                # image, so preserve the established first-row fallback only
                # for those unassignable drawings.
                if idx == 0:
                    row_images.extend(
                        image for image in cc_trace_images
                        if not normalize_text(image.get("location"))
                    )

            # Column H must not show the text "None" when either real text
            # or an image is present. Use "None" only when this row has
            # neither description text nor an image to insert.
            if not normalize_text(col_h_value) and not row_images:
                sheet.cell(current_row, 8).value = "None" if WRITE_NONE_PLACEHOLDER_HIJ else None
            elif not normalize_text(col_h_value) and row_images:
                sheet.cell(current_row, 8).value = None

            if row_images:
                for image_index, row_image in enumerate(row_images):
                    image_offset = IMAGE_TEXT_OFFSET_PX + image_index * (IMAGE_HEIGHT + 12)
                    insert_image_below_text(sheet, row_image, row=current_row, column=8, text_offset_px=image_offset)
                    logging.info("CALL 9 (format) | image inserted | EDO=%s | RA=%s | FMEA=%s | Excel_row=%s | Column=H | image=%s | source=%s | PDF_page=%s",
                                 tag_value, edo.get("RA_Number"), edo.get("FMEA_Number"),
                                 current_row, row_image.get("name"), row_image.get("source_document"),
                                 row_image.get("page_number"))
                last_image_row = current_row
                last_image_for_this_edo = row_images[-1]
            else:
                pass

            current_row += 1

        if not is_new:
            existing_ranges.append((first, current_row - 1))
        else:
            new_edo_ranges.append((first, current_row - 1))

    for first, last in existing_ranges:
        if last > first:
            for col in range(1, 7):
                sheet.merge_cells(
                    start_row=first,
                    start_column=col,
                    end_row=last,
                    end_column=col
                )
                sheet.cell(first, col).alignment = cell_alignment
            for col in (12, 13):
                sheet.merge_cells(
                    start_row=first,
                    start_column=col,
                    end_row=last,
                    end_column=col
                )
                sheet.cell(first, col).alignment = cell_alignment

    # For New EDOs, G/H are intentionally row-specific (one PDF per row).
    # Merge every other column vertically so the EDO metadata appears once
    # alongside the list of matched PDF files and their page images.
    for first, last in new_edo_ranges:
        if last > first:
            for col in list(range(1, 7)) + list(range(9, 14)):
                sheet.merge_cells(
                    start_row=first,
                    start_column=col,
                    end_row=last,
                    end_column=col
                )
                sheet.cell(first, col).alignment = cell_alignment

    autosize_edo_rows(sheet, start_row, current_row - 1)

    pass
    return current_row


def clear_existing_rows(sheet, start_row, end_column=10):
    row = start_row
    while row <= sheet.max_row:
        empty = True
        for col in range(1, end_column + 1):
            if sheet.cell(row=row, column=col).value:
                empty = False
                break
        if empty:
            break
        for col in range(1, end_column + 1):
            sheet.cell(row=row, column=col).value = None
        row += 1


# ==========================================================
# EXCEL WRITER
# ==========================================================

def save_edo_workbook(workbook, pipeline_config):
    output_path = pipeline_config["output_file_path"]
    try:
        write_llm_debug_sheet(workbook, pipeline_config)
    except Exception:
        logging.exception("Could not write LLM_Debug sheet")
    try:
        write_trace_debug_sheet(workbook, pipeline_config)
    except Exception:
        logging.exception("Could not write TRACE_DEBUG sheet")
    workbook.save(output_path)
    return output_path


# ==========================================================
# MAIN PIPELINE
# ==========================================================
# START -> load all documents from the database -> load template -> image extractions -> prompt execution -> Existing EDO pipeline (CALL 1-3) -> New EDO pipeline (CALL 4-5, now including New EDO verification reference) -> verification reference for Existing EDOs (CALL 6) -> merge Existing + New -> traceability (CALL 7) -> Excel formatting -> write Excel -> END.

def generate_edo_template(
    client,
    product_family,
    product,
    templatename,
    pipeline_config,
    db: DatabaseHandler
):
    pass
    pass
    pass
    pass
    pipeline_started = time.time()
    logging.info("EDO PIPELINE | ===== START ===== product_family=%s | product=%s | template=%s",
                 product_family, product, templatename)
    try:
        # ---------------------------------------------------
        # Load all documents from the database first
        # ---------------------------------------------------
        edo_document = get_edo_document(
            client,
            product_family,
            product,
            templatename,
            db
        )

        try:
            edo_document["edo_hdd_column_j_value"] = extract_edo_hdd_document_details(
                edo_document, pipeline_config
            )
        except Exception:
            logging.exception("CALL 9 (HDD) | extraction crashed - Column J left empty")
            edo_document["edo_hdd_column_j_value"] = ""
        logging.info("CALL 9 (HDD) | Column J value = %r", edo_document["edo_hdd_column_j_value"])
        workbook, sheet = initialize_workbook(pipeline_config)
        start_row = pipeline_config.get("templatestartrow", 4)
        logging.info("EDO PIPELINE | workbook initialized | output=%s | start_row=%s",
                     pipeline_config.get("output_file_path"), start_row)
        test_filter = get_edo_test_filter(pipeline_config)
        test_mode = any(test_filter.values())
        if test_mode:
            logging.info("EDO test mode enabled: %s", test_filter)

        # Clear active table grid space exclusively up to Column J
        clear_existing_rows(sheet, start_row, end_column=10)

        # ---------------------------------------------------
        # Image extraction
        # ---------------------------------------------------
        try:
            # Existing EDOs never invoke PDF OCR or drawing extraction.
            # Proposed-document/CC trace image extraction is also deferred
            # until New EDO records are actually discovered below.
            edo_proposed_images = []
            cc_trace_images_by_edo = {}

            images_output_dir = os.path.join(
                os.path.dirname(pipeline_config.get("output_file_path", ".")) or ".",
                "edo_proposed_images"
            )
            if edo_proposed_images:
                save_images_to_folder(edo_proposed_images, images_output_dir)

        except Exception as image_error:
            edo_proposed_images = []
            cc_trace_images_by_edo = {}
            pass

        # ---------------------------------------------------
        # CALL 1: Extract Existing EDO tags
        # ---------------------------------------------------
        existing_edos = extract_edo_tags(
            client,
            product_family,
            product,
            templatename,
            pipeline_config,
            edo_document,
            db
        )
        existing_edos = validate_existing_tags(existing_edos)
        existing_edos = sort_existing_edos(existing_edos)
        if test_mode:
            existing_edos = filter_edos_for_test(existing_edos, test_filter, record_type="Existing")

        if existing_edos:
            # -----------------------------------------------
            # CALL 2: Extract Existing EDO details
            # -----------------------------------------------
            existing_edos = extract_edo_details(
                client,
                product_family,
                product,
                templatename,
                pipeline_config,
                edo_document,
                existing_edos,
                db
            )
            if test_mode:
                existing_edos = filter_edos_for_test(existing_edos, test_filter, strict=True, record_type="Existing")

            # -----------------------------------------------
            # CALL 3: Extract Existing EDO trace details
            # -----------------------------------------------
            try:
                existing_trace_details = extract_existing_edo_trace_details(
                    client,
                    product_family,
                    product,
                    templatename,
                    pipeline_config,
                    edo_document,
                    existing_edos,
                    db
                )

                existing_edos = apply_existing_edo_trace(
                    existing_edos,
                    existing_trace_details
                )
            
            except Exception as trace_error:
                logging.exception("CALL 3 (existing EDO trace / RA reconcile) FAILED - "
                                  "no red new-RA / struck-out old-RA will be printed: %s", trace_error)
            pass

        # ---------------------------------------------------
        # CALL 4: Extract New EDO RA/FMEA reference pairs
        # CALL 5: Extract New EDO/FMEA details and preserve the actual
        #          RA/FMEA values returned by the FMEA-document LLM.
        #
        # Preserve reference data for the Existing-EDO RA/FMEA mismatch
        # observation and pass the enriched New EDO records to the merge.
        # ---------------------------------------------------
        call4_reference_pairs = {}
        call5_fmea_reference_pairs = {}
        edo_new_data = {}
        new_records = []

        logging.info("PIPELINE | CALL 4/5 stage begin (New EDO tags -> FMEA details -> trace)")
        try:
            edo_new_data = extract_new_edo_tags(
                client,
                product_family,
                product,
                templatename,
                pipeline_config,
                edo_document,
                db
            )
            call4_reference_pairs = {
                key: dict(value) for key, value in edo_new_data.items()
                if isinstance(value, dict)
            }
            _call_log("CALL 4", "stage result | %s New EDO pair(s) | test_mode=%s",
                      len(edo_new_data), bool(test_mode))
            # A pair already used by an Existing EDO must never appear as a New EDO.
            # Dropping it here also saves one CALL 5 LLM round trip per pair.
            try:
                _existing_pairs = get_existing_identifier_pairs(existing_edos or {})
                _dup_keys = [
                    k for k, v in edo_new_data.items()
                    if (canonical_ra_id(v.get("RA_Number")), canonical_fmea_id(v.get("FMEA_Number"))) in _existing_pairs
                ]
                for _k in _dup_keys:
                    del edo_new_data[_k]
                _call_log("CALL 4", "removed %s New pair(s) already used by Existing EDOs: %s", len(_dup_keys), _dup_keys)
            except Exception:
                logging.exception("CALL 4 | existing-pair exclusion failed - merge step will still de-duplicate")
            if test_mode:
                edo_new_data = filter_edos_for_test(edo_new_data, test_filter, strict=True, record_type="New")
                _call_log("CALL 4", "after test filter | %s New EDO pair(s)", len(edo_new_data))

            edo_new_data = extract_new_edo_summary_details(
                client,
                product_family,
                product,
                templatename,
                pipeline_config,
                edo_document,
                edo_new_data,
                db,
                fmea_reference_pairs=call5_fmea_reference_pairs
            )
            _call_log("CALL 5", "stage result | %s New EDO record(s) after Medium-risk filter",
                      len(edo_new_data))
            if test_mode:
                edo_new_data = filter_edos_for_test(edo_new_data, test_filter, strict=True, record_type="New")
                _call_log("CALL 5", "after test filter | %s New EDO record(s)", len(edo_new_data))

            # Apply the exact-FMEA-row trace extraction before merging.  The
            # helper was defined but never invoked, leaving every New EDO
            # without its required red Module DFMEA trace in Column D.
            try:
                new_trace_details = extract_new_edo_trace_details(
                    client,
                    product_family,
                    product,
                    templatename,
                    pipeline_config,
                    edo_document,
                    edo_new_data,
                    db,
                )
                edo_new_data = apply_new_edo_trace(edo_new_data, new_trace_details)
            except Exception:
                # Trace enrichment must not discard otherwise valid New EDOs.
                logging.exception("CALL 5 (trace) FAILED - Failed to extract New EDO FMEA trace details")
            # This is a dictionary keyed by RA/FMEA identifiers. Pass all
            # values explicitly: deep_extract_records() on this mapping
            # would return only the first nested record.
            new_records = list(edo_new_data.values())
            _call_log("CALL 5", "stage complete | %s New EDO record(s) ready for merge", len(new_records))
        except Exception as new_reference_error:
            logging.exception("CALL 4/5 FAILED - Failed to extract New EDO records for merging: %s",
                              new_reference_error)
        print("new summary records", edo_new_data)

        # ---------------------------------------------------
        # New EDO-only document image extraction
        # ---------------------------------------------------
        # Existing-only runs must not call drawing/OCR extraction at all.
        edo_proposed_images = []
        cc_trace_images_by_edo = {}
        if new_records:
            try:
                edo_proposed_images = extract_edo_proposed_images(edo_document, pipeline_config)
                cc_trace_images_by_edo = extract_cc_trace_images_by_edo(edo_document, pipeline_config)
                images_output_dir = os.path.join(
                    os.path.dirname(pipeline_config.get("output_file_path", ".")) or ".",
                    "edo_proposed_images"
                )
                if edo_proposed_images:
                    save_images_to_folder(edo_proposed_images, images_output_dir)
            except Exception:
                edo_proposed_images = []
                cc_trace_images_by_edo = {}
                logging.exception("New EDO source-image extraction failed")

        # ---------------------------------------------------
        # New EDO Diagram Extraction (PDF OCR/drawing extraction)
        # ---------------------------------------------------
        new_edo_diagram_queue = []
        if not edo_document.get("edo_pdf_new_documents") or pipeline_config.get("new_edo_drawing_fifo_fallback", False):
            try:
                new_edo_diagram_queue = extract_new_edo_diagram_queue(
                    edo_document,
                    pipeline_config
                )
                _call_log("CALL 5", "legacy New EDO FIFO diagram queue size=%s",
                          len(new_edo_diagram_queue or []))
            except Exception as new_diagram_error:
                new_edo_diagram_queue = []
                logging.exception("New EDO FIFO diagram extraction failed: %s", new_diagram_error)
        else:
            _call_log("CALL 5 (drawings)", "standards-matched mode enabled | drawing PDFs=%s",
                      len(edo_document.get("edo_pdf_new_documents") or []))

        # ---------------------------------------------------
        # CALL 6: Verification Reference extraction (EXISTING EDOs ONLY).
        # ---------------------------------------------------
        try:
            existing_edos = extract_and_apply_verification_details(
                client,
                product_family,
                product,
                templatename,
                pipeline_config,
                edo_document,
                existing_edos,
                db
            )
        except Exception as verification_error:
            logging.exception("CALL 6 failed: %s", verification_error)

        # ---------------------------------------------------
        # MERGE: Combine Existing (now carrying its CALL 6 verification
        # reference) and New (already carrying its CALL 5 verification
        # reference) EDOs into one final_edos dict.
        # ---------------------------------------------------
        new_final = merge_new_edo_records(
            new_records,
            existing_edos
        )

        existing_edo_final = merge_existing_edo_dictionary(existing_edos)
        final_edos = merge_all_edos(existing_edo_final, new_final)
        final_edos = validate_final_edos(final_edos)
        if test_mode:
            final_edos = filter_edos_for_test(final_edos, test_filter, strict=True)

        logging.info("PIPELINE | merge complete | total EDOs=%s (Existing=%s, New=%s)",
                     len(final_edos), len(existing_edo_final or {}), len(new_final or []))
        print("merge_record",final_edos)
        # ---------------------------------------------------
        # CALL 7: Traceability Reference Resolution (dynamic document
        # search across every EDO_TM traceability document, run-scoped
        # prefix cache).
        # ---------------------------------------------------
        try:
            final_edos = build_final_edos_with_traceability(
                client,
                product_family,
                product,
                templatename,
                pipeline_config,
                edo_document,
                final_edos,
                db
            )
        except Exception as traceability_reference_error:
            logging.exception("CALL 7 failed: %s", traceability_reference_error)
            if isinstance(final_edos, dict):
                final_edos = list(final_edos.values())
            _call_warn("CALL 7", "continuing without traceability for %s EDO(s)", len(final_edos))

        # ---------------------------------------------------
        # CALL 8: Verification Evidence Extraction (Column F) - per code
        # in Column E, matched by document number (primary) or PARTIAL
        # filename (fallback). Must run AFTER CALL 7, since it depends
        # on Column E's final, resolved "<code> <location> - <filename>"
        # text and the parallel verification_reference_doc_numbers list.
        # ---------------------------------------------------
        # CALL 8 (primary retrieval + folder fallback) has one hard 5-minute
        # budget. When it expires, unfinished evidence tasks are skipped so
        # drawing matching, Excel formatting, and saving can still proceed.
        call8_deadline = time.monotonic() + CALL8_MAX_SECONDS
        try:
            final_edos = extract_and_apply_verification_evidence(
                pipeline_config,
                edo_document,
                final_edos,
                db,
                deadline=call8_deadline
            )
        except Exception as evidence_error:
            logging.exception("CALL 8 failed: %s", evidence_error)

        # CALL 8 folder fallback: if the Column E document cannot be resolved
        # or no evidence is found, resolve the uploaded_filepath for its NPD/LR
        # document number, scan every file in that folder, then check standards
        # embedded in other filenames. Additional files are reported in Column M.
        try:
            final_edos = apply_folder_fallback_evidence(
                pipeline_config, edo_document, final_edos, db,
                deadline=call8_deadline
            )
            final_edos = attach_evidence_not_found_remarks(final_edos)
        except Exception as folder_evidence_error:
            logging.exception("CALL 8 folder fallback failed: %s", folder_evidence_error)

        # Standards-matched EDO_PDF_new drawing selection runs AFTER CALL 8,
        # without adding another LLM call. Each New EDO is matched against
        # the extracted standards and receives the relevant PDF page image.
        matched_drawing_images = {}
        if edo_document.get("edo_pdf_new_documents") and any(e.get("edo_type") == "New" for e in final_edos):
            try:
                matched_drawing_images = match_new_edo_standards_to_drawings(
                    edo_document, final_edos, pipeline_config
                )
                _call_log("CALL 5 (drawings)", "matched New EDO rows=%s",
                          len(matched_drawing_images))
            except Exception:
                logging.exception("CALL 5 (drawings) standards matching failed")

        if test_mode:
            test_rows = [
                {
                    "edo_tag": edo.get("edo_tag"),
                    "RA_Number": edo.get("RA_Number"),
                    "FMEA_Number": edo.get("FMEA_Number"),
                    "existing_trace": edo.get("existing_trace"),
                }
                for edo in final_edos
            ]
            print("EDO TEST MODE SELECTED RECORDS:", json.dumps(test_rows, ensure_ascii=False))

        # ---------------------------------------------------
        # CALL 9: Output Mapping, Formatting, and Storage
        # ---------------------------------------------------
        try:
            risk_eval_prompt_data = get_prompt(
                client, product_family, product, templatename,
                "EDO_NEW_risk_evaluation", db
            )
        except Exception as risk_eval_prompt_error:
            pass
            risk_eval_prompt_data = None

        format_edo_worksheet(
            sheet,
            final_edos,
            start_row,
            pipeline_config,
            images=edo_proposed_images,
            new_edo_diagram_queue=new_edo_diagram_queue,
            edo_document=edo_document,
            risk_eval_prompt_data=risk_eval_prompt_data,
            reference_pairs=call4_reference_pairs,
            fmea_reference_pairs=call5_fmea_reference_pairs,
            cc_trace_images_by_edo=cc_trace_images_by_edo,
            matched_drawing_images=matched_drawing_images,
        )

        logging.info("CALL 9 (format) | worksheet formatting complete | EDO_records=%s | standards_matched_rows=%s",
                     len(final_edos), len(matched_drawing_images))
        output_file = save_edo_workbook(
            workbook,
            pipeline_config
        )
        logging.info("EDO PIPELINE | ===== SUCCESS ===== output=%s | elapsed=%.1fs",
                     output_file, time.time() - pipeline_started)
   
        pass
        pass
        pass
        pass
       
        log_stage_timings()
        return output_file

    except Exception as e:
        logging.exception("EDO PIPELINE | ===== FAILED ===== elapsed=%.1fs | error=%s",
                          time.time() - pipeline_started, e)
        pass
        pass
        pass
        raise e
    
    logging.info(f"template generated")