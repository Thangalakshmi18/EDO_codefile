from __future__ import annotations

import copy
import json
import logging
import os
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Dict, Iterable, List, Mapping, MutableMapping, Optional, Sequence, Tuple

import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

LOGGER = logging.getLogger(__name__)

VALID_REFERENCE_STATUSES = {"Existing", "New", "Extra"}
VALID_VERIFICATION_STATUSES = {"Pass", "Fail", "Not Applicable", "Unverified"}
VALID_RISK_CLASSIFICATIONS = {"Low", "Medium", "High"}

# Columns A-F are now source-validated. Keep the downstream stages enabled so
# the default bulk run generates the complete template. Set this to False for
# an A-F-only diagnostic run.
ENABLE_CALLS_5_TO_7 = True

# Process each applicable EDO independently by default. This keeps CALL-2,
# CALL-3, and CALL-4 inputs/results isolated per EDO and avoids cross-EDO
# reference contamination. Bulk mode remains available only as an explicit
# pipeline_config["sop"]["bulk_llm_calls"] opt-in.
ENABLE_BULK_LLM_CALLS = False
# CALL-1 remains one request and CALL-2 is one bulk request for all EDOs.
# Source-row validation is retained to prevent model truncation or invented IDs.
ENABLE_LLM_CALLS_1_AND_2 = True
DEFAULT_MAX_CONCURRENT_EVIDENCE_CALLS = 4
DEFAULT_BULK_MAX_EDOS = 10
DEFAULT_BULK_MAX_TRACE_REQUESTS = 20
DEFAULT_BULK_MAX_EVIDENCE_TARGETS = 10
DEFAULT_EMBEDDING_QUERY_MAX_CHARS = 6000

DB_PROMPT_NAMES = {
    "call_1": {
        "prompt_name": "SOP_CALL_1_APPLICABLE_EDOS",
        "checkpoint": "CALL-1", "fulltext": "Yes", "max_results": 100,
    },
    "call_2": {
        "prompt_name": "SOP_CALL_2_EDO_DETAILS",
        "checkpoint": "CALL-2", "fulltext": "No", "max_results": 25,
    },
    "call_3": {
        "prompt_name": "SOP_CALL_3_RAS_REFERENCES",
        "checkpoint": "CALL-3", "fulltext": "No", "max_results": 25,
    },
    "call_4": {
        "prompt_name": "SOP_CALL_4_DID_REFERENCES",
        "checkpoint": "CALL-4", "fulltext": "No", "max_results": 25,
    },
    "call_5_rtm": {
        "prompt_name": "SOP_CALL_5_RTM_TRACE",
        "checkpoint": "CALL-5-RTM", "fulltext": "No", "max_results": 25,
    },
    "call_5_evidence": {
        "prompt_name": "SOP_CALL_5_VERIFICATION_EVIDENCE",
        "checkpoint": "CALL-5-EVIDENCE", "fulltext": "No", "max_results": 25,
    },
    "call_6": {
        "prompt_name": "SOP_CALL_6_RISK_CLASSIFICATION",
        "checkpoint": "CALL-6", "fulltext": "No", "max_results": None,
    },
    "call_7": {
        "prompt_name": "SOP_CALL_7_RECOMMENDATION_REMARKS",
        "checkpoint": "CALL-7", "fulltext": "No", "max_results": None,
    },
}


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return text.replace("\u00a0", " ").replace("\u2007", " ").replace("\u202f", " ").strip()


def _normalized_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "_", normalize_text(value).casefold()).strip("_")


def _first_value(record: Mapping[str, Any], *aliases: str) -> Any:
    normalized = {_normalized_key(key): value for key, value in record.items()}
    for alias in aliases:
        key = _normalized_key(alias)
        if key in normalized and normalize_text(normalized[key]):
            return normalized[key]
    return ""


def _clean_json_response(response: Any) -> str:
    text = normalize_text(response)
    text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```$", "", text)
    return text.strip()


def parse_json_response(response: Any) -> Any:
    """Parse model JSON while retaining the EDO generator's fenced-JSON tolerance."""
    cleaned = _clean_json_response(response)
    if not cleaned:
        return {}
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"(\{.*\}|\[.*\])", cleaned, flags=re.DOTALL)
        if match:
            try:
                return json.loads(match.group(1))
            except json.JSONDecodeError:
                pass
        raise ValueError("The LLM response was not valid JSON.")


def _as_list(value: Any) -> List[Any]:
    if value is None or value == "":
        return []
    if isinstance(value, list):
        return value
    if isinstance(value, (tuple, set)):
        return list(value)
    return [value]


def _batches(values: Sequence[Any], size: int) -> Iterable[List[Any]]:
    batch_size = max(1, int(size))
    for start in range(0, len(values), batch_size):
        yield list(values[start:start + batch_size])


def _as_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    return normalize_text(value).casefold() in {"true", "yes", "1"}


def _records_from(data: Any, *container_names: str) -> List[Dict[str, Any]]:
    if isinstance(data, list):
        return [item for item in data if isinstance(item, dict)]
    if not isinstance(data, dict):
        return []
    normalized_targets = {_normalized_key(name) for name in container_names}
    for key, value in data.items():
        if _normalized_key(key) in normalized_targets:
            if isinstance(value, dict):
                return [value]
            if isinstance(value, list):
                return [item for item in value if isinstance(item, dict)]
    return [data]


def extract_document_ids(value: Any) -> List[str]:
    seen: set[str] = set()
    result: List[str] = []
    for document_id in re.findall(r"(?<!\d)(\d{8})(?!\d)", normalize_text(value)):
        if document_id not in seen:
            seen.add(document_id)
            result.append(document_id)
    return result


def extract_reference_document_ids_from_headers(documents: Sequence[Any]) -> Dict[str, str]:
    """Extract DID/RAS document numbers from EDO-list column headers.

    The Excel extractors used by AIRACommon and the portal emit headers as
    markdown, tab-separated text, or repeated ``Header: value`` row labels.
    The bounded patterns support all three without treating IDs from row data
    as DID/RAS source-document configuration.
    """
    text = "\n".join(normalize_text(document) for document in documents)
    result: Dict[str, str] = {}
    patterns = {
        "DID_doc_num": r"(?i)\bDID\s*(?:ref(?:erence)?(?:\s+ID)?)\b[^\d\r\n|]{0,40}(?<!\d)(\d{8})(?!\d)",
        "RAS_doc_num": r"(?i)\bRAS\s*(?:ref(?:erence)?(?:\s+ID)?)\b[^\d\r\n|]{0,40}(?<!\d)(\d{8})(?!\d)",
    }
    for field, pattern in patterns.items():
        match = re.search(pattern, text)
        if match:
            result[field] = match.group(1)
    return result


def extract_did_ids(value: Any) -> List[str]:
    """Extract DID/User Story IDs without confusing 8-digit document numbers."""
    seen: set[str] = set()
    result: List[str] = []
    pattern = r"(?<!\d)(\d{4,7}[A-Za-z]?(?:-[A-Za-z])?)(?!\d)"
    for did_id in re.findall(pattern, normalize_text(value)):
        key = did_id.casefold()
        if key not in seen:
            seen.add(key)
            result.append(did_id)
    return result


def canonical_did_id(value: Any) -> str:
    """Return the RTM/DID row identifier for a suffixed EDO-list reference.

    EDO list cells commonly qualify a requirement with a clause suffix (for
    example ``37452a`` or ``37315a-c``), while the DID and RTM use the base
    User Story number (``37452`` / ``37315``) as the row key.  The qualified
    value remains the displayed reference; this canonical value is used only
    for source validation, deduplication, and retrieval.
    """
    match = re.match(r"\s*(\d{4,7})", normalize_text(value))
    return match.group(1) if match else normalize_text(value).casefold()


def did_reference_variants(value: Any) -> List[str]:
    original = normalize_text(value)
    canonical = canonical_did_id(original)
    return _dedupe(item for item in (original, canonical) if item)


def extract_ras_ids(value: Any) -> List[str]:
    seen: set[str] = set()
    result: List[str] = []
    for ref in re.findall(r"\b[A-Za-z][A-Za-z0-9]{1,15}-\d+[A-Za-z]?\b", normalize_text(value)):
        key = ref.casefold()
        if key not in seen:
            seen.add(key)
            result.append(ref)
    return result


def _strip_excel_chunk_prefix(content: Any, section: Any = "") -> str:
    text = normalize_text(content)
    part_label = re.search(
        r"\[Excel Row\s+\d+,\s*Part\s+\d+/\d+\]\s*",
        text,
        flags=re.IGNORECASE,
    )
    if part_label:
        return text[part_label.end():].strip()
    lines = text.splitlines()
    if lines and _normalized_key(lines[0]) in {
        "preamble", _normalized_key(section),
    }:
        lines = lines[1:]
    text = "\n".join(lines).strip()
    return re.sub(
        r"^\[Page Header:[^\]]*\]\s*", "", text, flags=re.IGNORECASE
    ).strip()


def _parse_labeled_excel_row(value: Any) -> Dict[str, str]:
    pairs: Dict[str, str] = {}
    for part in re.split(r"\s+\|\s+", normalize_text(value)):
        if ":" not in part:
            continue
        key, field_value = part.split(":", 1)
        normalized_key = _normalized_key(key)
        if normalized_key:
            pairs[normalized_key] = normalize_text(field_value)
    return pairs


def _pair_value_by_prefix(pairs: Mapping[str, Any], *prefixes: str) -> str:
    normalized_prefixes = tuple(_normalized_key(prefix) for prefix in prefixes)
    for key, value in pairs.items():
        normalized_key = _normalized_key(key)
        if any(
            normalized_key == prefix or normalized_key.startswith(prefix + "_")
            for prefix in normalized_prefixes
        ):
            text = normalize_text(value)
            if text:
                return text
    return ""


def reconstruct_excel_rows(
    documents: Sequence[Any],
    metadatas: Sequence[Any],
    sheet_name: str,
) -> Dict[int, str]:
    """Reassemble row-preserving Excel chunks returned by full search."""
    entries: List[Tuple[int, int, int, str]] = []
    for index, document in enumerate(documents):
        metadata = metadatas[index] if index < len(metadatas) else {}
        metadata = metadata if isinstance(metadata, Mapping) else {}
        sheet = normalize_text(metadata.get("sheet") or metadata.get("sheet_name"))
        if sheet_name and sheet and sheet.casefold() != sheet_name.casefold():
            continue
        row_range = normalize_text(
            metadata.get("row_range") or metadata.get("chunk_data_range")
        )
        match = re.fullmatch(r"(\d+)\s*-\s*(\d+)", row_range)
        if not match:
            continue
        start_row, end_row = int(match.group(1)), int(match.group(2))
        chunk_index = int(metadata.get("chunk_index") or index)
        content = _strip_excel_chunk_prefix(document, metadata.get("section"))
        entries.append((chunk_index, start_row, end_row, content))

    entries.sort(key=lambda item: item[0])
    row_parts: Dict[int, List[str]] = {}
    for _, start_row, end_row, content in entries:
        if start_row == end_row:
            row_parts.setdefault(start_row, []).append(content)
            continue
        lines = [line.strip() for line in content.splitlines() if line.strip()]
        expected = end_row - start_row + 1
        if len(lines) == expected:
            for offset, line in enumerate(lines):
                row_parts.setdefault(start_row + offset, []).append(line)
        else:
            # Preserve the chunk for audit; rows created by the current Excel
            # extractor are normally single-row chunks when records are wide.
            row_parts.setdefault(start_row, []).append(content)

    return {
        row: " ".join(part for part in parts if part).strip()
        for row, parts in row_parts.items()
    }


def _parse_labeled_excel_pairs(value: Any) -> List[Tuple[str, str]]:
    """Parse a self-describing Excel row without losing duplicate headers."""
    pairs: List[Tuple[str, str]] = []
    for part in re.split(r"\s+\|\s+", normalize_text(value)):
        if ":" not in part:
            continue
        key, field_value = part.split(":", 1)
        normalized_key = _normalized_key(key)
        if normalized_key:
            pairs.append((normalized_key, normalize_text(field_value)))
    return pairs


def _first_pair_value(
    pairs: Sequence[Tuple[str, str]], *prefixes: str, skip_na: bool = False
) -> str:
    normalized_prefixes = tuple(_normalized_key(prefix) for prefix in prefixes)
    for key, value in pairs:
        if not any(key == prefix or key.startswith(prefix + "_") for prefix in normalized_prefixes):
            continue
        if not value:
            continue
        if skip_na and value.casefold() in {"n/a", "na", "not applicable", "none"}:
            continue
        return value
    return ""


def extract_rtm_trace_rows(
    documents: Sequence[Any],
    metadatas: Sequence[Any],
) -> List[Dict[str, Any]]:
    """Extract exact DID-to-EDO-to-report relationships from the RTM sheet.

    Some RTMs contain repeated ``Design Verification Report`` columns. The
    applicable source used by the SOP workflow is the first non-N/A report in
    column order, discovered from the header rather than a hardcoded document
    number or column letter. Both tab-preserving and self-describing filtered
    row chunks are supported.
    """
    rows = reconstruct_excel_rows(documents, metadatas, "RTM")
    if not rows:
        return []

    header_schema: Optional[Dict[str, Any]] = None
    results: List[Dict[str, Any]] = []
    for row_number in sorted(rows):
        row_text = rows[row_number]
        cells = row_text.split("\t")
        normalized_cells = [_normalized_key(cell) for cell in cells]
        did_index = next((
            index for index, key in enumerate(normalized_cells)
            if key.startswith("did_user_story_id")
        ), None)
        edo_index = next((
            index for index, key in enumerate(normalized_cells)
            if key.startswith("edo_list_trace")
        ), None)
        report_indexes = [
            index for index, key in enumerate(normalized_cells)
            if key.startswith("design_verification_report")
            or key.endswith("design_verification_report")
        ]
        if did_index is not None and edo_index is not None and report_indexes:
            description_index = next((
                index for index, key in enumerate(normalized_cells)
                if key.startswith("design_input_document_id_number_description")
                or key.startswith("requirement_description")
            ), None)
            header_schema = {
                "did": did_index,
                "edo": edo_index,
                "description": description_index,
                "reports": report_indexes,
            }
            continue

        did_value = ""
        edo_trace = ""
        requirement_description = ""
        design_report = ""
        report_values: List[str] = []
        if header_schema and len(cells) > max(
            header_schema["did"], header_schema["edo"]
        ):
            did_value = normalize_text(cells[header_schema["did"]])
            edo_trace = normalize_text(cells[header_schema["edo"]])
            description_index = header_schema.get("description")
            if description_index is not None and description_index < len(cells):
                requirement_description = normalize_text(cells[description_index])
            for report_index in header_schema["reports"]:
                if report_index >= len(cells):
                    continue
                candidate = normalize_text(cells[report_index])
                if candidate and candidate.casefold() not in {
                    "n/a", "na", "not applicable", "none"
                }:
                    report_values.append(candidate)
                    if not design_report:
                        design_report = candidate
                    # The first populated report column is the applicable
                    # baseline source. Later report columns may contain a
                    # revision-specific status for the same report ID, so
                    # retain them for status hints without adding their IDs to
                    # the baseline verification list.
        else:
            pairs = _parse_labeled_excel_pairs(row_text)
            did_value = _first_pair_value(
                pairs, "did_user_story_id", "did_user_story", "did"
            )
            edo_trace = _first_pair_value(pairs, "edo_list_trace")
            requirement_description = _first_pair_value(
                pairs,
                "design_input_document_id_number_description",
                "requirement_description",
            )
            design_report = _first_pair_value(
                pairs, "design_verification_report", skip_na=True
            )
            if design_report:
                report_values.append(design_report)

        did_row_id = canonical_did_id(did_value)
        if not re.fullmatch(r"\d{4,7}", did_row_id):
            continue
        results.append({
            "did_row_id": did_row_id,
            "did_source_value": did_value,
            "requirement_description": requirement_description,
            "edo_list_trace": edo_trace,
            "edo_tags": _dedupe(re.findall(
                r"\bEDO-\d+\b", edo_trace, flags=re.IGNORECASE
            )),
            "design_verification_report": design_report,
            "verification_document_ids": extract_document_ids(design_report),
            "verification_status_hints": _verification_status_hints(report_values),
            "source_location": f"RTM sheet, row {row_number}",
        })
    return results


def _verification_status_hints(
    report_values: Sequence[Any],
) -> Dict[str, Dict[str, str]]:
    """Return explicit RTM status text keyed by verification document ID."""
    hints: Dict[str, Dict[str, str]] = {}
    rank = {"Not Applicable": 1, "Pass": 2, "Fail": 3}
    for value in report_values:
        for line in re.split(r"[\r\n]+", normalize_text(value)):
            for document_id in extract_document_ids(line):
                lowered = line.casefold()
                status = ""
                if re.search(r"\bfail(?:ed|ure)?\b", lowered):
                    status = "Fail"
                elif re.search(r"\bpass(?:ed)?\b", lowered):
                    status = "Pass"
                elif re.search(r"\b(?:n/?a|not applicable)\b", lowered):
                    status = "Not Applicable"
                if not status:
                    continue
                current = hints.get(document_id, {})
                if rank.get(status, 0) >= rank.get(current.get("status", ""), 0):
                    hints[document_id] = {
                        "status": status,
                        "evidence": re.sub(r"\s+", " ", line).strip(),
                    }
    return hints


def match_rtm_trace_row(
    records: Sequence[Mapping[str, Any]], did_reference: Any, edo_tag: Any
) -> Tuple[Optional[Dict[str, Any]], bool]:
    """Match the integer DID row first, then require the exact EDO tag."""
    target_did = canonical_did_id(did_reference).casefold()
    target_edo = normalize_text(edo_tag).casefold()
    did_matches = [
        dict(record) for record in records
        if canonical_did_id(record.get("did_row_id")).casefold() == target_did
    ]
    for record in did_matches:
        edo_tags = {
            normalize_text(item).casefold() for item in record.get("edo_tags", [])
        }
        if target_edo in edo_tags:
            return record, True
    return (did_matches[0], False) if did_matches else (None, False)


def extract_edo_source_rows(
    documents: Sequence[Any],
    metadatas: Sequence[Any],
) -> Dict[str, Dict[str, str]]:
    """Return complete EDO-list records reconstructed from all stored chunks.

    CALL-2 remains responsible for the model interpretation, but it must not
    become the source of truth for long Excel cells. Retrieval top-K and LLM
    output limits can truncate the rationale (which previously removed the
    trailing MECH-7 reference). The row-preserving ingestion metadata lets us
    recover the complete source record without sending the whole workbook to
    the model.
    """
    rows = reconstruct_excel_rows(documents, metadatas, "EDO List")
    results: Dict[str, Dict[str, str]] = {}
    for row_number in sorted(rows):
        pairs = _parse_labeled_excel_row(rows[row_number])
        tag = _pair_value_by_prefix(pairs, "number", "edo_tag", "edo")
        if not re.fullmatch(r"EDO-\d+", tag, flags=re.IGNORECASE):
            continue
        applicability = _pair_value_by_prefix(pairs, "applicability")
        results[tag.casefold()] = {
            "EDO_tag": tag,
            "Applicability": applicability,
            "Description": _pair_value_by_prefix(pairs, "description", "edo_description"),
            "Location": _pair_value_by_prefix(pairs, "edo_location", "location"),
            "DID_ref": _pair_value_by_prefix(pairs, "did_ref", "did_reference"),
            "RAS_ref": _pair_value_by_prefix(pairs, "ras_ref", "ras_reference"),
            "Rationale": _pair_value_by_prefix(
                pairs, "rationale_for_identifying", "rationale"
            ),
            "Verification_Ref": _pair_value_by_prefix(
                pairs, "verification_references", "verification_ref"
            ),
            "Manufacturing_Impact": _pair_value_by_prefix(
                pairs, "information_about_whether", "manufacturing_impact"
            ),
            "Component_Specification": _pair_value_by_prefix(
                pairs, "component_specification", "controlled_by_the_supplier"
            ),
            "source_location": f"EDO List sheet, row {row_number}",
        }
    return results


def extract_ras_trace_candidates(
    documents: Sequence[Any],
    metadatas: Sequence[Any],
    baseline_ras_ids: Sequence[str],
    rationale: Any,
) -> List[Dict[str, Any]]:
    """Deterministically extract relevant RAS rows and linked DID IDs.

    Explicit references in the rationale are included. A rationale wildcard
    such as ``BATT-x`` expands only that family, avoiding unsafe expansion of
    every prefix merely because two baseline references share it.
    """
    rows = reconstruct_excel_rows(documents, metadatas, "RAS")
    if not rows:
        return []

    header_cells: List[str] = []
    design_input_index: Optional[int] = None
    risk_control_index: Optional[int] = None
    for row_number in sorted(rows):
        cells = rows[row_number].split("\t")
        normalized = [_normalized_key(cell) for cell in cells]
        match_index = next(
            (
                index for index, value in enumerate(normalized)
                if value.startswith("design_input_captured_in")
            ),
            None,
        )
        if match_index is not None:
            header_cells = cells
            design_input_index = match_index
            risk_control_index = next(
                (
                    index for index, value in enumerate(normalized)
                    if value.startswith("risk_control_measure")
                ),
                None,
            )
            break
    if design_input_index is None:
        LOGGER.warning("RAS full-document chunks did not contain the table header")
        return []

    baseline_keys = {normalize_text(item).casefold() for item in baseline_ras_ids}
    selected_keys = set(baseline_keys)
    selected_keys.update(item.casefold() for item in extract_ras_ids(rationale))
    wildcard_prefixes = {
        match.casefold()
        for match in re.findall(
            r"\b([A-Za-z][A-Za-z0-9]{1,15})-(?:x|\*)\b",
            normalize_text(rationale),
            flags=re.IGNORECASE,
        )
    }

    candidates: List[Dict[str, Any]] = []
    for row_number in sorted(rows):
        row_text = rows[row_number]
        pairs = _parse_labeled_excel_row(row_text)
        cells = row_text.split("\t")
        id_text = pairs.get("id") or (cells[0] if cells else "")
        ras_ids = extract_ras_ids(id_text)
        if not ras_ids:
            continue
        ras_id = ras_ids[0]
        prefix = ras_id.split("-", 1)[0].casefold()
        key = ras_id.casefold()
        if key not in selected_keys and prefix not in wildcard_prefixes:
            continue
        did_text = pairs.get("design_input_captured_in", "")
        if not did_text and design_input_index < len(cells):
            did_text = cells[design_input_index]
        linked_dids = extract_did_ids(did_text)
        risk_control = pairs.get("risk_control_measure_s", "")
        if not risk_control and risk_control_index is not None and risk_control_index < len(cells):
            risk_control = cells[risk_control_index]
        candidates.append({
            "reference_id": ras_id,
            "status": "Existing" if key in baseline_keys else "New",
            "evidence_excerpt": rows[row_number],
            "source_location": f"RAS sheet, row {row_number}",
            "linked_did_references": linked_dids,
            "design_input_header": header_cells[design_input_index],
            "risk_control_measure": risk_control,
        })
    return candidates


def extract_applicable_edos_from_documents(documents: Sequence[Any]) -> List[Dict[str, str]]:
    """Deterministic guard for row-preserving Excel chunks returned by CALL-1.

    Both the current AIRACommon extractor (``Header: value | ...``) and the
    legacy markdown-table extractor are supported. This supplements the LLM
    result and makes the exact Applicability rule enforceable in code.
    """
    results: List[Dict[str, str]] = []
    seen: set[str] = set()
    for document in documents:
        for raw_line in normalize_text(document).splitlines():
            line = raw_line.strip()
            if not line or "applicable" not in line.casefold():
                continue
            tag = ""
            description = ""

            pairs: Dict[str, str] = {}
            for part in line.split("|"):
                if ":" not in part:
                    continue
                key, value = part.split(":", 1)
                pairs[_normalized_key(key)] = normalize_text(value)
            applicability = normalize_text(pairs.get("applicability"))
            if applicability:
                if applicability.casefold() != "applicable":
                    continue
                tag = normalize_text(
                    pairs.get("number") or pairs.get("edo") or pairs.get("edo_tag")
                )
                description = normalize_text(
                    pairs.get("description") or pairs.get("edo_description")
                )
            else:
                cells = [normalize_text(cell) for cell in line.strip("|").split("|")]
                status_indexes = [
                    index for index, cell in enumerate(cells)
                    if cell.casefold() == "applicable"
                ]
                if not status_indexes:
                    continue
                tag_index = next(
                    (index for index, cell in enumerate(cells) if re.fullmatch(r"EDO-\d+", cell, re.IGNORECASE)),
                    -1,
                )
                if tag_index < 0:
                    continue
                tag = cells[tag_index]
                status_index = status_indexes[0]
                if status_index + 1 < len(cells):
                    description = cells[status_index + 1]

            if not re.fullmatch(r"EDO-\d+", tag, flags=re.IGNORECASE):
                continue
            key = tag.casefold()
            if key not in seen:
                seen.add(key)
                results.append({"EDO_tag": tag, "EDO_Description": description})
    return results


def _reference_pattern(reference_id: str, reference_kind: str = "generic") -> re.Pattern[str]:
    value = normalize_text(reference_id)
    if reference_kind == "did":
        value = canonical_did_id(value)
        return re.compile(rf"(?<!\d){re.escape(value)}(?!\d)", re.IGNORECASE)
    if value.isdigit():
        return re.compile(rf"(?<!\d){re.escape(value)}(?!\d)", re.IGNORECASE)
    return re.compile(rf"(?<![A-Za-z0-9]){re.escape(value)}(?![A-Za-z0-9])", re.IGNORECASE)


def _contains_literal_reference(
    reference_id: str,
    documents: Sequence[Any],
    reference_kind: str = "generic",
) -> bool:
    if not normalize_text(reference_id):
        return False
    pattern = _reference_pattern(reference_id, reference_kind)
    return any(pattern.search(normalize_text(document)) for document in documents)


def _evidence_snippet_for_reference(
    reference_id: str,
    documents: Sequence[Any],
    reference_kind: str,
    radius: int = 220,
) -> str:
    pattern = _reference_pattern(reference_id, reference_kind)
    for document in documents:
        text = normalize_text(document)
        match = pattern.search(text)
        if match:
            start = max(0, match.start() - radius)
            end = min(len(text), match.end() + radius)
            return re.sub(r"\s+", " ", text[start:end]).strip()
    return ""


def _contains_evidence_excerpt(excerpt: str, documents: Sequence[Any]) -> bool:
    needle = re.sub(r"[^a-z0-9]+", " ", normalize_text(excerpt).casefold()).strip()
    if not needle:
        return False
    document_texts = [
        re.sub(r"[^a-z0-9]+", " ", normalize_text(document).casefold()).strip()
        for document in documents
    ]
    if any(needle in document for document in document_texts):
        return True

    # Extractors frequently introduce line breaks/punctuation and the LLM may
    # quote a shorter clause.  Accept a substantially overlapping excerpt, but
    # still require identifiers and meaningful source tokens to exist in the
    # independently retrieved verification document.
    stop_words = {
        "about", "after", "again", "against", "also", "and", "are", "been",
        "being", "document", "evidence", "for", "from", "into", "not", "pass",
        "report", "that", "the", "their", "this", "verification", "was", "were",
        "with",
    }
    tokens = [
        token for token in needle.split()
        if (len(token) >= 4 or token.isdigit()) and token not in stop_words
    ]
    unique_tokens = list(dict.fromkeys(tokens))
    if len(unique_tokens) < 3:
        return False
    for document in document_texts:
        matched = sum(1 for token in unique_tokens if re.search(rf"\b{re.escape(token)}\b", document))
        if matched >= 3 and matched / len(unique_tokens) >= 0.6:
            return True
    return False


def _deterministic_verification_outcome(
    did_reference: Any,
    documents: Sequence[Any],
) -> Optional[Dict[str, Any]]:
    """Recognize an explicit report conclusion without trusting an LLM flag.

    Verification reports in this workflow use several equivalent forms: an
    explicit PASS statement, acceptance criteria being met, or a conclusion
    that the tested product maintains safety/performance.  Only the conclusion
    portion is evaluated so a report describing an earlier failure and a
    successful retest is not incorrectly classified as a failure.
    """
    did = canonical_did_id(did_reference)
    if not did:
        return None
    combined = "\n".join(normalize_text(document) for document in documents)
    if not _reference_pattern(did, "did").search(combined):
        return None

    fail_patterns = (
        r"\bthis test is a fail\b",
        r"\bacceptance criteria (?:was|were|are) not met\b",
        r"\bdid not meet (?:the )?(?:requirement|acceptance criteria)\b",
    )
    pass_patterns = (
        r"\bthis test is a pass\b",
        r"\ball (?:devices|units|samples|acceptance criteria).*?\bpass(?:ed)?\b",
        r"\ball acceptance criteria(?: from [^.]{1,120})? "
        r"(?:(?:was|were|are) |(?:have|has) been )?met\b",
        r"\bobjective evidence.*?\b(?:meets|met|supports|satisfies)\b",
        r"\bmaintains? (?:its )?(?:basic )?safety and (?:essential )?performance\b",
    )

    # Evaluate every conclusion/summary section instead of simply starting at
    # the last occurrence. Reports commonly end with boilerplate such as
    # "re-test analysis (required if conclusion is fail)"; treating that phrase
    # as the conclusion hid the actual signed result immediately above it.
    lowered = combined.casefold()
    markers = list(re.finditer(r"\b(?:conclusion|summary)\b", lowered))
    sections: List[str] = []
    for index, marker in enumerate(markers):
        end = markers[index + 1].start() if index + 1 < len(markers) else min(
            len(combined), marker.start() + 6000
        )
        sections.append(combined[marker.start():end])
    if not sections:
        sections.append(combined[max(0, len(combined) - 5000):])

    outcome: Optional[Tuple[str, str]] = None
    for section in sections:
        normalized = re.sub(r"\s+", " ", section).strip()
        section_lower = normalized.casefold()
        status = ""
        if any(re.search(pattern, section_lower) for pattern in fail_patterns):
            status = "Fail"
        elif any(re.search(pattern, section_lower) for pattern in pass_patterns):
            status = "Pass"
        if status:
            outcome = status, normalized

    if not outcome:
        return None

    status, normalized = outcome
    excerpt = normalized[:900]
    return {
        "status": status,
        "evidence_relevant": True,
        "requirement_match_found": True,
        "acceptance_result_found": True,
        "match_basis": f"The report explicitly identifies DID {did}.",
        "result_evidence_type": "Report conclusion/summary",
        "evidence_excerpt": excerpt,
        "reason": "Status was confirmed from the grounded report conclusion.",
    }


def _rtm_grounded_verification_outcome(
    did_reference: Any,
    documents: Sequence[Any],
    requirement_description: Any,
    edo_description: Any,
    status_hint: Mapping[str, Any],
) -> Optional[Dict[str, Any]]:
    """Confirm an RTM status against relevant evidence in the actual report.

    Standards reports often do not repeat the internal DID number. In that
    case the RTM supplies the DID-to-report relationship, while this check
    still requires the report itself to contain both requirement-specific
    language and an explicit result. This avoids treating document existence
    or an unrelated ``Pass`` elsewhere in a long report as verification.
    """
    status = normalize_text(status_hint.get("status")).title()
    if status not in {"Pass", "Fail", "Not Applicable"}:
        return None

    stop_words = {
        "applicable", "available", "clinician", "device", "following",
        "hospital", "meet", "product", "requirement", "requirements",
        "risk", "sections", "stated", "standards", "use", "want",
    }
    terms = []
    for value in (requirement_description, edo_description):
        terms.extend(
            token.casefold()
            for token in re.findall(r"[A-Za-z][A-Za-z0-9-]{4,}", normalize_text(value))
            if token.casefold() not in stop_words
        )
    terms = list(dict.fromkeys(terms))
    did_pattern = _reference_pattern(normalize_text(did_reference), "did")
    status_pattern = {
        "Pass": re.compile(r"\bpass(?:ed)?\b", re.IGNORECASE),
        "Fail": re.compile(r"\bfail(?:ed|ure)?\b", re.IGNORECASE),
        "Not Applicable": re.compile(r"\b(?:n/?a|not applicable)\b", re.IGNORECASE),
    }[status]

    candidates: List[Tuple[int, str, str]] = []
    for document in documents:
        text = normalize_text(document)
        anchors = list(did_pattern.finditer(text))
        did_anchored = bool(anchors)
        if not anchors:
            for term in terms:
                anchors.extend(re.finditer(rf"\b{re.escape(term)}\b", text, re.IGNORECASE))
        for anchor in sorted(anchors, key=lambda item: item.start()):
            start = max(0, anchor.start() - 700)
            end = min(len(text), anchor.end() + 1400)
            window = re.sub(r"\s+", " ", text[start:end]).strip()
            if not status_pattern.search(window):
                continue
            matched_term = normalize_text(anchor.group(0))
            matching_terms = sum(
                1 for term in terms
                if re.search(rf"\b{re.escape(term)}\b", window, re.IGNORECASE)
            )
            score = (20 if did_anchored else 0) + (5 * matching_terms) + len(
                status_pattern.findall(window)
            )
            candidates.append((score, matched_term, window))
    if not candidates:
        return None
    _score, matched_term, window = max(candidates, key=lambda item: item[0])
    return {
        "status": status,
        "evidence_relevant": True,
        "requirement_match_found": True,
        "acceptance_result_found": True,
        "match_basis": (
            f"RTM links DID {canonical_did_id(did_reference)} to the report; "
            f"the report contains matching requirement evidence ({matched_term})."
        ),
        "result_evidence_type": "RTM trace plus grounded report result",
        "evidence_excerpt": window[:900],
        "reason": (
            "The RTM status was accepted only after the corresponding report "
            "confirmed relevant requirement content and an explicit result."
        ),
    }


def _dedupe(values: Iterable[str]) -> List[str]:
    seen: set[str] = set()
    result: List[str] = []
    for value in values:
        text = normalize_text(value)
        key = text.casefold()
        if text and key not in seen:
            seen.add(key)
            result.append(text)
    return result


def _metadata_evidence(metadata: Any) -> Dict[str, Any]:
    if not isinstance(metadata, Mapping):
        return {}
    allowed = (
        "document_id", "document_name", "source", "sheet_name", "sheet",
        "page", "page_number", "section", "chunk_id", "row_start", "row_end",
    )
    return {key: metadata[key] for key in allowed if key in metadata and metadata[key] not in (None, "")}


class SOPPromptRepository:
    """Load every SOP LLM/retrieval setting from the existing prompt tables."""

    def __init__(
        self,
        db: Any,
        client: str,
        product_family: str,
        product: str,
        template_name: str,
        config: Mapping[str, Any],
    ) -> None:
        self.db = db
        self.client = client
        self.product_family = product_family
        self.product = product
        self.template_name = template_name
        self.config = config
        self._cache: Dict[str, Dict[str, Any]] = {}

    def get(self, call_name: str) -> Dict[str, Any]:
        if call_name in self._cache:
            return self._cache[call_name]
        if call_name not in DB_PROMPT_NAMES:
            raise KeyError(f"Unknown SOP call name: {call_name}")
        if self.db is None or not hasattr(self.db, "get_prompt_configuration_by_name"):
            raise RuntimeError(
                "The database handler does not support SOP prompt-configuration lookup."
            )
        call_config = DB_PROMPT_NAMES[call_name]
        prompt_name = call_config["prompt_name"]
        row = self.db.get_prompt_configuration_by_name(
            self.client,
            self.product_family,
            self.product,
            self.template_name,
            prompt_name,
        )
        if not row:
            raise RuntimeError(
                f"No active database prompt configuration was found for {prompt_name} "
                f"({self.client}/{self.product_family}/{self.product}/{self.template_name})."
            )
        missing = [
            field
            for field in ("question", "prompt_text", "prompt_role")
            if not normalize_text(row.get(field))
        ]
        if missing:
            raise RuntimeError(
                f"Database prompt configuration {prompt_name} is missing: {', '.join(missing)}."
            )
        max_results = call_config.get("max_results")
        if normalize_text(max_results):
            try:
                max_results = max(1, int(max_results))
            except (TypeError, ValueError) as exc:
                raise RuntimeError(
                    f"Database prompt configuration {prompt_name} has invalid max_results."
                ) from exc
        else:
            max_results = None
        result = {
            "prompt_name": prompt_name,
            "prompt_role": normalize_text(row.get("prompt_role")),
            "prompt_text": normalize_text(row.get("prompt_text")),
            "question": normalize_text(row.get("question")),
            "checkpoint": call_config["checkpoint"],
            "where_filter": "",
            "where_document": "",
            "fulltext": call_config["fulltext"],
            "max_results": max_results,
        }
        self._cache[call_name] = result
        LOGGER.info("Loaded SOP execution configuration %s from database", prompt_name)
        return result

    def validate_all(self, call_names: Optional[Sequence[str]] = None) -> None:
        """Fail before processing when any required database row is absent."""
        for call_name in call_names or tuple(DB_PROMPT_NAMES):
            self.get(call_name)


class SOPDocumentResolver:
    """Resolve a document ID to exactly one configured document collection."""

    def __init__(self, documents: Sequence[Mapping[str, Any]], config: Mapping[str, Any]) -> None:
        self.documents = [dict(document) for document in documents]

    def resolve_edo_list(self) -> Optional[Dict[str, Any]]:
        """Resolve the mapped EDO List without relying on its document number."""
        matches: List[Tuple[int, Dict[str, Any]]] = []
        for document in self.documents:
            identity = _normalized_key(document.get("document_identity"))
            searchable = " | ".join(
                normalize_text(document.get(field))
                for field in ("document_name", "originalfilename", "aliasname")
            ).casefold()
            score = 0
            if identity in {"sop_edo_list", "edo_list", "edo_proposed"}:
                score += 10
            if "edo list" in searchable:
                score += 5
            if "essential design output" in searchable:
                score += 2
            if score:
                matches.append((score, document))
        if not matches:
            return None
        matches.sort(key=lambda item: item[0], reverse=True)
        if len(matches) > 1 and matches[0][0] == matches[1][0]:
            raise RuntimeError(
                "Multiple mapped documents qualify as the EDO List; assign a unique "
                "sop_edo_list document identity or alias."
            )
        return dict(matches[0][1])

    def resolve(self, document_id: Any) -> Optional[Dict[str, Any]]:
        matches = self.resolve_all(document_id)
        if not matches:
            return None
        if len(matches) > 1:
            LOGGER.warning(
                "Multiple collections matched document %s; selected %s",
                normalize_text(document_id),
                matches[0].get("collection"),
            )
        return dict(matches[0])

    def resolve_all(self, document_id: Any) -> List[Dict[str, Any]]:
        """Return every mapped file/collection for one document identifier."""
        requested = normalize_text(document_id)
        if not requested:
            return []

        boundary = re.compile(rf"(?<!\d){re.escape(requested)}(?!\d)", flags=re.IGNORECASE)
        matches: List[Tuple[int, Dict[str, Any]]] = []
        for document in self.documents:
            name = normalize_text(document.get("document_name"))
            original = normalize_text(document.get("originalfilename"))
            identity = normalize_text(document.get("document_identity"))
            alias = normalize_text(document.get("aliasname"))
            searchable = " | ".join((name, original, identity, alias))
            if boundary.search(searchable):
                score = 0
                if boundary.search(name):
                    score += 4
                if name.startswith(requested):
                    score += 2
                if boundary.search(identity):
                    score += 1
                matches.append((score, document))
        matches.sort(
            key=lambda item: (
                -item[0],
                normalize_text(item[1].get("document_name")).casefold(),
                normalize_text(item[1].get("collection")).casefold(),
            )
        )
        result: List[Dict[str, Any]] = []
        seen: set[Tuple[str, str]] = set()
        for _, document in matches:
            key = (
                normalize_text(document.get("collection")).casefold(),
                normalize_text(document.get("document_name")).casefold(),
            )
            if key not in seen:
                seen.add(key)
                result.append(dict(document))
        return result


class SOPPromptRunner:
    def __init__(self, pipeline_config: Mapping[str, Any], prompts: SOPPromptRepository) -> None:
        self.config = pipeline_config
        self.prompts = prompts
        sop_config = pipeline_config.get("sop", {})
        self.retries = max(1, int(sop_config.get("max_llm_retries", 3)))
        self.retry_delay = max(0.0, float(sop_config.get("retry_delay_seconds", 1)))
        try:
            self.embedding_query_max_chars = max(
                1000,
                min(
                    12000,
                    int(sop_config.get(
                        "embedding_query_max_chars", DEFAULT_EMBEDDING_QUERY_MAX_CHARS
                    )),
                ),
            )
        except (TypeError, ValueError):
            self.embedding_query_max_chars = DEFAULT_EMBEDDING_QUERY_MAX_CHARS
        self._all_chunks_cache: Dict[str, Tuple[List[Any], List[Any]]] = {}

    def retrieval_call(
        self,
        call_name: str,
        document: Mapping[str, Any],
        payload: Optional[Mapping[str, Any]] = None,
    ) -> Tuple[Any, List[Any], List[Any]]:
        prompt = self.prompts.get(call_name)
        runtime_payload = dict(payload or {})
        question = _render_retrieval_question(
            prompt["question"], runtime_payload, self.embedding_query_max_chars
        )
        llm_prompt = prompt["prompt_text"]
        if runtime_payload:
            llm_prompt += "\n\nRuntime input JSON:\n" + json.dumps(
                runtime_payload, ensure_ascii=False, default=str
            )
        max_results = prompt.get("max_results")
        if normalize_text(max_results):
            max_results = int(max_results)
        else:
            max_results = None
        retrieval_function = self.config.get("sop_retrieval_function")
        if retrieval_function is None:
            # Keep workbook utilities and unit tests importable without eagerly
            # importing the Chroma client. Production retrieval still uses the
            # portal's existing implementation.
            from retrieval.retrieve_content_prompt import retrieve_content_for_prompt

            retrieval_function = retrieve_content_for_prompt
        last_error: Optional[Exception] = None
        for attempt in range(1, self.retries + 1):
            try:
                docs, metadata, response = retrieval_function(
                    self.config,
                    document["collection"],
                    question,
                    prompt["prompt_role"],
                    llm_prompt,
                    "Yes" if _as_bool(prompt.get("fulltext")) else "No",
                    _database_option(prompt.get("where_filter")),
                    _database_option(prompt.get("where_document")),
                    checkpoint=_database_option(prompt.get("checkpoint")),
                    max_results=max_results,
                )
                return parse_json_response(response), list(docs or []), list(metadata or [])
            except Exception as exc:
                last_error = exc
                LOGGER.exception(
                    "%s failed for %s (attempt %s/%s)",
                    call_name,
                    document.get("document_name") or document.get("collection"),
                    attempt,
                    self.retries,
                )
                if attempt < self.retries:
                    time.sleep(self.retry_delay * attempt)
        raise RuntimeError(f"{call_name} failed after {self.retries} attempts: {last_error}")

    def context_call(self, call_name: str, payload: Mapping[str, Any]) -> Any:
        prompt = self.prompts.get(call_name)
        question = _render_database_question(prompt["question"], payload)
        request_text = (
            f"{prompt['prompt_text']}\n\nAssessment input JSON:\n"
            f"{json.dumps(payload, ensure_ascii=False, default=str)}"
        )
        last_error: Optional[Exception] = None
        for attempt in range(1, self.retries + 1):
            try:
                response = self.config["llm"].generate(
                    request_text,
                    context="",
                    question=question,
                    temperature=self.config.get("temperature", 0.2),
                    max_tokens=self.config.get("max_tokens", 2048),
                )
                return parse_json_response(response)
            except Exception as exc:
                last_error = exc
                LOGGER.exception("%s context call failed (attempt %s/%s)", call_name, attempt, self.retries)
                if attempt < self.retries:
                    time.sleep(self.retry_delay * attempt)
        raise RuntimeError(f"{call_name} failed after {self.retries} attempts: {last_error}")

    def document_chunks(
        self,
        call_name: str,
        document: Mapping[str, Any],
        payload: Optional[Mapping[str, Any]] = None,
    ) -> List[Any]:
        """Read source chunks using the database-configured retrieval scope."""
        prompt = self.prompts.get(call_name)
        question = _render_retrieval_question(
            prompt["question"], payload or {}, self.embedding_query_max_chars
        )
        retrieval_function = self.config.get("sop_document_retrieval_function")
        if retrieval_function is None:
            from retrieval.retrieve_content_prompt import retrieve_content_from_documents

            retrieval_function = retrieve_content_from_documents
        results = retrieval_function(
            self.config,
            document["collection"],
            question,
            "Yes" if _as_bool(prompt.get("fulltext")) else "No",
            _database_option(prompt.get("where_filter")),
            _database_option(prompt.get("where_document")),
        )
        documents = results.get("documents", []) if isinstance(results, Mapping) else []
        while len(documents) == 1 and isinstance(documents[0], list):
            documents = documents[0]
        return list(documents)

    def all_document_chunks(
        self,
        call_name: str,
        document: Mapping[str, Any],
        payload: Optional[Mapping[str, Any]] = None,
    ) -> Tuple[List[Any], List[Any]]:
        """Return every chunk for deterministic table traversal.

        The chunks are not sent to the LLM, so this avoids context-limit
        growth while preventing top-K retrieval from omitting table rows.
        """
        prompt = self.prompts.get(call_name)
        cache_key = "|".join((
            normalize_text(document.get("collection")),
            _database_option(prompt.get("where_filter")),
            _database_option(prompt.get("where_document")),
        ))
        if cache_key in self._all_chunks_cache:
            documents, metadatas = self._all_chunks_cache[cache_key]
            return list(documents), list(metadatas)
        question = _render_retrieval_question(
            prompt["question"], payload or {}, self.embedding_query_max_chars
        )
        retrieval_function = self.config.get("sop_document_retrieval_function")
        if retrieval_function is None:
            from retrieval.retrieve_content_prompt import retrieve_content_from_documents

            retrieval_function = retrieve_content_from_documents
        results = retrieval_function(
            self.config,
            document["collection"],
            question,
            "Yes",
            _database_option(prompt.get("where_filter")),
            _database_option(prompt.get("where_document")),
        )
        documents = results.get("documents", []) if isinstance(results, Mapping) else []
        metadatas = results.get("metadatas", []) if isinstance(results, Mapping) else []
        while len(documents) == 1 and isinstance(documents[0], list):
            documents = documents[0]
        while len(metadatas) == 1 and isinstance(metadatas[0], list):
            metadatas = metadatas[0]
        cached = (list(documents), list(metadatas))
        self._all_chunks_cache[cache_key] = cached
        return list(cached[0]), list(cached[1])


def _database_option(value: Any) -> str:
    if value in (None, ""):
        return ""
    if isinstance(value, str):
        return value
    return json.dumps(value, ensure_ascii=False, default=str)


def _render_database_question(question: str, payload: Mapping[str, Any]) -> str:
    """Bind runtime values without embedding prompt/question prose in Python."""
    rendered = normalize_text(question)
    for key, value in payload.items():
        replacement = _database_option(value)
        rendered = rendered.replace("{{" + str(key) + "}}", replacement)
        rendered = rendered.replace("{" + str(key) + "}", replacement)
    if payload:
        rendered += "\n" + json.dumps(
            {"runtime_input": dict(payload)}, ensure_ascii=False, default=str
        )
    return rendered


def _compact_retrieval_payload(value: Any, *, scalar_limit: int = 300) -> Any:
    """Keep retrieval identifiers/keywords small enough for embedding models."""
    if isinstance(value, Mapping):
        compact: Dict[str, Any] = {}
        for raw_key, raw_value in value.items():
            key = normalize_text(raw_key)
            normalized_key = _normalized_key(key)
            if normalized_key in {
                "detail", "retrieved_evidence", "evidence_excerpt",
                "processing_errors", "bulk_assessments",
            }:
                continue
            compact[key] = _compact_retrieval_payload(
                raw_value, scalar_limit=scalar_limit
            )
        return compact
    if isinstance(value, (list, tuple, set)):
        return [
            _compact_retrieval_payload(item, scalar_limit=scalar_limit)
            for item in value
        ]
    text = normalize_text(value)
    return text[:scalar_limit]


def _render_retrieval_question(
    question: str,
    payload: Mapping[str, Any],
    max_chars: int = DEFAULT_EMBEDDING_QUERY_MAX_CHARS,
) -> str:
    """Build a compact Chroma query while keeping full JSON in the LLM prompt.

    Azure embedding deployments commonly reject an individual input above
    8,192 tokens. Previously the full bulk payload was appended here, causing
    the retrieval query itself to exceed that limit before the chat call.
    """
    rendered = _render_database_question(question, {})
    if payload:
        compact = _compact_retrieval_payload(payload)
        rendered += "\n" + json.dumps(
            {"runtime_search": compact}, ensure_ascii=False, default=str
        )
    limit = max(1000, int(max_chars))
    if len(rendered) > limit:
        LOGGER.warning(
            "Truncated Chroma embedding query from %s to %s characters",
            len(rendered), limit,
        )
        rendered = rendered[:limit]
    return rendered


def _normalize_reference_items(
    data: Any,
    baseline_ids: Sequence[str],
    retrieved_documents: Sequence[Any],
    *,
    allow_extra: bool,
    reference_kind: str,
) -> Tuple[List[Dict[str, Any]], List[str], List[str]]:
    records = _records_from(data, "references", "ras_references", "did_references")
    if isinstance(data, Mapping):
        # Tolerate strict JSON schemas that group references by conclusion.
        grouped_records: List[Dict[str, Any]] = []
        for container, implied_status in (
            ("existing_references", "Existing"),
            ("new_references", "New"),
            ("extra_references", "Extra"),
        ):
            for item in _as_list(data.get(container)):
                if isinstance(item, Mapping):
                    grouped = dict(item)
                else:
                    grouped = {"reference_id": item}
                grouped.setdefault("status", implied_status)
                grouped_records.append(grouped)
        if grouped_records:
            records.extend(grouped_records)

    # Keep the full qualified DID as the display/deduplication identity.
    # Canonical/base IDs are only for trace lookup. Otherwise distinct clauses
    # such as 37003d and 37003a-b collapse into one output entry.
    key_for = lambda value: normalize_text(value).casefold()
    baseline_display = {key_for(value): normalize_text(value) for value in baseline_ids}
    baseline_keys = set(baseline_display)
    baseline_by_canonical: Dict[str, List[str]] = {}
    if reference_kind == "did":
        for baseline_id in baseline_ids:
            baseline_by_canonical.setdefault(
                canonical_did_id(baseline_id).casefold(), []
            ).append(normalize_text(baseline_id))
    rank = {"Existing": 3, "New": 2, "Extra": 1}
    selected: Dict[str, Dict[str, Any]] = {}
    missing_values = data.get("missing_references", []) if isinstance(data, dict) else []
    duplicate_values = data.get("duplicate_references", []) if isinstance(data, dict) else []
    missing = _dedupe(normalize_text(item) for item in _as_list(missing_values))
    duplicates = _dedupe(normalize_text(item) for item in _as_list(duplicate_values))

    for record in records:
        raw_reference = _first_value(
            record,
            "reference_id", "ras_reference_id", "did_reference_id",
            "ras_id", "did_id", "user_story_id", "id", "reference",
        )
        candidates = (
            extract_did_ids(raw_reference)
            if reference_kind == "did"
            else extract_ras_ids(raw_reference)
        )
        if not candidates and normalize_text(raw_reference):
            candidates = [normalize_text(raw_reference)]
        raw_status = normalize_text(_first_value(record, "status")).casefold()
        status_aliases = {
            "existing": "Existing", "valid": "Existing", "validated": "Existing",
            "new": "New", "newly identified": "New", "missing from edo list": "New",
            "extra": "Extra", "unrelated": "Extra",
        }
        status = status_aliases.get(raw_status, normalize_text(raw_status).title())
        evidence_value = _first_value(
            record, "evidence_excerpt", "supporting_evidence", "evidence",
            "source_text", "source_excerpt",
        )
        evidence = (
            _database_option(evidence_value)
            if isinstance(evidence_value, (Mapping, list, tuple))
            else normalize_text(evidence_value)
        )
        linked_dids = extract_did_ids(
            _first_value(
                record, "linked_did_references", "linked_dids",
                "design_input_references", "design_input_captured_in",
            )
        )
        for reference_id in candidates:
            key = key_for(reference_id)
            item_status = status
            if not reference_id or item_status not in VALID_REFERENCE_STATUSES:
                continue
            if item_status == "Extra" and not allow_extra:
                continue
            supported = _contains_literal_reference(
                reference_id, retrieved_documents, reference_kind
            )
            item_evidence = evidence or _evidence_snippet_for_reference(
                reference_id, retrieved_documents, reference_kind
            )
            matched_baselines: List[str] = []
            if key in baseline_keys:
                matched_baselines = [baseline_display[key]]
            elif reference_kind == "did":
                matched_baselines = baseline_by_canonical.get(
                    canonical_did_id(reference_id).casefold(), []
                )
            if item_status == "New" and matched_baselines:
                item_status = "Existing"
            elif item_status == "Existing" and not matched_baselines:
                # A model may mislabel a source-only reference as Existing.
                item_status = "New"
            if item_status == "New" and (not supported or not item_evidence):
                LOGGER.warning("Rejected unsupported New reference %s", reference_id)
                continue
            display_ids = (
                matched_baselines
                if item_status == "Existing" and matched_baselines
                else [reference_id]
            )
            for display_id in display_ids:
                display_key = key_for(display_id)
                item = {
                    "reference_id": display_id,
                    "status": item_status,
                    "evidence_excerpt": item_evidence,
                }
                if linked_dids:
                    item["linked_did_references"] = linked_dids
                if (
                    display_key not in selected
                    or rank[item_status] > rank[selected[display_key]["status"]]
                ):
                    selected[display_key] = item

    # Baseline references remain visible in black even when a source document is
    # unavailable; missing/unsupported state remains traceable in remarks.
    for baseline_id in baseline_ids:
        key = key_for(baseline_id)
        if key not in selected:
            selected[key] = {
                "reference_id": baseline_id,
                "status": "Existing",
                "evidence_excerpt": "",
            }
    return list(selected.values()), missing, duplicates


def _bulk_records_by_edo(data: Any, *container_names: str) -> Dict[str, Dict[str, Any]]:
    records = _records_from(
        data,
        *container_names,
        "edo_results",
        "assessment_results",
        "results",
        "records",
    )
    result: Dict[str, Dict[str, Any]] = {}
    for record in records:
        tag = normalize_text(_first_value(record, "EDO_tag", "edo", "tag"))
        if tag:
            result[tag.casefold()] = record
    return result


def _bulk_trace_key(edo_tag: Any, did_reference: Any) -> Tuple[str, str]:
    return normalize_text(edo_tag).casefold(), canonical_did_id(did_reference).casefold()


class SOPTemplateGenerator:
    def __init__(
        self,
        client: str,
        product_family: str,
        product: str,
        template_name: str,
        pipeline_config: MutableMapping[str, Any],
        db: Any,
    ) -> None:
        self.client = client
        self.product_family = product_family
        self.product = product
        self.template_name = template_name
        self.config = pipeline_config
        self.db = db
        self.sop_config = pipeline_config.get("sop", {})
        bulk_setting = self.sop_config.get("bulk_llm_calls", ENABLE_BULK_LLM_CALLS)
        self.bulk_llm_calls = (
            bulk_setting if isinstance(bulk_setting, bool) else _as_bool(bulk_setting)
        )
        concurrency = self.sop_config.get(
            "max_concurrent_evidence_calls", DEFAULT_MAX_CONCURRENT_EVIDENCE_CALLS
        )
        try:
            self.max_concurrent_evidence_calls = max(1, min(8, int(concurrency)))
        except (TypeError, ValueError):
            self.max_concurrent_evidence_calls = DEFAULT_MAX_CONCURRENT_EVIDENCE_CALLS
        self.bulk_max_edos = self._bounded_bulk_setting(
            "bulk_max_edos", DEFAULT_BULK_MAX_EDOS, 1, 25
        )
        self.bulk_max_trace_requests = self._bounded_bulk_setting(
            "bulk_max_trace_requests", DEFAULT_BULK_MAX_TRACE_REQUESTS, 1, 50
        )
        self.bulk_max_evidence_targets = self._bounded_bulk_setting(
            "bulk_max_evidence_targets", DEFAULT_BULK_MAX_EVIDENCE_TARGETS, 1, 25
        )
        self.prompts = SOPPromptRepository(
            db, client, product_family, product, template_name, pipeline_config
        )
        self.runner = SOPPromptRunner(pipeline_config, self.prompts)
        self.documents: List[Dict[str, Any]] = []
        self.resolver: Optional[SOPDocumentResolver] = None
        self.edo_source_document: Optional[Dict[str, Any]] = None
        self.edo_header_document_ids: Dict[str, str] = {}
        self.edo_source_rows: Dict[str, Dict[str, str]] = {}

    def _bounded_bulk_setting(
        self, name: str, default: int, minimum: int, maximum: int
    ) -> int:
        try:
            return max(minimum, min(maximum, int(self.sop_config.get(name, default))))
        except (TypeError, ValueError):
            return default

    def load_documents(self) -> None:
        documents = self.db.get_template_documents(
            self.client, self.product_family, self.product, self.template_name
        )
        if not documents:
            raise RuntimeError("No source documents are mapped to the SOP template.")
        self.documents = [dict(document) for document in documents]
        self.resolver = SOPDocumentResolver(self.documents, self.config)
        self.edo_source_document = self.resolver.resolve_edo_list()
        if not self.edo_source_document:
            raise RuntimeError(
                "The EDO List could not be identified from the mapped document identity/name."
            )
        LOGGER.info("Loaded %s SOP source-document mappings", len(self.documents))

    def _document(self, document_id: str) -> Optional[Dict[str, Any]]:
        if self.resolver is None:
            raise RuntimeError("Documents have not been loaded.")
        return self.resolver.resolve(document_id)

    def _documents(self, document_id: str) -> List[Dict[str, Any]]:
        if self.resolver is None:
            raise RuntimeError("Documents have not been loaded.")
        return self.resolver.resolve_all(document_id)

    def get_applicable_edos(self) -> List[Dict[str, str]]:
        source = self.edo_source_document
        if not source:
            raise RuntimeError("The EDO List document has not been loaded.")
        runtime_input = {
            "document_name": source.get("document_name"),
            "client": self.client,
            "product_family": self.product_family,
            "product": self.product,
        }
        data: Any = {}
        documents: List[Any] = []
        if not self.bulk_llm_calls or ENABLE_LLM_CALLS_1_AND_2:
            data, documents, _ = self.runner.retrieval_call(
                "call_1",
                source,
                runtime_input,
            )
        source_chunks, source_metadata = self.runner.all_document_chunks(
            "call_1", source, runtime_input
        )
        if source_chunks:
            documents = source_chunks
        self.edo_source_rows = extract_edo_source_rows(documents, source_metadata)
        self.edo_header_document_ids = extract_reference_document_ids_from_headers(documents)
        missing_headers = [
            label
            for field, label in (
                ("DID_doc_num", "DID ref"),
                ("RAS_doc_num", "RAS ref"),
            )
            if not self.edo_header_document_ids.get(field)
        ]
        if missing_headers:
            raise RuntimeError(
                "Document number was not found in EDO List column header(s): "
                + ", ".join(missing_headers)
            )
        records = _records_from(data, "applicable_edos", "records", "edos")
        results: List[Dict[str, str]] = [
            {
                "EDO_tag": row["EDO_tag"],
                "EDO_Description": row.get("Description", ""),
            }
            for row in self.edo_source_rows.values()
            if normalize_text(row.get("Applicability")).casefold() == "applicable"
        ]
        if not results:
            results = extract_applicable_edos_from_documents(documents)
        deterministic_tags = {item["EDO_tag"].casefold() for item in results}
        source_applicable_tags = {
            normalize_text(row.get("EDO_tag")).casefold()
            for row in self.edo_source_rows.values()
            if normalize_text(row.get("Applicability")).casefold() == "applicable"
        }
        seen: set[str] = set()
        seen.update(deterministic_tags)
        for record in records:
            applicability = normalize_text(_first_value(record, "Applicability", "applicability"))
            if applicability and applicability.casefold() != "applicable":
                continue
            tag = normalize_text(_first_value(record, "EDO_tag", "EDO tag", "EDO", "Number"))
            description = normalize_text(_first_value(record, "EDO_Description", "Description"))
            key = tag.casefold()
            if not tag:
                continue
            if source_applicable_tags and key not in source_applicable_tags:
                LOGGER.warning(
                    "Rejected CALL-1 EDO %s because its source row is not exactly Applicable",
                    tag,
                )
                continue
            if key in seen:
                for existing in results:
                    if (
                        existing["EDO_tag"].casefold() == key
                        and len(description) > len(existing["EDO_Description"])
                    ):
                        existing["EDO_Description"] = description
                        break
                continue
            seen.add(key)
            results.append({"EDO_tag": tag, "EDO_Description": description})
        return results

    def get_edo_details_from_source(self, edo: Mapping[str, Any]) -> Dict[str, Any]:
        """Build CALL-2 output directly from the authoritative EDO-list row."""
        tag = normalize_text(edo.get("EDO_tag"))
        source_row = self.edo_source_rows.get(tag.casefold())
        if not source_row:
            # Legacy/non-row-preserving collections retain the existing CALL-2
            # behavior as a compatibility fallback.
            return self.get_edo_details(edo)
        detail = {
            "EDO_tag": tag,
            "Description": normalize_text(source_row.get("Description"))
            or normalize_text(edo.get("EDO_Description")),
            "Location": normalize_text(source_row.get("Location")),
            "DID_doc_num": self.edo_header_document_ids.get("DID_doc_num", ""),
            "DID_ref": normalize_text(source_row.get("DID_ref")),
            "RAS_doc_num": self.edo_header_document_ids.get("RAS_doc_num", ""),
            "RAS_ref": normalize_text(source_row.get("RAS_ref")),
            "Rationale": normalize_text(source_row.get("Rationale")),
            "Verification_doc_num": "",
            "Verification_Ref": normalize_text(source_row.get("Verification_Ref")),
            "Manufacturing_Impact": normalize_text(source_row.get("Manufacturing_Impact")),
            "Component_Specification": normalize_text(source_row.get("Component_Specification")),
        }
        detail["RAS_Display_Rationale"] = detail["Rationale"]
        verification_ids = extract_document_ids(detail["Verification_Ref"])
        if verification_ids:
            detail["Verification_doc_num"] = ", ".join(verification_ids)
        return detail

    def get_edo_details_bulk(
        self,
        edos: Sequence[Mapping[str, Any]],
    ) -> Tuple[List[Dict[str, Any]], Dict[str, List[str]]]:
        """Use bounded bulk CALL-2 requests for all applicable EDOs.

        The model output is grounded against the already reconstructed source
        rows. This preserves the requested LLM execution without allowing a
        shortened response to remove literal IDs or the end of a long cell.
        """
        source = self.edo_source_document
        if not source:
            raise RuntimeError("The EDO List document has not been loaded.")
        errors: Dict[str, List[str]] = {
            normalize_text(edo.get("EDO_tag")).casefold(): [] for edo in edos
        }
        records: Dict[str, Dict[str, Any]] = {}
        for batch_number, edo_batch in enumerate(
            _batches(list(edos), self.bulk_max_edos), start=1
        ):
            payload = {
                "client": self.client,
                "product_family": self.product_family,
                "product": self.product,
                "DID_document_id": self.edo_header_document_ids.get("DID_doc_num"),
                "RAS_document_id": self.edo_header_document_ids.get("RAS_doc_num"),
                "batch_number": batch_number,
                "bulk_edos": [
                    {
                        "EDO_tag": normalize_text(edo.get("EDO_tag")),
                        "EDO_Description": edo.get("EDO_Description"),
                    }
                    for edo in edo_batch
                ],
            }
            try:
                data, _, _ = self.runner.retrieval_call("call_2", source, payload)
                records.update(
                    _bulk_records_by_edo(
                        data, "edo_details", "edo_results", "details"
                    )
                )
            except Exception as exc:
                LOGGER.exception("Bulk CALL-2 batch %s failed", batch_number)
                for edo in edo_batch:
                    key = normalize_text(edo.get("EDO_tag")).casefold()
                    errors[key].append(
                        f"Bulk CALL-2 batch {batch_number} failed: {exc}"
                    )

        details: List[Dict[str, Any]] = []
        for edo in edos:
            tag = normalize_text(edo.get("EDO_tag"))
            key = tag.casefold()
            record = records.get(key, {})
            source_row = self.edo_source_rows.get(key, {})
            if not record:
                errors[key].append(
                    "Bulk CALL-2 returned no EDO detail; source-grounded fallback was used."
                )
            detail = {
                "EDO_tag": tag,
                "Description": normalize_text(
                    _first_value(record, "Description", "EDO_Description")
                ) or normalize_text(source_row.get("Description"))
                or normalize_text(edo.get("EDO_Description")),
                "Location": normalize_text(
                    _first_value(record, "Location", "EDO_Location")
                ),
                "DID_doc_num": self.edo_header_document_ids.get("DID_doc_num", ""),
                "DID_ref": normalize_text(
                    _first_value(record, "DID_ref", "DID Reference", "DID Reference ID")
                ),
                "RAS_doc_num": self.edo_header_document_ids.get("RAS_doc_num", ""),
                "RAS_ref": normalize_text(
                    _first_value(record, "RAS_ref", "RAS Reference", "RAS Reference ID")
                ),
                "Rationale": normalize_text(_first_value(record, "Rationale")),
                "Verification_doc_num": normalize_text(_first_value(
                    record, "Verification_doc_num", "Verification document number"
                )),
                "Verification_Ref": normalize_text(_first_value(
                    record, "Verification_Ref", "Verification Reference",
                    "Verification References",
                )),
                "Manufacturing_Impact": normalize_text(_first_value(
                    record, "Manufacturing_Impact", "manufacturing process"
                )),
                "Component_Specification": normalize_text(_first_value(
                    record, "Component_Specification", "controlled by supplier", "CQR"
                )),
            }

            # Description and Location are literal EDO List fields. Keep the
            # matched source-row values even if a model returns a longer value
            # from rationale text or a neighbouring EDO.
            for field in ("Description", "Location"):
                source_value = normalize_text(source_row.get(field))
                model_value = normalize_text(detail.get(field))
                if source_value:
                    detail[field] = source_value
                    if model_value != source_value:
                        errors[key].append(
                            f"CALL-2 {field} was replaced by the authoritative source-row value."
                        )

            # Literal reference cells must contain every source ID. Use the
            # source value only when CALL-2 omitted an ID or truncated a cell.
            source_dids = {
                canonical_did_id(item).casefold()
                for item in extract_did_ids(source_row.get("DID_ref"))
            }
            model_dids = {
                canonical_did_id(item).casefold()
                for item in extract_did_ids(detail["DID_ref"])
            }
            if source_dids and not source_dids.issubset(model_dids):
                detail["DID_ref"] = normalize_text(source_row.get("DID_ref"))
                errors[key].append("CALL-2 DID references were completed from the source row.")
            source_ras = {
                item.casefold() for item in extract_ras_ids(source_row.get("RAS_ref"))
            }
            model_ras = {item.casefold() for item in extract_ras_ids(detail["RAS_ref"])}
            if source_ras and not source_ras.issubset(model_ras):
                detail["RAS_ref"] = normalize_text(source_row.get("RAS_ref"))
                errors[key].append("CALL-2 RAS references were completed from the source row.")

            for field in (
                "Rationale", "Verification_Ref", "Manufacturing_Impact",
                "Component_Specification",
            ):
                source_value = normalize_text(source_row.get(field))
                model_value = normalize_text(detail.get(field))
                if source_value and (
                    not model_value
                    or len(model_value) < max(12, int(len(source_value) * 0.70))
                ):
                    detail[field] = source_value
                    errors[key].append(
                        f"CALL-2 {field} was completed from the source row."
                    )
            detail["RAS_Display_Rationale"] = detail["Rationale"]
            if not extract_document_ids(detail["Verification_doc_num"]):
                verification_ids = extract_document_ids(detail["Verification_Ref"])
                if verification_ids:
                    detail["Verification_doc_num"] = ", ".join(verification_ids)
            details.append(detail)
        return details, errors

    def get_edo_details(self, edo: Mapping[str, Any]) -> Dict[str, Any]:
        source = self.edo_source_document
        if not source:
            raise RuntimeError("The EDO List document has not been loaded.")
        tag = normalize_text(edo.get("EDO_tag"))
        data, _, _ = self.runner.retrieval_call(
            "call_2",
            source,
            {
                "EDO_tag": tag,
                "EDO_Description": edo.get("EDO_Description"),
                "DID_document_id": self.edo_header_document_ids.get("DID_doc_num"),
                "RAS_document_id": self.edo_header_document_ids.get("RAS_doc_num"),
            },
        )
        records = _records_from(data, "edo_detail", "edo_details", "records")
        matching = None
        for record in records:
            found_tag = normalize_text(_first_value(record, "EDO_tag", "EDO tag", "EDO", "Number"))
            if not found_tag or found_tag.casefold() == tag.casefold():
                matching = record
                if found_tag:
                    break
        if matching is None:
            raise ValueError(f"CALL-2 returned no details for {tag}.")

        detail = {
            "EDO_tag": tag,
            "Description": normalize_text(_first_value(matching, "Description", "EDO_Description"))
            or normalize_text(edo.get("EDO_Description")),
            "Location": normalize_text(_first_value(matching, "Location", "EDO_Location")),
            "DID_doc_num": self.edo_header_document_ids.get("DID_doc_num", ""),
            "DID_ref": normalize_text(_first_value(matching, "DID_ref", "DID Reference", "DID Reference ID")),
            "RAS_doc_num": self.edo_header_document_ids.get("RAS_doc_num", ""),
            "RAS_ref": normalize_text(_first_value(matching, "RAS_ref", "RAS Reference", "RAS Reference ID")),
            "Rationale": normalize_text(_first_value(matching, "Rationale")),
            "Verification_doc_num": normalize_text(
                _first_value(matching, "Verification_doc_num", "Verification document number")
            ),
            "Verification_Ref": normalize_text(
                _first_value(matching, "Verification_Ref", "Verification Reference", "Verification References")
            ),
            "Manufacturing_Impact": normalize_text(
                _first_value(matching, "Manufacturing_Impact", "manufacturing process")
            ),
            "Component_Specification": normalize_text(
                _first_value(matching, "Component_Specification", "controlled by supplier", "CQR")
            ),
        }
        # Source-row values are authoritative for literal workbook fields.
        # This prevents an LLM/top-K truncation from silently dropping the
        # tail of a long rationale or a reference cell. CALL-2 is still used
        # for orchestration and as a fallback for legacy ingestions lacking
        # row metadata.
        source_row = self.edo_source_rows.get(tag.casefold(), {})
        for field in (
            "Description",
            "Location",
            "DID_ref",
            "RAS_ref",
            "Rationale",
            "Verification_Ref",
            "Manufacturing_Impact",
            "Component_Specification",
        ):
            source_value = normalize_text(source_row.get(field))
            if source_value:
                detail[field] = source_value
        detail["RAS_Display_Rationale"] = detail["Rationale"]
        if not extract_document_ids(detail["Verification_doc_num"]):
            verification_ids = extract_document_ids(detail["Verification_Ref"])
            if verification_ids:
                detail["Verification_doc_num"] = ", ".join(verification_ids)
        return detail

    def identify_ras_references(self, detail: Mapping[str, Any]) -> Dict[str, Any]:
        baseline = extract_ras_ids(detail.get("RAS_ref"))
        document_ids = extract_document_ids(detail.get("RAS_doc_num"))
        output = {
            "references": [], "missing_references": [], "duplicate_references": [],
            "documents": [], "edo_rationale": "",
        }
        for document_id in _dedupe(document_ids):
            document = self._document(document_id)
            if not document:
                output["missing_references"].append(f"Missing RAS document {document_id}")
                continue
            payload = {
                "client": self.client,
                "product_family": self.product_family,
                "product": self.product,
                "EDO_tag": detail.get("EDO_tag"),
                "EDO_Description": detail.get("Description"),
                "existing_RAS_references": detail.get("RAS_ref"),
                "rationale": detail.get("Rationale"),
                "RAS_document_id": document_id,
            }
            data, docs, metadata = self.runner.retrieval_call(
                "call_3",
                document,
                payload,
            )
            refs, missing, duplicates = _normalize_reference_items(
                data, baseline, docs, allow_extra=False, reference_kind="ras"
            )
            if isinstance(data, Mapping):
                generated_rationale = normalize_text(_first_value(
                    data,
                    "edo_rationale",
                    "rationale_for_identification",
                    "consolidated_rationale",
                    "rationale",
                ))
                if len(generated_rationale) > len(output["edo_rationale"]):
                    output["edo_rationale"] = generated_rationale
            output["references"].extend(refs)
            try:
                full_docs, full_metadata = self.runner.all_document_chunks(
                    "call_3", document, payload
                )
                deterministic_refs = extract_ras_trace_candidates(
                    full_docs,
                    full_metadata,
                    baseline,
                    detail.get("Rationale"),
                )
                output["references"].extend(deterministic_refs)
            except Exception as exc:
                LOGGER.exception(
                    "Deterministic RAS table traversal failed for %s: %s",
                    document_id,
                    exc,
                )
            output["missing_references"].extend(missing)
            output["duplicate_references"].extend(duplicates)
            output["documents"].append({
                "document_id": document_id,
                "collection": document.get("collection"),
                "retrieved_evidence": [_metadata_evidence(item) for item in metadata],
            })
        if not output["references"]:
            output["references"] = [
                {"reference_id": item, "status": "Existing", "evidence_excerpt": ""}
                for item in baseline
            ]
        output["references"] = _dedupe_reference_items(output["references"])
        output["missing_references"] = _dedupe(output["missing_references"])
        output["duplicate_references"] = _dedupe(output["duplicate_references"])
        return output

    def identify_did_references(
        self,
        detail: Mapping[str, Any],
        ras_analysis: Optional[Mapping[str, Any]] = None,
    ) -> Dict[str, Any]:
        baseline = extract_did_ids(detail.get("DID_ref"))
        ras_analysis = ras_analysis or {}
        ras_references = [
            {
                "reference_id": item.get("reference_id"),
                "status": item.get("status"),
                "evidence_excerpt": item.get("evidence_excerpt"),
                "linked_did_references": item.get("linked_did_references", []),
            }
            for item in ras_analysis.get("references", [])
        ]
        ras_linked_dids = _dedupe(
            did
            for item in ras_references
            for did in _as_list(item.get("linked_did_references"))
        )
        ras_evidence_by_did: Dict[str, str] = {}
        for item in ras_references:
            evidence = normalize_text(item.get("evidence_excerpt"))
            for did in _as_list(item.get("linked_did_references")):
                key = canonical_did_id(did).casefold()
                if key and evidence and key not in ras_evidence_by_did:
                    ras_evidence_by_did[key] = evidence
        document_ids = extract_document_ids(detail.get("DID_doc_num"))
        output = {"references": [], "extra_references": [], "missing_references": [], "duplicate_references": [], "documents": []}
        for document_id in _dedupe(document_ids):
            document = self._document(document_id)
            if not document:
                output["missing_references"].append(f"Missing DID document {document_id}")
                continue
            payload = {
                "client": self.client,
                "product_family": self.product_family,
                "product": self.product,
                "EDO_tag": detail.get("EDO_tag"),
                "EDO_Description": detail.get("Description"),
                "location": detail.get("Location"),
                "rationale": detail.get("Rationale"),
                "existing_DID_references": detail.get("DID_ref"),
                "validated_RAS_references": ras_references,
                "RAS_linked_DID_candidates": ras_linked_dids,
                "DID_document_id": document_id,
            }
            data, docs, metadata = self.runner.retrieval_call(
                "call_4",
                document,
                payload,
            )
            refs, missing, duplicates = _normalize_reference_items(
                data, baseline, docs, allow_extra=True, reference_kind="did"
            )
            output["references"].extend(item for item in refs if item["status"] != "Extra")
            output["extra_references"].extend(item for item in refs if item["status"] == "Extra")
            try:
                full_did_docs, _ = self.runner.all_document_chunks(
                    "call_4", document, payload
                )
                baseline_keys = {
                    normalize_text(item).casefold() for item in baseline
                }
                for linked_did in ras_linked_dids:
                    canonical = canonical_did_id(linked_did)
                    # Preserve the exact RAS Design Input value, including its
                    # clause suffix (for example 48826g or 70829f).
                    display_id = normalize_text(linked_did)
                    key = canonical.casefold()
                    if not canonical or display_id.casefold() in baseline_keys:
                        continue
                    if not _contains_literal_reference(canonical, full_did_docs, "did"):
                        output["missing_references"].append(
                            f"RAS-linked DID {canonical} was not found in DID document {document_id}."
                        )
                        continue
                    did_excerpt = _evidence_snippet_for_reference(
                        canonical, full_did_docs, "did"
                    )
                    combined_evidence = "\n".join(
                        part for part in (
                            ras_evidence_by_did.get(key, ""),
                            did_excerpt,
                        ) if part
                    )
                    output["references"].append({
                        "reference_id": display_id,
                        "status": "New",
                        "source": "RAS Design Input Captured In",
                        "evidence_excerpt": combined_evidence,
                    })
            except Exception as exc:
                LOGGER.exception(
                    "Deterministic RAS-to-DID validation failed for %s: %s",
                    document_id,
                    exc,
                )
            output["missing_references"].extend(missing)
            output["duplicate_references"].extend(duplicates)
            output["documents"].append({
                "document_id": document_id,
                "collection": document.get("collection"),
                "retrieved_evidence": [_metadata_evidence(item) for item in metadata],
            })
        if not output["references"]:
            output["references"] = [
                {"reference_id": item, "status": "Existing", "evidence_excerpt": ""}
                for item in baseline
            ]
        output["references"] = _dedupe_reference_items(output["references"])
        output["extra_references"] = _dedupe_reference_items(output["extra_references"])
        output["missing_references"] = _dedupe(output["missing_references"])
        output["duplicate_references"] = _dedupe(output["duplicate_references"])
        return output

    def identify_ras_references_bulk(
        self,
        details: Sequence[Mapping[str, Any]],
    ) -> Dict[str, Dict[str, Any]]:
        """Run one CALL-3 request per RAS document for every applicable EDO."""
        outputs: Dict[str, Dict[str, Any]] = {
            normalize_text(detail.get("EDO_tag")).casefold(): {
                "references": [], "missing_references": [],
                "duplicate_references": [], "documents": [], "edo_rationale": "",
            }
            for detail in details
        }
        grouped: Dict[str, List[Mapping[str, Any]]] = {}
        for detail in details:
            key = normalize_text(detail.get("EDO_tag")).casefold()
            document_ids = _dedupe(extract_document_ids(detail.get("RAS_doc_num")))
            if not document_ids:
                outputs[key]["missing_references"].append("No RAS document was identified.")
            for document_id in document_ids:
                grouped.setdefault(document_id, []).append(detail)

        for document_id, document_details in grouped.items():
            document = self._document(document_id)
            if not document:
                for detail in document_details:
                    outputs[normalize_text(detail.get("EDO_tag")).casefold()][
                        "missing_references"
                    ].append(f"Missing RAS document {document_id}")
                continue
            bulk_input: List[Dict[str, Any]] = []
            deterministic: Dict[str, List[Dict[str, Any]]] = {}
            try:
                full_docs, full_metadata = self.runner.all_document_chunks(
                    "call_3", document, {"bulk_mode": True, "RAS_document_id": document_id}
                )
            except Exception as exc:
                LOGGER.exception("Bulk RAS full-document retrieval failed for %s", document_id)
                full_docs, full_metadata = [], []
                for detail in document_details:
                    outputs[normalize_text(detail.get("EDO_tag")).casefold()][
                        "missing_references"
                    ].append(f"RAS full-document retrieval failed: {exc}")

            for detail in document_details:
                tag = normalize_text(detail.get("EDO_tag"))
                key = tag.casefold()
                baseline = extract_ras_ids(detail.get("RAS_ref"))
                candidates = extract_ras_trace_candidates(
                    full_docs, full_metadata, baseline, detail.get("Rationale")
                ) if full_docs else []
                deterministic[key] = candidates
                bulk_input.append({
                    "EDO_tag": tag,
                    "EDO_Description": detail.get("Description"),
                    "existing_RAS_references": baseline,
                    "rationale": detail.get("Rationale"),
                    "candidate_RAS_references": [
                        {
                            "reference_id": item.get("reference_id"),
                            "status": item.get("status"),
                            "linked_DID_references": item.get("linked_did_references", []),
                            "source_location": item.get("source_location"),
                        }
                        for item in candidates
                    ],
                })

            model_records: Dict[str, Dict[str, Any]] = {}
            docs: List[Any] = []
            metadata: List[Any] = []
            for batch in _batches(bulk_input, self.bulk_max_edos):
                payload = {
                    "client": self.client,
                    "product_family": self.product_family,
                    "product": self.product,
                    "RAS_document_id": document_id,
                    "bulk_edos": batch,
                }
                try:
                    data, batch_docs, batch_metadata = self.runner.retrieval_call(
                        "call_3", document, payload
                    )
                    docs.extend(batch_docs)
                    metadata.extend(batch_metadata)
                    model_records.update(_bulk_records_by_edo(
                        data, "ras_results", "ras_assessments"
                    ))
                except Exception as exc:
                    LOGGER.exception("Bulk CALL-3 failed for RAS document %s", document_id)
                    for item in batch:
                        outputs[normalize_text(item.get("EDO_tag")).casefold()][
                            "missing_references"
                        ].append(f"Bulk CALL-3 failed: {exc}")

            for detail in document_details:
                tag = normalize_text(detail.get("EDO_tag"))
                key = tag.casefold()
                output = outputs[key]
                baseline = extract_ras_ids(detail.get("RAS_ref"))
                record = model_records.get(key, {})
                refs, missing, duplicates = _normalize_reference_items(
                    record, baseline, docs, allow_extra=False, reference_kind="ras"
                )
                output["references"].extend(refs)
                output["references"].extend(deterministic.get(key, []))
                output["missing_references"].extend(missing)
                output["duplicate_references"].extend(duplicates)
                generated_rationale = normalize_text(_first_value(
                    record, "edo_rationale", "rationale_for_identification",
                    "consolidated_rationale", "rationale",
                ))
                if len(generated_rationale) > len(output["edo_rationale"]):
                    output["edo_rationale"] = generated_rationale
                output["documents"].append({
                    "document_id": document_id,
                    "collection": document.get("collection"),
                    "retrieved_evidence": [_metadata_evidence(item) for item in metadata],
                })

        for detail in details:
            key = normalize_text(detail.get("EDO_tag")).casefold()
            output = outputs[key]
            baseline = extract_ras_ids(detail.get("RAS_ref"))
            if not output["references"]:
                output["references"] = [
                    {"reference_id": item, "status": "Existing", "evidence_excerpt": ""}
                    for item in baseline
                ]
            output["references"] = _dedupe_reference_items(output["references"])
            output["missing_references"] = _dedupe(output["missing_references"])
            output["duplicate_references"] = _dedupe(output["duplicate_references"])
        return outputs

    def identify_did_references_bulk(
        self,
        details: Sequence[Mapping[str, Any]],
        ras_by_edo: Mapping[str, Mapping[str, Any]],
    ) -> Dict[str, Dict[str, Any]]:
        """Run one CALL-4 request per DID document for every applicable EDO."""
        outputs: Dict[str, Dict[str, Any]] = {
            normalize_text(detail.get("EDO_tag")).casefold(): {
                "references": [], "extra_references": [], "missing_references": [],
                "duplicate_references": [], "documents": [],
            }
            for detail in details
        }
        grouped: Dict[str, List[Mapping[str, Any]]] = {}
        for detail in details:
            key = normalize_text(detail.get("EDO_tag")).casefold()
            document_ids = _dedupe(extract_document_ids(detail.get("DID_doc_num")))
            if not document_ids:
                outputs[key]["missing_references"].append("No DID document was identified.")
            for document_id in document_ids:
                grouped.setdefault(document_id, []).append(detail)

        for document_id, document_details in grouped.items():
            document = self._document(document_id)
            if not document:
                for detail in document_details:
                    outputs[normalize_text(detail.get("EDO_tag")).casefold()][
                        "missing_references"
                    ].append(f"Missing DID document {document_id}")
                continue
            try:
                full_docs, _ = self.runner.all_document_chunks(
                    "call_4", document, {"bulk_mode": True, "DID_document_id": document_id}
                )
            except Exception as exc:
                LOGGER.exception("Bulk DID full-document retrieval failed for %s", document_id)
                full_docs = []
                for detail in document_details:
                    outputs[normalize_text(detail.get("EDO_tag")).casefold()][
                        "missing_references"
                    ].append(f"DID full-document retrieval failed: {exc}")

            bulk_input: List[Dict[str, Any]] = []
            deterministic: Dict[str, List[Dict[str, Any]]] = {}
            for detail in document_details:
                tag = normalize_text(detail.get("EDO_tag"))
                key = tag.casefold()
                baseline = extract_did_ids(detail.get("DID_ref"))
                baseline_keys = {
                    normalize_text(item).casefold() for item in baseline
                }
                ras = ras_by_edo.get(key, {})
                ras_refs = list(ras.get("references", []))
                linked = _dedupe(
                    did for item in ras_refs
                    for did in _as_list(item.get("linked_did_references"))
                )
                evidence_by_did: Dict[str, str] = {}
                for item in ras_refs:
                    evidence = normalize_text(item.get("evidence_excerpt"))
                    for did in _as_list(item.get("linked_did_references")):
                        evidence_by_did.setdefault(canonical_did_id(did).casefold(), evidence)
                validated: List[Dict[str, Any]] = []
                for linked_did in linked:
                    canonical = canonical_did_id(linked_did)
                    display_id = normalize_text(linked_did)
                    linked_key = canonical.casefold()
                    if not canonical or display_id.casefold() in baseline_keys:
                        continue
                    if not _contains_literal_reference(canonical, full_docs, "did"):
                        outputs[key]["missing_references"].append(
                            f"RAS-linked DID {canonical} was not found in DID document {document_id}."
                        )
                        continue
                    validated.append({
                        "reference_id": display_id,
                        "status": "New",
                        "source": "RAS Design Input Captured In",
                        "evidence_excerpt": "\n".join(part for part in (
                            evidence_by_did.get(linked_key, ""),
                            _evidence_snippet_for_reference(canonical, full_docs, "did"),
                        ) if part),
                    })
                deterministic[key] = validated
                bulk_input.append({
                    "EDO_tag": tag,
                    "EDO_Description": detail.get("Description"),
                    "location": detail.get("Location"),
                    "rationale": detail.get("Rationale"),
                    "existing_DID_references": baseline,
                    "validated_RAS_references": [
                        {
                            "reference_id": item.get("reference_id"),
                            "status": item.get("status"),
                            "linked_DID_references": item.get("linked_did_references", []),
                        }
                        for item in ras_refs
                    ],
                    "validated_RAS_linked_DID_candidates": [
                        item["reference_id"] for item in validated
                    ],
                })

            model_records: Dict[str, Dict[str, Any]] = {}
            docs: List[Any] = []
            metadata: List[Any] = []
            for batch in _batches(bulk_input, self.bulk_max_edos):
                payload = {
                    "client": self.client,
                    "product_family": self.product_family,
                    "product": self.product,
                    "DID_document_id": document_id,
                    "bulk_edos": batch,
                }
                try:
                    data, batch_docs, batch_metadata = self.runner.retrieval_call(
                        "call_4", document, payload
                    )
                    docs.extend(batch_docs)
                    metadata.extend(batch_metadata)
                    model_records.update(_bulk_records_by_edo(
                        data, "did_results", "did_assessments"
                    ))
                except Exception as exc:
                    LOGGER.exception("Bulk CALL-4 failed for DID document %s", document_id)
                    for item in batch:
                        outputs[normalize_text(item.get("EDO_tag")).casefold()][
                            "missing_references"
                        ].append(f"Bulk CALL-4 failed: {exc}")

            for detail in document_details:
                key = normalize_text(detail.get("EDO_tag")).casefold()
                output = outputs[key]
                baseline = extract_did_ids(detail.get("DID_ref"))
                record = model_records.get(key, {})
                refs, missing, duplicates = _normalize_reference_items(
                    record, baseline, docs, allow_extra=True, reference_kind="did"
                )
                output["references"].extend(
                    item for item in refs if item.get("status") != "Extra"
                )
                output["extra_references"].extend(
                    item for item in refs if item.get("status") == "Extra"
                )
                output["references"].extend(deterministic.get(key, []))
                output["missing_references"].extend(missing)
                output["duplicate_references"].extend(duplicates)
                output["documents"].append({
                    "document_id": document_id,
                    "collection": document.get("collection"),
                    "retrieved_evidence": [_metadata_evidence(item) for item in metadata],
                })

        for detail in details:
            key = normalize_text(detail.get("EDO_tag")).casefold()
            output = outputs[key]
            baseline = extract_did_ids(detail.get("DID_ref"))
            if not output["references"]:
                output["references"] = [
                    {"reference_id": item, "status": "Existing", "evidence_excerpt": ""}
                    for item in baseline
                ]
            output["references"] = _dedupe_reference_items(output["references"])
            output["extra_references"] = _dedupe_reference_items(output["extra_references"])
            output["missing_references"] = _dedupe(output["missing_references"])
            output["duplicate_references"] = _dedupe(output["duplicate_references"])
        return outputs

    def extract_verification_references(
        self,
        detail: Mapping[str, Any],
        did_analysis: Mapping[str, Any],
    ) -> Dict[str, Any]:
        did_items = [
            dict(item)
            for item in did_analysis.get("references", [])
            if normalize_text(item.get("status")) in {"Existing", "New"}
            and normalize_text(item.get("reference_id"))
        ]
        rtm_ids = extract_document_ids(detail.get("Verification_doc_num"))
        rtm_ids.extend(extract_document_ids(detail.get("Verification_Ref")))
        rtm_ids = _dedupe(rtm_ids)
        result: Dict[str, Any] = {
            "did_traces": [],
            "verification_evidence": [],
            "missing_documents": [],
            "unverified_reasons": [],
        }
        if not did_items:
            result["unverified_reasons"].append("No DID reference was available for verification traceability.")
            return result

        rtm_source_cache: Dict[str, List[Dict[str, Any]]] = {}
        for did_item in did_items:
            did_reference = normalize_text(did_item.get("reference_id"))
            ras_supported = (
                normalize_text(did_item.get("source")).casefold()
                == "ras design input captured in"
            )
            did_variants = did_reference_variants(did_reference)
            did_row_id = canonical_did_id(did_reference)
            if not rtm_ids:
                result["unverified_reasons"].append(f"No RTM document was identified for DID {did_reference}.")
                continue
            for rtm_id in rtm_ids:
                rtm_document = self._document(rtm_id)
                if not rtm_document:
                    result["missing_documents"].append(rtm_id)
                    result["unverified_reasons"].append(f"RTM document {rtm_id} was not found for DID {did_reference}.")
                    continue
                payload = {
                    "client": self.client,
                    "product_family": self.product_family,
                    "product": self.product,
                    "EDO_tag": detail.get("EDO_tag"),
                    "EDO_Description": detail.get("Description"),
                    "DID_reference": did_row_id,
                    "DID_reference_original": did_reference,
                    "DID_reference_variants": did_variants,
                    "RTM_document_id": rtm_id,
                    "baseline_verification_reference": detail.get("Verification_Ref"),
                }
                trace_data, rtm_docs, rtm_metadata = self.runner.retrieval_call(
                    "call_5_rtm",
                    rtm_document,
                    {"operation": "rtm_trace", **payload},
                )
                trace_record = _records_from(trace_data, "rtm_trace", "trace", "record")[0]
                if rtm_id not in rtm_source_cache:
                    try:
                        source_docs, source_metadata = self.runner.all_document_chunks(
                            "call_5_rtm", rtm_document,
                            {"bulk_mode": False, "RTM_document_id": rtm_id},
                        )
                        rtm_source_cache[rtm_id] = extract_rtm_trace_rows(
                            source_docs, source_metadata
                        )
                    except Exception:
                        LOGGER.exception("RTM row reconstruction failed for %s", rtm_id)
                        rtm_source_cache[rtm_id] = []
                source_records = rtm_source_cache[rtm_id]
                source_row, source_edo_confirmed = match_rtm_trace_row(
                    source_records, did_row_id, detail.get("EDO_tag")
                )
                if source_records:
                    did_record_found = source_row is not None
                    edo_trace_confirmed = source_edo_confirmed
                    edo_list_trace = normalize_text(
                        source_row.get("edo_list_trace") if source_row else ""
                    )
                    requirement_description = normalize_text(
                        source_row.get("requirement_description") if source_row else ""
                    )
                    trace_applicable = source_edo_confirmed or ras_supported
                    design_report = normalize_text(
                        source_row.get("design_verification_report")
                        if source_row and trace_applicable else ""
                    )
                    verification_ids = (
                        list(source_row.get("verification_document_ids", []))
                        if source_row and trace_applicable else []
                    )
                    status_hints = (
                        dict(source_row.get("verification_status_hints", {}))
                        if source_row and trace_applicable else {}
                    )
                else:
                    did_record_found = _as_bool(
                        _first_value(trace_record, "did_record_found")
                    ) or _contains_literal_reference(did_row_id, rtm_docs, "did")
                    edo_trace_confirmed = _as_bool(
                        _first_value(trace_record, "edo_trace_confirmed")
                    ) and _contains_literal_reference(
                        normalize_text(detail.get("EDO_tag")), rtm_docs
                    )
                    edo_list_trace = normalize_text(
                        _first_value(trace_record, "edo_list_trace")
                    )
                    requirement_description = normalize_text(
                        _first_value(
                            trace_record, "requirement_description", "did_description"
                        )
                    )
                    design_report = normalize_text(
                        _first_value(trace_record, "design_verification_report")
                    ) if edo_trace_confirmed else ""
                    verification_ids = [
                        normalize_text(item)
                        for item in _as_list(
                            _first_value(trace_record, "verification_document_ids")
                        )
                    ]
                    verification_ids.extend(extract_document_ids(design_report))
                    verification_ids = [
                        item for item in _dedupe(verification_ids)
                        if re.fullmatch(r"\d{8}", item)
                        and _contains_literal_reference(item, rtm_docs)
                    ]
                    status_hints = {}
                trace = {
                    "did_reference": did_reference,
                    "did_row_id": did_row_id,
                    "rtm_document_id": rtm_id,
                    "did_record_found": did_record_found,
                    "edo_trace_confirmed": edo_trace_confirmed,
                    "edo_list_trace": edo_list_trace,
                    "requirement_description": requirement_description,
                    "design_verification_report": design_report,
                    "verification_document_ids": verification_ids,
                    "verification_status_hints": status_hints,
                    "ras_supported_did": ras_supported,
                    "notes": normalize_text(_first_value(trace_record, "notes")),
                    "retrieved_evidence": [_metadata_evidence(item) for item in rtm_metadata],
                }
                result["did_traces"].append(trace)
                if not trace["did_record_found"]:
                    result["unverified_reasons"].append(
                        f"DID {did_reference} was not found in RTM {rtm_id}."
                    )
                if not edo_trace_confirmed:
                    result["unverified_reasons"].append(
                        f"RTM {rtm_id} did not explicitly confirm {detail.get('EDO_tag')} "
                        f"for DID {did_reference}"
                        + (
                            "; verification was still evaluated because the DID is "
                            "grounded in the applicable RAS Design Input Captured In field."
                            if ras_supported else "."
                        )
                    )
                if not verification_ids:
                    result["unverified_reasons"].append(
                        f"No explicit verification document ID was found in RTM {rtm_id} for DID {did_reference}."
                    )
                for verification_id in verification_ids:
                    evidence = self.verify_verification_evidence(
                        detail,
                        did_reference,
                        trace,
                        verification_id,
                    )
                    result["verification_evidence"].append(evidence)

        self._add_related_verification_reports(detail, result)
        result["verification_evidence"] = _dedupe_verification_evidence(result["verification_evidence"])
        result["missing_documents"] = _dedupe(result["missing_documents"])
        result["unverified_reasons"] = _dedupe(result["unverified_reasons"])
        return result

    def verify_verification_evidence(
        self,
        detail: Mapping[str, Any],
        did_reference: str,
        trace: Mapping[str, Any],
        verification_id: str,
    ) -> Dict[str, Any]:
        verification_documents = self._documents(verification_id)
        if not verification_documents:
            return {
                "did_reference": did_reference,
                "verification_document_id": verification_id,
                "status": "Unverified",
                "evidence_relevant": False,
                "evidence_excerpt": "",
                "location": "",
                "reason": f"Verification document {verification_id} was not found.",
                "retrieved_evidence": [],
            }
        payload = {
            "client": self.client,
            "product_family": self.product_family,
            "product": self.product,
            "EDO_tag": detail.get("EDO_tag"),
            "EDO_Description": detail.get("Description"),
            "DID_reference": canonical_did_id(did_reference),
            "DID_reference_original": did_reference,
            "DID_reference_variants": did_reference_variants(did_reference),
            "verification_document_id": verification_id,
            "RTM_EDO_List_Trace": trace.get("edo_list_trace"),
            "DID_requirement_description": trace.get("requirement_description"),
            "RTM_Design_Verification_Report": trace.get("design_verification_report"),
        }
        outcomes: List[Dict[str, Any]] = []
        for verification_document in verification_documents:
            try:
                data, docs, metadata = self.runner.retrieval_call(
                    "call_5_evidence",
                    verification_document,
                    {"operation": "verification_evidence", **payload},
                )
                records = _records_from(data, "verification_evidence", "evidence", "result")
                record = records[0] if records else {}
                status = normalize_text(_first_value(record, "status")).title()
                if status not in VALID_VERIFICATION_STATUSES:
                    status = "Unverified"
                relevant_value = _first_value(record, "evidence_relevant")
                excerpt = normalize_text(_first_value(record, "evidence_excerpt", "evidence"))
                requirement_match_found = _as_bool(_first_value(
                    record, "requirement_match_found", "did_requirement_matched"
                ))
                acceptance_result_found = _as_bool(_first_value(
                    record, "acceptance_result_found", "test_result_found"
                ))
                match_basis = normalize_text(_first_value(
                    record, "match_basis", "requirement_match_basis"
                ))
                result_evidence_type = normalize_text(_first_value(
                    record, "result_evidence_type", "pass_fail_basis"
                ))
                relevant = (
                    _as_bool(relevant_value)
                    if normalize_text(relevant_value)
                    else status in {"Pass", "Fail", "Not Applicable"} and bool(excerpt)
                )
                reason = normalize_text(_first_value(record, "reason"))
                if status in {"Pass", "Fail", "Not Applicable"} and (
                    not requirement_match_found or not acceptance_result_found
                ):
                    status, relevant = "Unverified", False
                    reason = (
                        f"{reason} The response did not prove both the target DID/"
                        "requirement match and an explicit applicable result."
                    ).strip()
                if not relevant or not excerpt:
                    status = "Unverified"
                    relevant = False
                elif not _contains_evidence_excerpt(excerpt, docs):
                    status = "Unverified"
                    relevant = False
                    reason = (
                        f"{reason} Evidence excerpt was not grounded in the retrieved verification document."
                    ).strip()
                deterministic_documents = self._all_verification_chunks(
                    verification_document, payload, docs
                )
                deterministic = _deterministic_verification_outcome(
                    did_reference, deterministic_documents
                )
                if not deterministic:
                    deterministic = _rtm_grounded_verification_outcome(
                        did_reference,
                        deterministic_documents,
                        trace.get("requirement_description"),
                        detail.get("Description"),
                        trace.get("verification_status_hints", {}).get(
                            verification_id, {}
                        ),
                    )
                if deterministic:
                    status = deterministic["status"]
                    relevant = True
                    requirement_match_found = True
                    acceptance_result_found = True
                    match_basis = deterministic["match_basis"]
                    result_evidence_type = deterministic["result_evidence_type"]
                    excerpt = deterministic["evidence_excerpt"]
                    reason = deterministic["reason"]
                outcomes.append({
                    "did_reference": did_reference,
                    "verification_document_id": verification_id,
                    "status": status,
                    "evidence_relevant": relevant,
                    "requirement_match_found": requirement_match_found,
                    "acceptance_result_found": acceptance_result_found,
                    "match_basis": match_basis,
                    "result_evidence_type": result_evidence_type,
                    "evidence_excerpt": excerpt if relevant else "",
                    "location": normalize_text(_first_value(record, "location", "page", "section")),
                    "reason": reason,
                    "source_document": verification_document.get("document_name"),
                    "retrieved_evidence": [_metadata_evidence(item) for item in metadata],
                })
            except Exception as exc:
                LOGGER.exception(
                    "CALL-5 evidence failed for %s collection %s",
                    verification_id,
                    verification_document.get("collection"),
                )
                outcomes.append({
                    "did_reference": did_reference,
                    "verification_document_id": verification_id,
                    "status": "Unverified",
                    "evidence_relevant": False,
                    "evidence_excerpt": "",
                    "location": "",
                    "reason": f"Verification source processing failed: {exc}",
                    "source_document": verification_document.get("document_name"),
                    "retrieved_evidence": [],
                })

        status_rank = {"Fail": 4, "Pass": 3, "Not Applicable": 2, "Unverified": 1}
        outcomes.sort(key=lambda item: status_rank.get(item.get("status"), 0), reverse=True)
        return outcomes[0]

    def _all_verification_chunks(
        self,
        verification_document: Mapping[str, Any],
        payload: Mapping[str, Any],
        retrieved_documents: Sequence[Any],
    ) -> List[Any]:
        """Load the complete report for deterministic status validation.

        CALL-5 sends only targeted top-K chunks to the LLM. A report's signed
        conclusion, checkbox result, or summary can be outside those chunks.
        The full set is scanned locally and is never added to the LLM context.
        ``all_document_chunks`` already caches by collection, so repeated DID
        checks against the same report do not repeatedly query ChromaDB.
        """
        try:
            documents, _ = self.runner.all_document_chunks(
                "call_5_evidence", verification_document, payload
            )
            if documents:
                return list(documents)
        except Exception as exc:
            LOGGER.warning(
                "Could not load all verification chunks for %s; using retrieved chunks: %s",
                verification_document.get("document_name")
                or verification_document.get("collection"),
                exc,
            )
        return list(retrieved_documents)

    def _add_related_verification_reports(
        self,
        detail: Mapping[str, Any],
        result: MutableMapping[str, Any],
    ) -> None:
        """Discover grounded retest/follow-up reports via a shared protocol ID."""
        evidence = list(result.get("verification_evidence", []))
        traces = list(result.get("did_traces", []))
        if not evidence or not traces:
            return
        existing_pairs = {
            (
                canonical_did_id(item.get("did_reference")).casefold(),
                normalize_text(item.get("verification_document_id")).casefold(),
            )
            for item in evidence
        }
        report_documents: List[Tuple[Dict[str, Any], set[str]]] = []
        for document in self.documents:
            name = " | ".join(normalize_text(document.get(key)) for key in (
                "document_name", "originalfilename", "aliasname"
            ))
            if re.search(r"\b(?:vvr|verification|test report)\b", name, re.IGNORECASE):
                report_documents.append((document, set(extract_document_ids(name))))

        added: List[Dict[str, Any]] = []
        for trace in traces:
            did = normalize_text(trace.get("did_reference"))
            did_key = canonical_did_id(did).casefold()
            seed_ids: set[str] = set()
            for item in evidence:
                if canonical_did_id(item.get("did_reference")).casefold() != did_key:
                    continue
                verification_id = normalize_text(item.get("verification_document_id"))
                seed_ids.update(extract_document_ids(item.get("source_document")))
                seed_ids.update(extract_document_ids(verification_id))
                for mapped in self._documents(verification_id):
                    seed_ids.update(extract_document_ids(" | ".join(
                        normalize_text(mapped.get(key)) for key in (
                            "document_name", "originalfilename", "aliasname"
                        )
                    )))
            for document, candidate_ids in report_documents:
                if not seed_ids.intersection(candidate_ids):
                    continue
                primary_ids = extract_document_ids(" | ".join(
                    normalize_text(document.get(key)) for key in (
                        "document_name", "originalfilename", "aliasname"
                    )
                ))
                if not primary_ids:
                    continue
                candidate_id = primary_ids[0]
                pair = (did_key, candidate_id.casefold())
                if pair in existing_pairs:
                    continue
                outcome = self.verify_verification_evidence(
                    detail, did, trace, candidate_id
                )
                if outcome.get("status") in {"Pass", "Fail", "Not Applicable"}:
                    existing_pairs.add(pair)
                    added.append(outcome)
        if added:
            LOGGER.info(
                "Added %s grounded related verification report(s) for %s",
                len(added), detail.get("EDO_tag"),
            )
            result["verification_evidence"] = evidence + added

    def extract_verification_references_bulk(
        self,
        details: Sequence[Mapping[str, Any]],
        did_by_edo: Mapping[str, Mapping[str, Any]],
    ) -> Dict[str, Dict[str, Any]]:
        """Batch all EDO/DID trace requests by RTM document."""
        results: Dict[str, Dict[str, Any]] = {
            normalize_text(detail.get("EDO_tag")).casefold(): {
                "did_traces": [], "verification_evidence": [],
                "missing_documents": [], "unverified_reasons": [],
            }
            for detail in details
        }
        requests_by_rtm: Dict[str, List[Dict[str, Any]]] = {}
        for detail in details:
            tag = normalize_text(detail.get("EDO_tag"))
            key = tag.casefold()
            did_items = [
                dict(item)
                for item in did_by_edo.get(key, {}).get("references", [])
                if normalize_text(item.get("status")) in {"Existing", "New"}
                and normalize_text(item.get("reference_id"))
            ]
            if not did_items:
                results[key]["unverified_reasons"].append(
                    "No DID reference was available for verification traceability."
                )
                continue
            rtm_ids = extract_document_ids(detail.get("Verification_doc_num"))
            rtm_ids.extend(extract_document_ids(detail.get("Verification_Ref")))
            rtm_ids = _dedupe(rtm_ids)
            if not rtm_ids:
                results[key]["unverified_reasons"].append(
                    f"No RTM document was identified for {tag}."
                )
                continue
            for rtm_id in rtm_ids:
                for did_item in did_items:
                    did_reference = normalize_text(did_item.get("reference_id"))
                    requests_by_rtm.setdefault(rtm_id, []).append({
                        "EDO_tag": tag,
                        "EDO_Description": detail.get("Description"),
                        "DID_reference": canonical_did_id(did_reference),
                        "DID_reference_original": did_reference,
                        "DID_reference_variants": did_reference_variants(did_reference),
                        "RTM_document_id": rtm_id,
                        "baseline_verification_reference": detail.get("Verification_Ref"),
                        "ras_supported_did": (
                            normalize_text(did_item.get("source")).casefold()
                            == "ras design input captured in"
                        ),
                        "detail": detail,
                    })

        evidence_targets: Dict[str, List[Dict[str, Any]]] = {}
        for rtm_id, trace_requests in requests_by_rtm.items():
            rtm_document = self._document(rtm_id)
            if not rtm_document:
                for request in trace_requests:
                    key = normalize_text(request["EDO_tag"]).casefold()
                    results[key]["missing_documents"].append(rtm_id)
                    results[key]["unverified_reasons"].append(
                        f"RTM document {rtm_id} was not found for DID "
                        f"{request['DID_reference_original']}."
                    )
                continue
            try:
                full_rtm_docs, full_rtm_metadata = self.runner.all_document_chunks(
                    "call_5_rtm", rtm_document,
                    {"bulk_mode": True, "RTM_document_id": rtm_id},
                )
            except Exception as exc:
                LOGGER.exception("Bulk RTM full-document retrieval failed for %s", rtm_id)
                full_rtm_docs, full_rtm_metadata = [], []
                for request in trace_requests:
                    results[normalize_text(request["EDO_tag"]).casefold()][
                        "unverified_reasons"
                    ].append(f"RTM full-document retrieval failed for {rtm_id}: {exc}")
            deterministic_trace_rows = extract_rtm_trace_rows(
                full_rtm_docs, full_rtm_metadata
            )
            trace_records: List[Dict[str, Any]] = []
            rtm_docs: List[Any] = []
            rtm_metadata: List[Any] = []
            for request_batch in _batches(
                trace_requests, self.bulk_max_trace_requests
            ):
                public_requests = [
                    {key: value for key, value in request.items() if key != "detail"}
                    for request in request_batch
                ]
                try:
                    trace_data, batch_docs, batch_metadata = self.runner.retrieval_call(
                        "call_5_rtm",
                        rtm_document,
                        {
                            "operation": "bulk_rtm_trace",
                            "client": self.client,
                            "product_family": self.product_family,
                            "product": self.product,
                            "RTM_document_id": rtm_id,
                            "trace_requests": public_requests,
                        },
                    )
                    rtm_docs.extend(batch_docs)
                    rtm_metadata.extend(batch_metadata)
                    trace_records.extend(_records_from(
                        trace_data, "trace_results", "rtm_traces", "traces", "results"
                    ))
                except Exception as exc:
                    LOGGER.exception("Bulk CALL-5 RTM failed for %s", rtm_id)
                    for request in request_batch:
                        results[normalize_text(request["EDO_tag"]).casefold()][
                            "unverified_reasons"
                        ].append(f"Bulk RTM trace failed for {rtm_id}: {exc}")
            trace_map = {
                _bulk_trace_key(
                    _first_value(record, "EDO_tag", "edo"),
                    _first_value(record, "DID_reference", "did_reference_original", "did"),
                ): record
                for record in trace_records
            }
            validation_docs = full_rtm_docs or rtm_docs
            for request in trace_requests:
                tag = normalize_text(request["EDO_tag"])
                key = tag.casefold()
                did_original = normalize_text(request["DID_reference_original"])
                did_row_id = canonical_did_id(did_original)
                ras_supported = _as_bool(request.get("ras_supported_did"))
                record = trace_map.get(_bulk_trace_key(tag, did_row_id), {})
                source_row, source_edo_confirmed = match_rtm_trace_row(
                    deterministic_trace_rows, did_row_id, tag
                )
                if deterministic_trace_rows:
                    # The row relationship is authoritative. Do not allow an
                    # LLM to combine a DID, EDO trace, and report from separate
                    # RTM rows.
                    did_record_found = source_row is not None
                    edo_trace_confirmed = source_edo_confirmed
                    edo_list_trace = normalize_text(
                        source_row.get("edo_list_trace") if source_row else ""
                    )
                    requirement_description = normalize_text(
                        source_row.get("requirement_description") if source_row else ""
                    )
                    trace_applicable = source_edo_confirmed or ras_supported
                    design_report = normalize_text(
                        source_row.get("design_verification_report")
                        if source_row and trace_applicable else ""
                    )
                    verification_ids = (
                        list(source_row.get("verification_document_ids", []))
                        if source_row and trace_applicable else []
                    )
                    status_hints = (
                        dict(source_row.get("verification_status_hints", {}))
                        if source_row and trace_applicable else {}
                    )
                    trace_source_location = normalize_text(
                        source_row.get("source_location") if source_row else ""
                    )
                else:
                    # Backward compatibility for legacy collections that do
                    # not preserve RTM rows/metadata.
                    did_record_found = _as_bool(
                        _first_value(record, "did_record_found")
                    ) or _contains_literal_reference(did_row_id, validation_docs, "did")
                    edo_trace_confirmed = _as_bool(
                        _first_value(record, "edo_trace_confirmed")
                    ) and _contains_literal_reference(tag, validation_docs)
                    edo_list_trace = normalize_text(
                        _first_value(record, "edo_list_trace")
                    )
                    requirement_description = normalize_text(
                        _first_value(record, "requirement_description", "did_description")
                    )
                    design_report = normalize_text(
                        _first_value(record, "design_verification_report")
                    ) if edo_trace_confirmed else ""
                    verification_ids = [
                        normalize_text(item)
                        for item in _as_list(
                            _first_value(record, "verification_document_ids")
                        )
                    ]
                    verification_ids.extend(extract_document_ids(design_report))
                    verification_ids = [
                        item for item in _dedupe(verification_ids)
                        if re.fullmatch(r"\d{8}", item)
                        and _contains_literal_reference(item, validation_docs)
                    ]
                    status_hints = {}
                    trace_source_location = ""
                trace = {
                    "did_reference": did_original,
                    "did_row_id": did_row_id,
                    "rtm_document_id": rtm_id,
                    "did_record_found": did_record_found,
                    "edo_trace_confirmed": edo_trace_confirmed,
                    "edo_list_trace": edo_list_trace,
                    "requirement_description": requirement_description,
                    "design_verification_report": design_report,
                    "verification_document_ids": verification_ids,
                    "verification_status_hints": status_hints,
                    "ras_supported_did": ras_supported,
                    "notes": " ".join(part for part in (
                        normalize_text(_first_value(record, "notes")),
                        trace_source_location,
                    ) if part),
                    "retrieved_evidence": [
                        _metadata_evidence(item) for item in rtm_metadata
                    ],
                }
                results[key]["did_traces"].append(trace)
                if not did_record_found:
                    results[key]["unverified_reasons"].append(
                        f"DID {did_original} was not found in RTM {rtm_id}."
                    )
                if not edo_trace_confirmed:
                    results[key]["unverified_reasons"].append(
                        f"RTM {rtm_id} did not explicitly confirm {tag} for DID {did_original}"
                        + (
                            "; verification was still evaluated because the DID is "
                            "grounded in the applicable RAS Design Input Captured In field."
                            if ras_supported else "."
                        )
                    )
                if not verification_ids:
                    results[key]["unverified_reasons"].append(
                        f"No explicit verification document ID was found in RTM {rtm_id} "
                        f"for DID {did_original}."
                    )
                for verification_id in verification_ids:
                    evidence_targets.setdefault(verification_id, []).append({
                        "EDO_tag": tag,
                        "EDO_Description": request["detail"].get("Description"),
                        "DID_reference": did_row_id,
                        "DID_reference_original": did_original,
                        "DID_reference_variants": did_reference_variants(did_original),
                        "verification_document_id": verification_id,
                        "RTM_EDO_List_Trace": trace.get("edo_list_trace"),
                        "DID_requirement_description": requirement_description,
                        "RTM_Design_Verification_Report": design_report,
                        "RTM_verification_status_hint": status_hints.get(
                            verification_id, {}
                        ),
                    })

        if evidence_targets:
            worker_count = min(self.max_concurrent_evidence_calls, len(evidence_targets))
            with ThreadPoolExecutor(max_workers=worker_count) as executor:
                futures = {
                    executor.submit(
                        self._verify_evidence_targets_bulk, verification_id, targets
                    ): verification_id
                    for verification_id, targets in evidence_targets.items()
                }
                for future in as_completed(futures):
                    verification_id = futures[future]
                    try:
                        outcomes = future.result()
                    except Exception as exc:
                        LOGGER.exception(
                            "Bulk evidence group failed for %s", verification_id
                        )
                        outcomes = [{
                            "EDO_tag": target["EDO_tag"],
                            "did_reference": target["DID_reference_original"],
                            "verification_document_id": verification_id,
                            "status": "Unverified", "evidence_relevant": False,
                            "evidence_excerpt": "", "location": "",
                            "reason": f"Bulk evidence processing failed: {exc}",
                            "retrieved_evidence": [],
                        } for target in evidence_targets[verification_id]]
                    for outcome in outcomes:
                        key = normalize_text(outcome.pop("EDO_tag", "")).casefold()
                        if key in results:
                            results[key]["verification_evidence"].append(outcome)

        details_by_key = {
            normalize_text(detail.get("EDO_tag")).casefold(): detail
            for detail in details
        }
        for key, result in results.items():
            detail = details_by_key.get(key)
            if detail:
                self._add_related_verification_reports(detail, result)
            result["verification_evidence"] = _dedupe_verification_evidence(
                result["verification_evidence"]
            )
            result["missing_documents"] = _dedupe(result["missing_documents"])
            result["unverified_reasons"] = _dedupe(result["unverified_reasons"])
        return results

    def _verify_evidence_targets_bulk(
        self,
        verification_id: str,
        targets: Sequence[Mapping[str, Any]],
    ) -> List[Dict[str, Any]]:
        """Use one evidence call per physical verification document."""
        verification_documents = self._documents(verification_id)
        if not verification_documents:
            return [{
                "EDO_tag": target.get("EDO_tag"),
                "did_reference": target.get("DID_reference_original"),
                "verification_document_id": verification_id,
                "status": "Unverified", "evidence_relevant": False,
                "evidence_excerpt": "", "location": "",
                "reason": f"Verification document {verification_id} was not found.",
                "retrieved_evidence": [],
            } for target in targets]

        outcomes_by_target: Dict[Tuple[str, str], List[Dict[str, Any]]] = {
            _bulk_trace_key(target.get("EDO_tag"), target.get("DID_reference")): []
            for target in targets
        }
        for verification_document in verification_documents:
            try:
                data, docs, metadata = self.runner.retrieval_call(
                    "call_5_evidence",
                    verification_document,
                    {
                        "operation": "bulk_verification_evidence",
                        "client": self.client,
                        "product_family": self.product_family,
                        "product": self.product,
                        "verification_document_id": verification_id,
                        "evidence_requests": list(targets),
                    },
                )
                deterministic_documents = self._all_verification_chunks(
                    verification_document,
                    {
                        "operation": "bulk_verification_evidence",
                        "verification_document_id": verification_id,
                    },
                    docs,
                )
                records = _records_from(
                    data, "evidence_results", "verification_evidence", "results"
                )
                record_map = {
                    _bulk_trace_key(
                        _first_value(record, "EDO_tag", "edo"),
                        _first_value(record, "DID_reference", "did_reference_original", "did"),
                    ): record
                    for record in records
                }
                for target in targets:
                    target_key = _bulk_trace_key(
                        target.get("EDO_tag"), target.get("DID_reference")
                    )
                    record = record_map.get(target_key, {})
                    status = normalize_text(_first_value(record, "status")).title()
                    if status not in VALID_VERIFICATION_STATUSES:
                        status = "Unverified"
                    excerpt = normalize_text(
                        _first_value(record, "evidence_excerpt", "evidence")
                    )
                    requirement_match_value = _first_value(
                        record, "requirement_match_found", "did_requirement_matched"
                    )
                    result_found_value = _first_value(
                        record, "acceptance_result_found", "test_result_found"
                    )
                    requirement_match_found = _as_bool(requirement_match_value)
                    acceptance_result_found = _as_bool(result_found_value)
                    match_basis = normalize_text(
                        _first_value(record, "match_basis", "requirement_match_basis")
                    )
                    result_evidence_type = normalize_text(
                        _first_value(record, "result_evidence_type", "pass_fail_basis")
                    )
                    relevant_value = _first_value(record, "evidence_relevant")
                    relevant = (
                        _as_bool(relevant_value) if normalize_text(relevant_value)
                        else status in {"Pass", "Fail", "Not Applicable"} and bool(excerpt)
                    )
                    reason = normalize_text(_first_value(record, "reason"))
                    if status in {"Pass", "Fail", "Not Applicable"} and (
                        not requirement_match_found or not acceptance_result_found
                    ):
                        status, relevant = "Unverified", False
                        reason = (
                            f"{reason} The response did not prove both the target DID/"
                            "requirement match and an explicit applicable result."
                        ).strip()
                    if not relevant or not excerpt:
                        status, relevant = "Unverified", False
                    elif not _contains_evidence_excerpt(excerpt, docs):
                        status, relevant = "Unverified", False
                        reason = (
                            f"{reason} Evidence excerpt was not grounded in the retrieved "
                            "verification document."
                        ).strip()
                    deterministic = _deterministic_verification_outcome(
                        target.get("DID_reference_original"),
                        deterministic_documents,
                    )
                    if not deterministic:
                        deterministic = _rtm_grounded_verification_outcome(
                            target.get("DID_reference_original"),
                            deterministic_documents,
                            target.get("DID_requirement_description"),
                            target.get("EDO_Description"),
                            target.get("RTM_verification_status_hint", {}),
                        )
                    if deterministic:
                        status = deterministic["status"]
                        relevant = True
                        requirement_match_found = True
                        acceptance_result_found = True
                        match_basis = deterministic["match_basis"]
                        result_evidence_type = deterministic["result_evidence_type"]
                        excerpt = deterministic["evidence_excerpt"]
                        reason = deterministic["reason"]
                    outcomes_by_target[target_key].append({
                        "EDO_tag": target.get("EDO_tag"),
                        "did_reference": target.get("DID_reference_original"),
                        "verification_document_id": verification_id,
                        "status": status,
                        "evidence_relevant": relevant,
                        "requirement_match_found": requirement_match_found,
                        "acceptance_result_found": acceptance_result_found,
                        "match_basis": match_basis,
                        "result_evidence_type": result_evidence_type,
                        "evidence_excerpt": excerpt if relevant else "",
                        "location": normalize_text(
                            _first_value(record, "location", "page", "section")
                        ),
                        "reason": reason,
                        "source_document": verification_document.get("document_name"),
                        "retrieved_evidence": [
                            _metadata_evidence(item) for item in metadata
                        ],
                    })
            except Exception as exc:
                LOGGER.exception(
                    "Bulk CALL-5 evidence failed for %s collection %s",
                    verification_id, verification_document.get("collection"),
                )
                for target in targets:
                    target_key = _bulk_trace_key(
                        target.get("EDO_tag"), target.get("DID_reference")
                    )
                    outcomes_by_target[target_key].append({
                        "EDO_tag": target.get("EDO_tag"),
                        "did_reference": target.get("DID_reference_original"),
                        "verification_document_id": verification_id,
                        "status": "Unverified", "evidence_relevant": False,
                        "evidence_excerpt": "", "location": "",
                        "reason": f"Verification source processing failed: {exc}",
                        "source_document": verification_document.get("document_name"),
                        "retrieved_evidence": [],
                    })

        status_rank = {"Fail": 4, "Pass": 3, "Not Applicable": 2, "Unverified": 1}
        selected: List[Dict[str, Any]] = []
        for outcomes in outcomes_by_target.values():
            outcomes.sort(
                key=lambda item: status_rank.get(item.get("status"), 0), reverse=True
            )
            if outcomes:
                selected.append(outcomes[0])
        return selected

    def finalize_assessments_bulk(
        self,
        assessments: Sequence[MutableMapping[str, Any]],
    ) -> None:
        """Return risk classification and recommendation in one bulk CALL-6."""
        records: Dict[str, Dict[str, Any]] = {}
        for batch in _batches(assessments, self.bulk_max_edos):
            payload = {
                "bulk_assessments": [_compact_assessment(item) for item in batch]
            }
            try:
                data = self.runner.context_call("call_6", payload)
                records.update(_bulk_records_by_edo(
                    data, "assessment_results", "risk_and_recommendation_results"
                ))
            except Exception as exc:
                LOGGER.exception("Bulk CALL-6 risk/recommendation failed")
                for assessment in batch:
                    assessment.setdefault("processing_errors", []).append(
                        f"Bulk CALL-6 risk/recommendation failed: {exc}"
                    )

        for assessment in assessments:
            key = normalize_text(assessment.get("EDO_tag")).casefold()
            record = records.get(key, {})
            classification = normalize_text(_first_value(
                record, "classification", "risk_classification"
            )).title()
            reason = normalize_text(_first_value(
                record, "risk_reason", "reason", "risk_rationale"
            ))
            if classification not in VALID_RISK_CLASSIFICATIONS:
                risk = _fallback_risk(assessment)
            else:
                risk = {"classification": classification, "reason": reason}
            recommendation = normalize_text(_first_value(
                record, "Recommendation", "recommendation"
            ))
            remarks = normalize_text(_first_value(record, "Remarks", "remarks"))
            if not recommendation and not remarks:
                recommendation_result = _fallback_recommendation(assessment)
            else:
                recommendation_result = {
                    "Recommendation": recommendation, "Remarks": remarks,
                }
            assessment["risk"] = risk
            assessment["recommendation"] = recommendation_result
            observations = _traceability_observations(assessment)
            if observations:
                existing_remarks = normalize_text(
                    assessment["recommendation"].get("Remarks")
                )
                observation_text = (
                    "Traceability observations:\n- " + "\n- ".join(observations)
                )
                assessment["recommendation"]["Remarks"] = (
                    f"{existing_remarks}\n\n{observation_text}"
                    if existing_remarks else observation_text
                )

    def determine_risk_classification(self, assessment: Mapping[str, Any]) -> Dict[str, str]:
        try:
            data = self.runner.context_call(
                "call_6", assessment
            )
            record = _records_from(data, "risk_classification", "result")[0]
            classification = normalize_text(_first_value(record, "classification", "risk_classification")).title()
            reason = normalize_text(_first_value(record, "reason", "rationale"))
            if classification in VALID_RISK_CLASSIFICATIONS:
                return {"classification": classification, "reason": reason}
        except Exception as exc:
            LOGGER.warning("CALL-6 failed; using deterministic fallback: %s", exc)
        return _fallback_risk(assessment)

    def generate_recommendation_and_remarks(self, assessment: Mapping[str, Any]) -> Dict[str, str]:
        try:
            data = self.runner.context_call(
                "call_7", assessment
            )
            record = _records_from(data, "recommendation_and_remarks", "result")[0]
            recommendation = normalize_text(_first_value(record, "Recommendation", "recommendation"))
            remarks = normalize_text(_first_value(record, "Remarks", "remarks"))
            if recommendation or remarks:
                return {"Recommendation": recommendation, "Remarks": remarks}
        except Exception as exc:
            LOGGER.warning("CALL-7 failed; using deterministic fallback: %s", exc)
        return _fallback_recommendation(assessment)

    def process_edo(self, edo: Mapping[str, Any]) -> Dict[str, Any]:
        tag = normalize_text(edo.get("EDO_tag"))
        errors: List[str] = []
        try:
            detail = self.get_edo_details(edo)
        except Exception as exc:
            LOGGER.exception("CALL-2 failed for %s", tag)
            detail = {
                "EDO_tag": tag,
                "Description": normalize_text(edo.get("EDO_Description")),
                "Location": "", "DID_doc_num": "", "DID_ref": "",
                "RAS_doc_num": "", "RAS_ref": "", "Rationale": "",
                "Verification_doc_num": "", "Verification_Ref": "",
                "Manufacturing_Impact": "", "Component_Specification": "",
            }
            errors.append(f"CALL-2: {exc}")

        try:
            ras = self.identify_ras_references(detail)
        except Exception as exc:
            LOGGER.exception("CALL-3 failed for %s", tag)
            ras = {"references": [], "missing_references": ["RAS validation failed"], "duplicate_references": [], "documents": []}
            errors.append(f"CALL-3: {exc}")
        try:
            did = self.identify_did_references(detail, ras)
        except Exception as exc:
            LOGGER.exception("CALL-4 failed for %s", tag)
            did = {"references": [], "extra_references": [], "missing_references": ["DID validation failed"], "duplicate_references": [], "documents": []}
            errors.append(f"CALL-4: {exc}")
        did = _normalize_ras_linked_did_references(
            did, ras, detail.get("DID_ref")
        )
        if ENABLE_CALLS_5_TO_7:
            try:
                verification = self.extract_verification_references(detail, did)
            except Exception as exc:
                LOGGER.exception("CALL-5 failed for %s", tag)
                verification = {
                    "did_traces": [], "verification_evidence": [],
                    "missing_documents": [],
                    "unverified_reasons": [
                        "Verification traceability processing failed"
                    ],
                }
                errors.append(f"CALL-5: {exc}")
        else:
            LOGGER.info(
                "CALL-5, CALL-6, and CALL-7 are temporarily disabled for %s",
                tag,
            )
            verification = {
                "did_traces": [], "verification_evidence": [],
                "missing_documents": [], "unverified_reasons": [],
            }

        # A DID is applicable to this EDO only when the same RTM row contains
        # the target EDO in its EDO List Trace column. RAS/DID discovery alone
        # is not sufficient (for example, DID 48826 exists in the RTM but is
        # traced to EDO-0030/EDO-0043 rather than EDO-0022).
        did = _filter_did_references_to_confirmed_edo_trace(
            did, verification, tag
        )

        assessment: Dict[str, Any] = {
            **detail,
            "Existing_EDO_Rationale": detail.get("Rationale"),
            "ras_analysis": ras,
            "did_analysis": did,
            "verification_analysis": verification,
            "processing_errors": errors,
        }
        assessment["Rationale"] = _select_edo_rationale(detail, ras)
        if ENABLE_CALLS_5_TO_7:
            assessment["risk"] = self.determine_risk_classification(
                _compact_assessment(assessment)
            )
            recommendation_input = _compact_assessment(assessment)
            recommendation_input["risk"] = assessment["risk"]
            assessment["recommendation"] = self.generate_recommendation_and_remarks(
                recommendation_input
            )
            observations = _traceability_observations(assessment)
            if observations:
                existing_remarks = normalize_text(
                    assessment["recommendation"].get("Remarks")
                )
                observation_text = (
                    "Traceability observations:\n- " + "\n- ".join(observations)
                )
                assessment["recommendation"]["Remarks"] = (
                    f"{existing_remarks}\n\n{observation_text}"
                    if existing_remarks else observation_text
                )
        else:
            assessment["risk"] = {"classification": "", "reason": ""}
            assessment["recommendation"] = {
                "Recommendation": "", "Remarks": ""
            }
        return assessment

    def run_bulk(self) -> str:
        """Execute document-grouped analysis instead of per-EDO model calls."""
        bulk_started = time.perf_counter()
        stage_started = bulk_started
        applicable_edos = self.get_applicable_edos()
        if not applicable_edos:
            raise RuntimeError(
                "The EDO List contained no rows with Applicability exactly Applicable."
            )
        LOGGER.info(
            "Bulk SOP applicability/source loading completed for %s EDO(s) in %.2fs",
            len(applicable_edos), time.perf_counter() - stage_started,
        )

        stage_started = time.perf_counter()
        if ENABLE_LLM_CALLS_1_AND_2:
            details, errors_by_edo = self.get_edo_details_bulk(applicable_edos)
        else:
            details = []
            errors_by_edo = {}
            for edo in applicable_edos:
                tag = normalize_text(edo.get("EDO_tag"))
                key = tag.casefold()
                errors_by_edo[key] = []
                try:
                    details.append(self.get_edo_details_from_source(edo))
                except Exception as exc:
                    LOGGER.exception("Bulk source detail extraction failed for %s", tag)
                    errors_by_edo[key].append(f"CALL-2/source extraction: {exc}")
                    details.append({
                        "EDO_tag": tag,
                        "Description": normalize_text(edo.get("EDO_Description")),
                        "Location": "", "DID_doc_num": "", "DID_ref": "",
                        "RAS_doc_num": "", "RAS_ref": "", "Rationale": "",
                        "RAS_Display_Rationale": "", "Verification_doc_num": "",
                        "Verification_Ref": "", "Manufacturing_Impact": "",
                        "Component_Specification": "",
                    })
        LOGGER.info(
            "Bulk SOP source detail extraction completed in %.2fs",
            time.perf_counter() - stage_started,
        )

        stage_started = time.perf_counter()
        ras_by_edo = self.identify_ras_references_bulk(details)
        LOGGER.info("Bulk CALL-3 completed in %.2fs", time.perf_counter() - stage_started)
        stage_started = time.perf_counter()
        did_by_edo = self.identify_did_references_bulk(details, ras_by_edo)
        for detail in details:
            key = normalize_text(detail.get("EDO_tag")).casefold()
            did_by_edo[key] = _normalize_ras_linked_did_references(
                did_by_edo.get(key, {}),
                ras_by_edo.get(key, {}),
                detail.get("DID_ref"),
            )
        LOGGER.info("Bulk CALL-4 completed in %.2fs", time.perf_counter() - stage_started)
        if ENABLE_CALLS_5_TO_7:
            stage_started = time.perf_counter()
            verification_by_edo = self.extract_verification_references_bulk(
                details, did_by_edo
            )
            LOGGER.info(
                "Bulk CALL-5 trace/evidence completed in %.2fs",
                time.perf_counter() - stage_started,
            )
        else:
            verification_by_edo = {
                normalize_text(detail.get("EDO_tag")).casefold(): {
                    "did_traces": [], "verification_evidence": [],
                    "missing_documents": [], "unverified_reasons": [],
                }
                for detail in details
            }

        assessments: List[Dict[str, Any]] = []
        for detail in details:
            key = normalize_text(detail.get("EDO_tag")).casefold()
            ras = ras_by_edo.get(key, {
                "references": [], "missing_references": ["RAS bulk result missing"],
                "duplicate_references": [], "documents": [],
            })
            did = did_by_edo.get(key, {
                "references": [], "extra_references": [],
                "missing_references": ["DID bulk result missing"],
                "duplicate_references": [], "documents": [],
            })
            verification = verification_by_edo.get(key, {
                "did_traces": [], "verification_evidence": [],
                "missing_documents": [], "unverified_reasons": [],
            })
            did = _filter_did_references_to_confirmed_edo_trace(
                did, verification, detail.get("EDO_tag")
            )
            assessment: Dict[str, Any] = {
                **detail,
                "Existing_EDO_Rationale": detail.get("Rationale"),
                "ras_analysis": ras,
                "did_analysis": did,
                "verification_analysis": verification,
                "processing_errors": errors_by_edo.get(key, []),
            }
            assessment["Rationale"] = _select_edo_rationale(detail, ras)
            assessments.append(assessment)

        if ENABLE_CALLS_5_TO_7:
            stage_started = time.perf_counter()
            self.finalize_assessments_bulk(assessments)
            LOGGER.info(
                "Bulk combined CALL-6/CALL-7 completed in %.2fs",
                time.perf_counter() - stage_started,
            )
        else:
            for assessment in assessments:
                assessment["risk"] = {"classification": "", "reason": ""}
                assessment["recommendation"] = {
                    "Recommendation": "", "Remarks": "",
                }
        output = generate_sop_excel(assessments, self.config)
        LOGGER.info(
            "Bulk SOP template generation completed in %.2fs: %s",
            time.perf_counter() - bulk_started, output,
        )
        return output

    def run(self) -> str:
        LOGGER.info("Starting SOP template generation for %s/%s/%s", self.client, self.product_family, self.product)
        if self.bulk_llm_calls:
            enabled_prompts = ["call_1", "call_3", "call_4"]
            if ENABLE_LLM_CALLS_1_AND_2:
                enabled_prompts.append("call_2")
            if ENABLE_CALLS_5_TO_7:
                enabled_prompts.extend(("call_5_rtm", "call_5_evidence", "call_6"))
        else:
            enabled_prompts = list(DB_PROMPT_NAMES) if ENABLE_CALLS_5_TO_7 else [
                "call_1", "call_2", "call_3", "call_4"
            ]
        self.prompts.validate_all(enabled_prompts)
        self.load_documents()
        if self.bulk_llm_calls:
            return self.run_bulk()
        applicable_edos = self.get_applicable_edos()
        if not applicable_edos:
            raise RuntimeError("CALL-1 returned no EDO rows with Applicability exactly Applicable.")
        records: List[Dict[str, Any]] = []
        for edo in applicable_edos:
            try:
                records.append(self.process_edo(edo))
            except Exception as exc:
                LOGGER.exception("Unexpected SOP processing failure for %s", edo.get("EDO_tag"))
                records.append(_failed_record(edo, exc))
        return generate_sop_excel(records, self.config)


def _dedupe_reference_items(items: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    rank = {"Existing": 3, "New": 2, "Extra": 1}
    selected: Dict[str, Dict[str, Any]] = {}
    for raw in items:
        item = dict(raw)
        reference_id = normalize_text(item.get("reference_id"))
        status = normalize_text(item.get("status")).title()
        if not reference_id or status not in VALID_REFERENCE_STATUSES:
            continue
        item["reference_id"] = reference_id
        item["status"] = status
        key = reference_id.casefold()
        if key not in selected or rank[status] > rank[selected[key]["status"]]:
            selected[key] = item
            continue
        if rank[status] == rank[selected[key]["status"]]:
            # Preserve the configured/LLM classification while enriching it
            # with deterministic table evidence. Previously the first item
            # won outright, so linked DIDs and RAS control text were lost.
            existing = selected[key]
            for field, value in item.items():
                if field in {"reference_id", "status"}:
                    continue
                current = existing.get(field)
                if not current or (
                    isinstance(value, str)
                    and isinstance(current, str)
                    and len(normalize_text(value)) > len(normalize_text(current))
                ):
                    existing[field] = value
    return list(selected.values())


def _normalize_ras_linked_did_references(
    did_analysis: Mapping[str, Any],
    ras_analysis: Mapping[str, Any],
    baseline_did_references: Any,
) -> Dict[str, Any]:
    """Mark and normalize new DIDs introduced by validated RAS records.

    These DIDs are supported by the RAS ``Design Input Captured In`` column
    and therefore remain applicable even when their standalone RTM row does
    not list the target EDO. Both existing EDO-list references and new
    RAS-linked references retain the exact clause suffix from their source.
    """
    result = dict(did_analysis)
    linked_by_canonical: Dict[str, List[str]] = {}
    for ras_item in ras_analysis.get("references", []):
        for did in _as_list(ras_item.get("linked_did_references")):
            exact_id = normalize_text(did)
            key = canonical_did_id(exact_id).casefold()
            if key and exact_id:
                linked_by_canonical.setdefault(key, [])
                if exact_id.casefold() not in {
                    item.casefold() for item in linked_by_canonical[key]
                }:
                    linked_by_canonical[key].append(exact_id)
    if not linked_by_canonical:
        return result
    baseline_keys = {
        normalize_text(did).casefold()
        for did in extract_did_ids(baseline_did_references)
    }
    references: List[Dict[str, Any]] = []
    validated_linked_keys: set[str] = set()
    evidence_by_key: Dict[str, str] = {}
    for raw in result.get("references", []):
        item = dict(raw)
        canonical = canonical_did_id(item.get("reference_id"))
        key = canonical.casefold()
        if (
            normalize_text(item.get("status")) == "New"
            and key in linked_by_canonical
        ):
            validated_linked_keys.add(key)
            evidence = normalize_text(item.get("evidence_excerpt"))
            if evidence and key not in evidence_by_key:
                evidence_by_key[key] = evidence
            # Rebuild this canonical group from the exact RAS values below so
            # a base model response cannot replace 70829f/37521d-style IDs.
            continue
        references.append(item)
    for key, exact_ids in linked_by_canonical.items():
        if key not in validated_linked_keys:
            continue
        for exact_id in exact_ids:
            if exact_id.casefold() in baseline_keys:
                continue
            references.append({
                "reference_id": exact_id,
                "status": "New",
                "source": "RAS Design Input Captured In",
                "evidence_excerpt": evidence_by_key.get(key, ""),
            })
    result["references"] = _dedupe_reference_items(references)
    return result


def _filter_did_references_to_confirmed_edo_trace(
    did_analysis: Mapping[str, Any],
    verification_analysis: Mapping[str, Any],
    edo_tag: Any,
) -> Dict[str, Any]:
    """Remove Column-E DIDs not explicitly traced to the target EDO in RTM.

    CALL-5 already reconstructs the RTM and records one trace result for every
    qualified DID. Reusing those results avoids another retrieval or LLM call.
    If no trace results are available (for example, the RTM is unavailable),
    retain the DID analysis and report the upstream processing error rather
    than silently deleting all references.
    """
    result = dict(did_analysis)
    traces = [dict(item) for item in verification_analysis.get("did_traces", [])]
    if not traces:
        return result

    confirmations: Dict[str, bool] = {}
    for trace in traces:
        reference_id = normalize_text(trace.get("did_reference"))
        if not reference_id:
            continue
        key = reference_id.casefold()
        confirmations[key] = confirmations.get(key, False) or _as_bool(
            trace.get("edo_trace_confirmed")
        )

    kept: List[Dict[str, Any]] = []
    rejected: List[Dict[str, Any]] = []
    missing = list(result.get("missing_references", []))
    for raw in result.get("references", []):
        item = dict(raw)
        reference_id = normalize_text(item.get("reference_id"))
        key = reference_id.casefold()
        ras_supported = normalize_text(item.get("source")).casefold() == (
            "ras design input captured in"
        )
        if ras_supported or key not in confirmations or confirmations[key]:
            kept.append(item)
            continue
        rejected_item = dict(item)
        rejected_item["status"] = "Extra"
        rejected_item["reason"] = (
            f"RTM EDO List Trace does not include {normalize_text(edo_tag)}."
        )
        rejected.append(rejected_item)
        missing.append(
            f"DID {reference_id} was excluded because the RTM EDO List Trace "
            f"does not include {normalize_text(edo_tag)}."
        )

    result["references"] = _dedupe_reference_items(kept)
    result["extra_references"] = _dedupe_reference_items(
        list(result.get("extra_references", [])) + rejected
    )
    result["missing_references"] = _dedupe(missing)
    return result


def _dedupe_verification_evidence(items: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    status_rank = {"Fail": 4, "Pass": 3, "Not Applicable": 2, "Unverified": 1}
    selected: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for raw in items:
        item = dict(raw)
        key = (
            normalize_text(item.get("did_reference")).casefold(),
            normalize_text(item.get("verification_document_id")).casefold(),
        )
        if not all(key):
            continue
        if key not in selected or status_rank.get(item.get("status"), 0) > status_rank.get(selected[key].get("status"), 0):
            selected[key] = item
    return list(selected.values())


def _compact_assessment(assessment: Mapping[str, Any]) -> Dict[str, Any]:
    """Remove collection internals while preserving evidence/audit conclusions."""
    return {
        "EDO_tag": assessment.get("EDO_tag"),
        "Description": assessment.get("Description"),
        "Rationale": assessment.get("Rationale"),
        "ras_analysis": {
            key: assessment.get("ras_analysis", {}).get(key, [])
            for key in ("references", "missing_references", "duplicate_references")
        },
        "did_analysis": {
            key: assessment.get("did_analysis", {}).get(key, [])
            for key in ("references", "extra_references", "missing_references", "duplicate_references")
        },
        "verification_analysis": {
            key: assessment.get("verification_analysis", {}).get(key, [])
            for key in ("did_traces", "verification_evidence", "missing_documents", "unverified_reasons")
        },
        "processing_errors": assessment.get("processing_errors", []),
    }


def _fallback_risk(assessment: Mapping[str, Any]) -> Dict[str, str]:
    verification = assessment.get("verification_analysis", {})
    statuses = [normalize_text(item.get("status")) for item in verification.get("verification_evidence", [])]
    ras = assessment.get("ras_analysis", {})
    did = assessment.get("did_analysis", {})
    errors = assessment.get("processing_errors", [])
    if "Fail" in statuses:
        return {"classification": "High", "reason": "Applicable verification evidence includes a failure."}
    gaps = (
        list(ras.get("missing_references", []))
        + list(did.get("missing_references", []))
        + list(verification.get("missing_documents", []))
        + list(verification.get("unverified_reasons", []))
        + list(errors)
    )
    new_refs = [
        item for item in list(ras.get("references", [])) + list(did.get("references", []))
        if item.get("status") == "New"
    ]
    if gaps or "Unverified" in statuses or new_refs or did.get("extra_references"):
        return {"classification": "Medium", "reason": "Traceability is incomplete, changed, or contains unverified evidence."}
    if statuses and all(status in {"Pass", "Not Applicable"} for status in statuses):
        return {"classification": "Low", "reason": "Available references and applicable verification evidence are complete."}
    return {"classification": "Medium", "reason": "No complete verification chain was available."}


def _fallback_recommendation(assessment: Mapping[str, Any]) -> Dict[str, str]:
    verification = assessment.get("verification_analysis", {})
    statuses = [normalize_text(item.get("status")) for item in verification.get("verification_evidence", [])]
    missing = (
        list(assessment.get("ras_analysis", {}).get("missing_references", []))
        + list(assessment.get("did_analysis", {}).get("missing_references", []))
        + list(verification.get("missing_documents", []))
        + list(verification.get("unverified_reasons", []))
    )
    if "Fail" in statuses:
        recommendation = "Investigate the verification failure, implement appropriate remediation, and perform reassessment before closure."
    elif missing or "Unverified" in statuses:
        recommendation = "Obtain and review the required verification evidence before closure."
    else:
        recommendation = "No additional action is required based on the available evidence."
    observations: List[str] = []
    if missing:
        observations.append("Missing/unverified: " + "; ".join(_dedupe(str(item) for item in missing)))
    new_refs = [
        item.get("reference_id")
        for item in list(assessment.get("ras_analysis", {}).get("references", []))
        + list(assessment.get("did_analysis", {}).get("references", []))
        if item.get("status") == "New"
    ]
    if new_refs:
        observations.append("New references: " + ", ".join(_dedupe(new_refs)))
    if statuses:
        observations.append("Verification statuses: " + ", ".join(_dedupe(statuses)))
    return {"Recommendation": recommendation, "Remarks": "\n".join(observations) or "Traceability review completed."}


def _traceability_observations(assessment: Mapping[str, Any]) -> List[str]:
    ras = assessment.get("ras_analysis", {})
    did = assessment.get("did_analysis", {})
    verification = assessment.get("verification_analysis", {})
    observations: List[str] = []

    new_ras = [item.get("reference_id") for item in ras.get("references", []) if item.get("status") == "New"]
    new_did = [item.get("reference_id") for item in did.get("references", []) if item.get("status") == "New"]
    extra_did = [item.get("reference_id") for item in did.get("extra_references", [])]
    if new_ras:
        observations.append("New RAS references: " + ", ".join(_dedupe(new_ras)))
    if new_did:
        observations.append("New DID references: " + ", ".join(_dedupe(new_did)))
    if extra_did:
        observations.append("Extra DID references retained for review: " + ", ".join(_dedupe(extra_did)))

    missing = (
        list(ras.get("missing_references", []))
        + list(did.get("missing_references", []))
        + [f"Missing document {item}" for item in verification.get("missing_documents", [])]
        + list(verification.get("unverified_reasons", []))
        + list(assessment.get("processing_errors", []))
    )
    if missing:
        observations.append("Missing/unverified: " + "; ".join(_dedupe(str(item) for item in missing)))

    status_pairs = [
        f"{item.get('verification_document_id')}: {item.get('status')}"
        for item in verification.get("verification_evidence", [])
        if item.get("verification_document_id")
    ]
    if status_pairs:
        observations.append("Verification evidence: " + ", ".join(_dedupe(status_pairs)))
    return observations


def _failed_record(edo: Mapping[str, Any], error: Exception) -> Dict[str, Any]:
    return {
        "EDO_tag": normalize_text(edo.get("EDO_tag")),
        "Description": normalize_text(edo.get("EDO_Description")),
        "Location": "", "Rationale": "", "Manufacturing_Impact": "", "Component_Specification": "",
        "ras_analysis": {"references": [], "missing_references": ["Processing incomplete"]},
        "did_analysis": {"references": [], "extra_references": [], "missing_references": ["Processing incomplete"]},
        "verification_analysis": {"verification_evidence": [], "unverified_reasons": [str(error)]},
        "risk": {"classification": "Medium", "reason": "Processing was incomplete."},
        "recommendation": {
            "Recommendation": "Review the processing error and rerun the assessment before closure.",
            "Remarks": f"Unverified: {error}",
        },
        "processing_errors": [str(error)],
    }


HEADER_ALIASES: Dict[str, Tuple[str, ...]] = {
    "edo_tag": ("edo", "edo_#", "edo_number", "edo_tag"),
    "description": ("edo_description", "description"),
    "location": ("edo_location", "location_material_drawing_diagram_specification_number"),
    "rationale": ("rationale_for_identifying_the_item_as_an_edo", "rationale"),
    "did": ("did_reference_id", "did_reference", "did_ref"),
    "ras": ("ras_reference_id", "ras_reference", "ras_ref"),
    "verification": ("verification_references", "verification_reference", "verification_references_from_rtm"),
    "manufacturing": ("information_about_whether_or_not_the_edo_is_impacted_by_the_manufacturing_process", "manufacturing_process", "manufacturing_impact"),
    "component": ("component_specification_and_controlled_by_the_supplier_cqr_if_applicable", "component_specification", "supplier_cqr"),
    "risk": ("risk_classification",),
    "recommendation": ("recommendation_remarks", "recommendation_and_remarks"),
}


def _header_key(value: Any) -> str:
    text = re.sub(r"(?<!\d)\d{8}(?!\d)", " ", normalize_text(value))
    text = text.replace("&", " and ").replace("#", " number ")
    return _normalized_key(text)


def _find_output_sheet(workbook: openpyxl.Workbook, configured_name: str = "") -> openpyxl.worksheet.worksheet.Worksheet:
    if configured_name and configured_name in workbook.sheetnames:
        return workbook[configured_name]
    for sheet in workbook.worksheets:
        headers = " | ".join(_header_key(sheet.cell(2, col).value) for col in range(1, sheet.max_column + 1))
        if "edo" in headers and "recommendation" in headers:
            return sheet
    raise ValueError("No SOP output sheet with EDO headers in Row 2 was found.")


def _map_output_columns(sheet: openpyxl.worksheet.worksheet.Worksheet) -> Dict[str, int]:
    columns: Dict[str, int] = {}
    for column in range(1, sheet.max_column + 1):
        header = _header_key(sheet.cell(2, column).value)
        if not header:
            continue
        for field, aliases in HEADER_ALIASES.items():
            if field in columns:
                continue
            if any(header == alias or alias in header for alias in aliases):
                columns[field] = column
                break
    required = {"edo_tag", "description", "location", "rationale", "did", "ras", "verification", "risk", "recommendation"}
    missing = sorted(required - set(columns))
    if missing:
        raise ValueError(f"The SOP input template is missing required Row-2 columns: {', '.join(missing)}")
    return columns


def _capture_row_styles(sheet: Any, row: int) -> Dict[int, Dict[str, Any]]:
    styles: Dict[int, Dict[str, Any]] = {}
    for column in range(1, sheet.max_column + 1):
        cell = sheet.cell(row, column)
        styles[column] = {
            "font": copy.copy(cell.font),
            "fill": copy.copy(cell.fill),
            "border": copy.copy(cell.border),
            "alignment": copy.copy(cell.alignment),
            "number_format": cell.number_format,
            "protection": copy.copy(cell.protection),
        }
    return styles


def _apply_body_style(cell: Any, style: Mapping[str, Any], from_header: bool) -> None:
    cell.border = copy.copy(style["border"])
    cell.number_format = style["number_format"]
    cell.protection = copy.copy(style["protection"])
    cell.alignment = copy.copy(style["alignment"])
    cell.alignment = copy.copy(cell.alignment)
    cell.alignment = Alignment(
        horizontal=cell.alignment.horizontal or "left",
        vertical="top",
        wrap_text=True,
        text_rotation=cell.alignment.text_rotation,
        shrink_to_fit=cell.alignment.shrink_to_fit,
        indent=cell.alignment.indent,
    )
    if from_header:
        cell.fill = PatternFill(fill_type=None)
        base = style["font"]
        cell.font = Font(
            name=base.name or "Arial",
            size=min(float(base.sz or 10), 10),
            bold=False,
            italic=False,
            color="FF000000",
        )
    else:
        cell.fill = copy.copy(style["fill"])
        cell.font = copy.copy(style["font"])


def _rich_references(items: Sequence[Mapping[str, Any]], base_font: Font) -> Any:
    display = [
        item for item in items
        if item.get("status") in {"Existing", "New"}
        and normalize_text(item.get("reference_id"))
    ]
    if not display:
        return ""
    # Keep the application's discovery order within each status category, but
    # place all red/new IDs after the black/existing IDs for easy review.
    display = (
        [item for item in display if item.get("status") == "Existing"]
        + [item for item in display if item.get("status") == "New"]
    )
    existing_ids = [
        normalize_text(item.get("reference_id"))
        for item in display if item.get("status") == "Existing"
    ]
    new_ids = [
        normalize_text(item.get("reference_id"))
        for item in display if item.get("status") == "New"
    ]
    blocks: List[TextBlock] = []
    black_text = "\n".join(existing_ids)
    if new_ids:
        if black_text:
            black_text += "\n\n"
        black_text += "Need to include the following DIDs"
    if black_text:
        blocks.append(TextBlock(InlineFont(
            rFont=base_font.name or "Arial",
            sz=base_font.sz or 10,
            b=bool(base_font.bold),
            i=bool(base_font.italic),
            color="FF000000",
        ), black_text))
    if new_ids:
        # The separator is embedded in the red run so the workbook maintains
        # only two rich-text runs and remains portable across Excel versions.
        blocks.append(TextBlock(InlineFont(
            rFont=base_font.name or "Arial",
            sz=base_font.sz or 10,
            b=bool(base_font.bold),
            i=bool(base_font.italic),
            color="FFFF0000",
        ), "\n" + "\n".join(new_ids)))
    return CellRichText(blocks)


def _display_description(value: Any) -> str:
    """Use the leading component label for multi-component descriptions."""
    text = normalize_text(value)
    first_line = next((line.strip() for line in text.splitlines() if line.strip()), text)
    match = re.match(r"^([^:\n]{2,80}):\s+", first_line)
    if not match:
        return text
    remainder = text[match.end():]
    has_another_component = bool(re.search(
        r"(?:^|[.;]\s+|\s{2,}|\b)([A-Z][A-Za-z0-9 /&-]{1,50}):\s+",
        remainder,
    ))
    return match.group(1).strip() if "\n" in text or has_another_component else text


def _pointwise_location(value: Any) -> str:
    text = normalize_text(value).replace("\r\n", "\n").replace("\r", "\n")
    if not text:
        return ""
    if re.search(r"(?m)^\s*1[.)]\s+", text):
        return text
    # The Excel ingestion normalizer can flatten embedded cell line breaks.
    # Restore boundaries using document/part-number anchors and repeated
    # labelled items; do not depend on product-specific identifiers.
    text = re.sub(
        r"(?<=[A-Za-z)])\s+(?=\d{6,8}(?:-[A-Za-z0-9xX]+)?\b)",
        "\n",
        text,
    )
    text = re.sub(
        r"(?<=\))\s+(?=[A-Z][^()\n]{2,80}\(\d{6,8}\))",
        "\n",
        text,
    )
    parts: List[str] = []
    for line in re.split(r"\n+", text):
        for part in re.split(r";\s*(?!\(?\s*Notes?\b)", line, flags=re.IGNORECASE):
            cleaned = normalize_text(part)
            if cleaned:
                parts.append(cleaned)
    if len(parts) <= 1:
        return text
    return "\n".join(f"{index}. {part}" for index, part in enumerate(parts, 1))


def _rationale_reference_segments(value: Any) -> List[Tuple[str, str]]:
    text = normalize_text(value)
    pattern = re.compile(
        r"(?:^|[;\n]\s*)(?:RCM\s+)?"
        r"([A-Za-z][A-Za-z0-9]{1,15}-(?:\d+[A-Za-z]?|x|\*))\s*:?[ \t]*",
        flags=re.IGNORECASE,
    )
    matches = list(pattern.finditer(text))
    segments: List[Tuple[str, str]] = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        description = text[match.end():end].strip(" ;\n")
        segments.append((match.group(1), description))
    return segments


def _reference_natural_key(value: Any) -> Tuple[str, int, str]:
    text = normalize_text(value)
    match = re.match(r"(?i)^([A-Z][A-Z0-9]*)-(\d+)([A-Z]?)$", text)
    return (
        match.group(1).casefold(),
        int(match.group(2)),
        match.group(3).casefold(),
    ) if match else (text.casefold(), 0, "")


def _rich_ras_references(
    items: Sequence[Mapping[str, Any]],
    rationale: Any,
    base_font: Font,
) -> Any:
    """Render RAS IDs together with the source-supported control rationale."""
    display = [
        dict(item) for item in items
        if item.get("status") in {"Existing", "New"}
        and normalize_text(item.get("reference_id"))
    ]
    rationale_segments = _rationale_reference_segments(rationale)
    if not display or not rationale_segments:
        return _rich_references(display, base_font)

    normal_color = "FF000000"
    output_segments: List[Tuple[str, str]] = []

    def add(text: str, color: str = normal_color) -> None:
        if text:
            if output_segments and output_segments[-1][0] == color:
                output_segments[-1] = (color, output_segments[-1][1] + text)
            else:
                output_segments.append((color, text))

    remaining = {normalize_text(item["reference_id"]).casefold(): item for item in display}
    output_count = 0
    for segment_id, description in rationale_segments:
        is_wildcard = segment_id.casefold().endswith(("-x", "-*"))
        prefix = segment_id.rsplit("-", 1)[0].casefold()
        if is_wildcard:
            matched = sorted(
                [item for item in display if normalize_text(item["reference_id"]).split("-", 1)[0].casefold() == prefix],
                key=lambda item: _reference_natural_key(item["reference_id"]),
            )
        else:
            matched = [
                item for item in display
                if normalize_text(item["reference_id"]).casefold() == segment_id.casefold()
            ]
        if not matched:
            continue
        if output_count:
            add("\n\n")
        if is_wildcard:
            # One RAS reference per line; keep related IDs together under the
            # same rationale/category and separate the next category below.
            for index, item in enumerate(matched):
                if index:
                    add("\n")
                color = "FFFF0000" if item.get("status") == "New" else normal_color
                add(normalize_text(item["reference_id"]), color)
            if description:
                add("\n(" + description + ")")
        else:
            item = matched[0]
            color = "FFFF0000" if item.get("status") == "New" else normal_color
            add(normalize_text(item["reference_id"]), color)
            if description:
                add(" - " + description)
        for item in matched:
            remaining.pop(normalize_text(item["reference_id"]).casefold(), None)
        output_count += 1

    grouped_remaining: Dict[str, List[Dict[str, Any]]] = {}
    for item in remaining.values():
        prefix = normalize_text(item["reference_id"]).split("-", 1)[0].casefold()
        grouped_remaining.setdefault(prefix, []).append(item)
    for group in grouped_remaining.values():
        if output_count:
            add("\n\n")
        for index, item in enumerate(sorted(
            group, key=lambda entry: _reference_natural_key(entry["reference_id"])
        )):
            if index:
                add("\n")
            color = "FFFF0000" if item.get("status") == "New" else normal_color
            add(normalize_text(item["reference_id"]), color)
            control = normalize_text(item.get("risk_control_measure"))
            if control:
                add(" - " + control)
        output_count += 1
    blocks = [TextBlock(InlineFont(
        rFont=base_font.name or "Arial",
        sz=base_font.sz or 10,
        b=bool(base_font.bold),
        i=bool(base_font.italic),
        color=color,
    ), text) for color, text in output_segments]
    return CellRichText(blocks) if blocks else ""


def _verification_cell(record: Mapping[str, Any]) -> str:
    evidence = record.get("verification_analysis", {}).get("verification_evidence", [])
    lines: List[str] = []
    baseline = _verification_baseline_display(record.get("Verification_Ref"))
    if baseline:
        # This is the existing EDO List Column-H value and must remain first.
        lines.append(baseline)
    for item in evidence:
        did = normalize_text(item.get("did_reference"))
        document_id = normalize_text(item.get("verification_document_id"))
        document_name = normalize_text(
            _first_value(
                item,
                "source_document",
                "verification_document_name",
                "document_name",
                "originalfilename",
            )
        )
        status = normalize_text(item.get("status")) or "Unverified"
        line = f"DID {did} → {document_id}: {status}" if did else f"{document_id}: {status}"
        if document_name:
            line += f"\nDocument: {document_name}"
        location = normalize_text(item.get("location"))
        excerpt = normalize_text(item.get("evidence_excerpt"))
        if location:
            line += f" ({location})"
        if excerpt:
            line += f"\nEvidence: {excerpt}"
        lines.append(line)
    if not lines:
        reasons = record.get("verification_analysis", {}).get("unverified_reasons", [])
        lines.extend(f"Unverified: {normalize_text(reason)}" for reason in reasons)
    return "\n\n".join(_dedupe(lines))


def _verification_baseline_display(value: Any) -> str:
    """Remove an EDO-list navigation instruction from the displayed reference.

    The source wording tells an analyst where to continue the trace. Column G
    already expands that trace below the baseline, so retaining the instruction
    produces redundant output such as ``for trace from DID reqs in column D``.
    """
    text = normalize_text(value)
    return re.sub(
        r"\s+for\s+trace\s+from\s+DID\s+(?:requirements?|reqs?)\s+"
        r"in\s+column\s+[A-Z0-9]+\s*\.?\s*$",
        "",
        text,
        flags=re.IGNORECASE,
    ).strip()


def _has_explicit_edo_rationale(value: Any) -> bool:
    """Distinguish a true EDO rationale from a list of RAS/RCM controls."""
    text = normalize_text(value)
    if text.casefold() in {"", "n/a", "na", "none", "not applicable"}:
        return False
    # Values beginning with an RCM/RAS identifier describe controls and source
    # references, not why the design output itself is essential.
    if re.match(r"^(?:RCM\s+)?[A-Z][A-Z0-9]{1,15}-(?:\d+|x)\b", text, re.IGNORECASE):
        return False
    return True


def _source_description_rationale(value: Any) -> str:
    """Create an evidence-only rationale fallback from the source description.

    This fallback is used only when CALL-3 did not return its configured
    ``edo_rationale`` and the EDO List rationale cell contains RCM/RAS citation
    text instead of a narrative. It does not add product-specific facts.
    """
    text = normalize_text(value)
    if not text:
        return ""
    matches = list(re.finditer(r"(?:^|\n+)\s*([^:\n]{2,80}):\s*", text))
    sentences: List[str] = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        label = normalize_text(match.group(1)).casefold()
        detail = normalize_text(text[match.end():end]).strip(" .;")
        if not detail:
            continue
        if detail.casefold().startswith(label):
            sentence = detail[0].upper() + detail[1:]
        else:
            sentence = f"The {label} design includes {detail[0].lower() + detail[1:]}"
        sentences.append(sentence.rstrip(".") + ".")
    if not sentences:
        sentences.append(text.rstrip(".") + ".")
    sentences.append(
        "These design controls mitigate the associated safety and performance "
        "risks and support safe, reliable device operation."
    )
    return " ".join(sentences)


def _select_edo_rationale(
    detail: Mapping[str, Any], ras_analysis: Mapping[str, Any]
) -> str:
    generated = normalize_text(ras_analysis.get("edo_rationale"))
    if generated:
        return generated
    existing = normalize_text(detail.get("Rationale"))
    if _has_explicit_edo_rationale(existing):
        return existing
    fallback = _source_description_rationale(detail.get("Description"))
    return fallback or existing


def _manufacturing_component_cells(record: Mapping[str, Any]) -> Tuple[str, str]:
    """Route CALL-2/source content into template Columns H and I.

    The source EDO List has one manufacturing/final-assembly field, while the
    SOP output has separate Manufacturing Impact and Component Specification
    columns. Supplier/component-specification statements belong in Column I;
    generic design-verification statements are not manufacturing impacts.
    """
    manufacturing = normalize_text(record.get("Manufacturing_Impact"))
    component = normalize_text(record.get("Component_Specification"))
    location = normalize_text(record.get("Location"))
    description = _display_description(record.get("Description"))
    if ":" in description:
        description = description.split(":", 1)[0].strip()

    def is_component_statement(value: str) -> bool:
        lowered = value.casefold()
        return any(token in lowered for token in (
            "component specification", "controlled by the supplier", "supplier (cqr)",
            "supplier-controlled", "material component qualification",
        ))

    component_statement = ""
    if is_component_statement(manufacturing):
        component_statement = manufacturing
        manufacturing = ""
    elif is_component_statement(component):
        component_statement = component

    generic_verification = manufacturing.casefold().rstrip(" .") in {
        "the edo is verified with design verification",
        "edo attribute is verified with design verification",
        "the edo attribute is verified with design verification",
    }
    if generic_verification or manufacturing.casefold() in {
        "", "n/a", "na", "none", "not applicable",
    }:
        manufacturing_output = "None"
    else:
        manufacturing_output = manufacturing

    if component_statement:
        component_output = component_statement
        if not component_output.casefold().startswith("document reference:"):
            document_ids = extract_document_ids(location)
            if document_ids:
                label = f", {description}" if description else ""
                component_output = (
                    f"Document Reference: {document_ids[0]}{label}\n\n"
                    f"{component_statement}"
                )
    elif component and component.casefold() not in {
        "n/a", "na", "none", "not applicable",
    }:
        component_output = component
    else:
        component_output = "None"
    return manufacturing_output, component_output


def _recommendation_cell(record: Mapping[str, Any]) -> str:
    """Build the delivery-template Gap/Verification Status text from facts."""
    ras_items = list(record.get("ras_analysis", {}).get("references", []))
    did_items = list(record.get("did_analysis", {}).get("references", []))
    evidence = list(
        record.get("verification_analysis", {}).get("verification_evidence", [])
    )
    gaps: List[str] = []
    if any(normalize_text(item.get("status")) == "New" for item in ras_items + did_items):
        gaps.append(
            "Need to include the DIDs and the RAS reference in the existing EDO list."
        )

    baseline_verification_ids = set(extract_document_ids(record.get("Verification_Ref")))
    evidence_ids = {
        normalize_text(item.get("verification_document_id"))
        for item in evidence
        if normalize_text(item.get("verification_document_id"))
    }
    if evidence_ids.difference(baseline_verification_ids):
        gaps.append("Need to include the verification reference into the existing EDO list.")

    existing_rationale = normalize_text(
        record.get("Existing_EDO_Rationale", record.get("Rationale"))
    )
    if not _has_explicit_edo_rationale(existing_rationale):
        gaps.append("Need to include the rationale for identifying the item as an EDO.")

    gap_lines = ["Gap:"]
    if gaps:
        gap_lines.extend(f"- {gap}" for gap in gaps)
    else:
        gap_lines.append("- No gap was identified based on the available traceability evidence.")

    tag = normalize_text(record.get("EDO_tag"))
    statuses = [normalize_text(item.get("status")) for item in evidence]
    _, component_value = _manufacturing_component_cells(record)
    reference_columns = "Column G & I" if component_value != "None" else "Column G"
    if "Fail" in statuses:
        verification_text = (
            f"Design verification for this EDO ({tag}) includes an applicable failure. "
            f"The corresponding reports are traced in the Verification Reference "
            f"({reference_columns})."
        )
    elif "Pass" in statuses:
        verification_text = (
            f"Design verification has been conducted for this EDO ({tag}), and the "
            f"corresponding reports are traced in the Verification Reference "
            f"({reference_columns})."
        )
    elif statuses and all(status == "Not Applicable" for status in statuses):
        verification_text = (
            f"The available verification evidence for this EDO ({tag}) is explicitly "
            "not applicable to the assessed product/configuration."
        )
    else:
        verification_text = (
            f"Design verification could not be fully confirmed for this EDO ({tag}) "
            "from the available grounded evidence."
        )
    return "\n".join(gap_lines) + "\n\nVerification Status:\n" + verification_text


def _risk_fill(classification: str) -> PatternFill:
    colors = {"Low": "FF92D050", "Medium": "FFFFFF00", "High": "FFFF0000"}
    return PatternFill(fill_type="solid", fgColor=colors.get(classification, "FFFFFFFF"))


def _estimate_row_height(values: Sequence[Any]) -> float:
    line_count = 1
    for value in values:
        text = normalize_text(value)
        line_count = max(line_count, sum(max(1, (len(line) + 54) // 55) for line in text.splitlines() or [""]))
    return min(420.0, max(30.0, 14.0 * line_count + 8.0))


def generate_sop_excel(records: Sequence[Mapping[str, Any]], pipeline_config: Mapping[str, Any]) -> str:
    input_path = normalize_text(pipeline_config.get("input_file_path"))
    output_path = normalize_text(pipeline_config.get("output_file_path"))
    if not input_path:
        raise ValueError("pipeline_config['input_file_path'] is required for SOP generation.")
    if not output_path:
        raise ValueError("pipeline_config['output_file_path'] is required for SOP generation.")
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"SOP two-row input template was not found: {input_path}")

    workbook = openpyxl.load_workbook(input_path, rich_text=True)
    sop_config = pipeline_config.get("sop", {})
    sheet = _find_output_sheet(workbook, normalize_text(sop_config.get("worksheet_name", "EDO_GA checklist")))
    columns = _map_output_columns(sheet)

    has_body_style = sheet.max_row >= 3
    style_row = 3 if has_body_style else 2
    row_styles = _capture_row_styles(sheet, style_row)
    row_height = sheet.row_dimensions[style_row].height

    for merged_range in list(sheet.merged_cells.ranges):
        if merged_range.max_row >= 3:
            sheet.unmerge_cells(str(merged_range))
    if sheet.max_row >= 3:
        sheet.delete_rows(3, sheet.max_row - 2)

    for offset, record in enumerate(records):
        row = 3 + offset
        for column in range(1, sheet.max_column + 1):
            _apply_body_style(sheet.cell(row, column), row_styles[column], from_header=not has_body_style)

        manufacturing_value, component_value = _manufacturing_component_cells(record)
        values = {
            "edo_tag": normalize_text(record.get("EDO_tag")),
            "description": _display_description(record.get("Description")),
            # Preserve the exact source-row Location cell. Re-numbering or
            # splitting this text changes drawing/specification references.
            "location": normalize_text(record.get("Location")),
            "rationale": normalize_text(record.get("Rationale")),
            "verification": _verification_cell(record),
            "manufacturing": manufacturing_value,
            "component": component_value,
            "risk": normalize_text(record.get("risk", {}).get("classification")) or (
                "Medium" if ENABLE_CALLS_5_TO_7 else ""
            ),
            "recommendation": _recommendation_cell(record),
        }
        for field, value in values.items():
            if field in columns:
                sheet.cell(row, columns[field]).value = value
        did_cell = sheet.cell(row, columns["did"])
        did_cell.value = _rich_references(record.get("did_analysis", {}).get("references", []), did_cell.font)
        ras_cell = sheet.cell(row, columns["ras"])
        ras_cell.value = _rich_ras_references(
            record.get("ras_analysis", {}).get("references", []),
            record.get("RAS_Display_Rationale") or record.get("Rationale"),
            ras_cell.font,
        )
        risk_cell = sheet.cell(row, columns["risk"])
        risk_cell.fill = _risk_fill(values["risk"])
        risk_cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        sheet.row_dimensions[row].height = max(row_height or 0, _estimate_row_height(list(values.values())))

    if sheet.auto_filter.ref:
        last_column = get_column_letter(sheet.max_column)
        sheet.auto_filter.ref = f"A2:{last_column}{max(2, len(records) + 2)}"
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    LOGGER.info("Generated SOP workbook with %s record(s): %s", len(records), output)
    return str(output)


def generate_sop_template(
    client: str,
    product_family: str,
    product: str,
    templatename: str,
    pipeline_config: MutableMapping[str, Any],
    db: Any,
) -> str:
    """Generate the SOP output workbook using the existing portal pipeline contract."""
    return SOPTemplateGenerator(
        client,
        product_family,
        product,
        templatename,
        pipeline_config,
        db,
    ).run()


__all__ = [
    "SOPDocumentResolver",
    "SOPPromptRepository",
    "SOPPromptRunner",
    "SOPTemplateGenerator",
    "extract_did_ids",
    "extract_document_ids",
    "extract_applicable_edos_from_documents",
    "extract_edo_source_rows",
    "extract_reference_document_ids_from_headers",
    "generate_sop_excel",
    "generate_sop_template",
    "parse_json_response",
]
