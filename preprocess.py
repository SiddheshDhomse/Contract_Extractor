"""
preprocess.py
-------------
Extract clean, structured text from Word contracts and segment them into
reviewable clauses before sending them to the LLM.
"""

from __future__ import annotations

import atexit
import os
import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.oxml.ns import qn

HEADING_PATTERN = re.compile(
    r"^(?:#+\s*)?(?P<number>(?:\d+(?:\.\d+)*|[IVXLC]+|[A-Z]))[.)]?\s+(?P<title>.+)$"
)
NUMBER_ONLY_PATTERN = re.compile(r"^(?:#+\s*)?(?P<number>\d+(?:\.\d+)*)[.)]?$")


def _cell_text(cell) -> str:
    return " ".join(p.text.strip() for p in cell.paragraphs if p.text.strip())


def _table_to_text(table) -> str:
    # Turn each Word table row into plain text so table content is not lost before LLM processing.
    rows = []
    for row in table.rows:
        cells = [_cell_text(c) for c in row.cells]
        deduped = []
        for cell_value in cells:
            if not deduped or cell_value != deduped[-1]:
                deduped.append(cell_value)
        rows.append(" | ".join(value for value in deduped if value))
    return "\n".join(row for row in rows if row.strip())


def _convert_doc_to_docx(filepath: str) -> str:
    """
    Convert a legacy .doc file to a temporary .docx using Word automation.
    This keeps the rest of the pipeline on a single parser.
    """
    try:
        import pythoncom
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "Legacy .doc support requires pywin32 (pythoncom + win32com)."
        ) from exc

    pythoncom.CoInitialize()
    temp_dir = tempfile.mkdtemp(prefix="contract_extract_")
    converted_path = os.path.join(temp_dir, Path(filepath).stem + ".docx")

    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(os.path.abspath(filepath), ReadOnly=True)
        # 16 = wdFormatXMLDocument (.docx)
        doc.SaveAs(os.path.abspath(converted_path), FileFormat=16)
    except Exception as exc:  # pragma: no cover - depends on local Word install
        raise RuntimeError(
            "Could not convert .doc to .docx. Please make sure Microsoft Word is installed."
        ) from exc
    finally:
        if doc is not None:
            doc.Close(False)
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()

    atexit.register(lambda: _safe_remove(converted_path))
    atexit.register(lambda: _safe_rmdir(temp_dir))
    return converted_path


def _safe_remove(path: str) -> None:
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def _safe_rmdir(path: str) -> None:
    try:
        if os.path.isdir(path):
            os.rmdir(path)
    except OSError:
        pass


def resolve_word_path(filepath: str) -> str:
    # The rest of the code expects a `.docx`, so convert legacy `.doc` files up front.
    ext = Path(filepath).suffix.lower()
    if ext == ".docx":
        return filepath
    if ext == ".doc":
        return _convert_doc_to_docx(filepath)
    raise ValueError(f"Unsupported file type: {ext}. Expected .doc or .docx")


def _paragraph_style_name(child) -> str:
    style_el = child.find(".//" + qn("w:pStyle"))
    return style_el.get(qn("w:val"), "") if style_el is not None else ""


def _extract_lines(doc: Document) -> List[str]:
    # Read the document in order and keep both paragraphs and tables in the final text stream.
    lines: List[str] = []
    body = doc.element.body

    for child in body:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag

        if tag == "p":
            para_text = "".join(run.text for run in child.iter(qn("w:t"))).strip()
            if not para_text:
                continue

            style_name = _paragraph_style_name(child)
            heading_match = re.match(r"[Hh]eading(\d)", style_name)
            if heading_match:
                level = int(heading_match.group(1))
                prefix = "#" * level
                lines.append(f"{prefix} {para_text}")
            else:
                lines.append(para_text)

        elif tag == "tbl":
            from docx.table import Table as DocxTable

            table_text = _table_to_text(DocxTable(child, doc))
            if table_text:
                lines.append("[TABLE]")
                lines.extend(table_text.splitlines())
                lines.append("[/TABLE]")

    return lines


def _clean_text(text: str) -> str:
    # Clean up spacing noise without flattening the contract into one unreadable block.
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def extract_text(filepath: str) -> str:
    # Build one cleaned text version of the contract that later steps can split and chunk.
    resolved_path = resolve_word_path(filepath)
    doc = Document(resolved_path)
    return _clean_text("\n".join(_extract_lines(doc)))


def _looks_like_clause_heading(line: str) -> Optional[re.Match[str]]:
    stripped = line.strip()
    if not stripped or stripped in {"[TABLE]", "[/TABLE]"}:
        return None

    match = HEADING_PATTERN.match(stripped)
    if not match:
        return None

    title = match.group("title").strip()
    if len(title) < 2:
        return None

    return match


def split_into_clauses(text: str) -> List[Dict[str, str]]:
    """
    Turn cleaned contract text into deterministic clause blocks.
    """
    # Split the contract into clause-sized blocks first; this gives the LLM much cleaner inputs.
    clauses: List[Dict[str, str]] = []
    current: Optional[Dict[str, Any]] = None
    pending_number: Optional[str] = None
    lines = text.splitlines()

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            continue

        number_only_match = NUMBER_ONLY_PATTERN.match(line)
        if number_only_match:
            if current and current["text_parts"]:
                clauses.append(
                    {
                        "clause_number": current["clause_number"],
                        "heading": current["heading"],
                        "text": _clean_text("\n".join(current["text_parts"])),
                    }
                )
            pending_number = number_only_match.group("number").strip()
            current = {
                "clause_number": pending_number,
                "heading": f"Clause {pending_number}",
                "text_parts": [],
            }
            continue

        heading_match = _looks_like_clause_heading(line)
        if heading_match:
            if current and current["text_parts"]:
                clauses.append(
                    {
                        "clause_number": current["clause_number"],
                        "heading": current["heading"],
                        "text": _clean_text("\n".join(current["text_parts"])),
                    }
                )
            current = {
                "clause_number": heading_match.group("number").strip(),
                "heading": heading_match.group("title").strip(),
                "text_parts": [],
            }
            continue

        if pending_number is not None and current is not None and not current["text_parts"]:
            current["heading"] = (
                line[:80].rstrip(":.- ").strip() if line else f"Clause {pending_number}"
            ) or f"Clause {pending_number}"
            current["text_parts"].append(line)
            pending_number = None
            continue

        if current is None:
            current = {
                "clause_number": "0",
                "heading": "Preamble",
                "text_parts": [],
            }
        current["text_parts"].append(line)
        pending_number = None

    if current and current["text_parts"]:
        clauses.append(
            {
                "clause_number": current["clause_number"],
                "heading": current["heading"],
                "text": _clean_text("\n".join(current["text_parts"])),
            }
        )

    return [clause for clause in clauses if clause.get("text")]


def prepare_contract(filepath: str) -> Dict[str, Any]:
    # Preprocessing returns both the full cleaned text and the clause list because later stages need both.
    text = extract_text(filepath)
    clauses = split_into_clauses(text)
    return {"text": text, "clauses": clauses}


def chunk_text(text: str, max_chars: int = 7000) -> List[str]:
    """
    Chunk long contracts on paragraph boundaries for map-style extraction.
    """
    # Chunk on paragraph boundaries where possible so related content stays together.
    paragraphs = [part.strip() for part in text.split("\n\n") if part.strip()]
    if not paragraphs:
        return [text] if text else []

    chunks: List[str] = []
    current = ""

    for paragraph in paragraphs:
        candidate = paragraph if not current else f"{current}\n\n{paragraph}"
        if len(candidate) <= max_chars:
            current = candidate
            continue

        if current:
            chunks.append(current)

        if len(paragraph) <= max_chars:
            current = paragraph
            continue

        start = 0
        while start < len(paragraph):
            piece = paragraph[start:start + max_chars]
            chunks.append(piece)
            start += max_chars
        current = ""

    if current:
        chunks.append(current)

    return chunks


def truncate_for_llm(text: str, max_chars: int = 16000) -> str:
    # If text is too long for a prompt, keep the beginning and end since both often contain key facts.
    if len(text) <= max_chars:
        return text

    head = text[: max_chars // 2]
    tail = text[-(max_chars // 2) :]
    return f"{head}\n\n[... middle section truncated for length ...]\n\n{tail}"
