"""
extract.py
----------
Legal contract extraction pipeline for Word documents.

Usage:
    python extract.py contract.docx
    python extract.py contract.docx --output results.xlsx
    python extract.py contract.docx --mock
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path
from typing import Any, Dict

from excel_writer import write_excel
from llm import extract_contract_data, validate_and_fill
from preprocess import prepare_contract, truncate_for_llm


MOCK_RESPONSE: Dict[str, Any] = {
    "contract_type": "Software Services Agreement",
    "attributes": {
        "effective_date": "1st January 2024",
        "service_provider_name": "TechCorp Solutions Pvt. Ltd.",
        "service_provider_address": "123 Tech Park, Pune 411001",
        "client_name": "Acme Enterprises Ltd.",
        "client_address": "456 Business Hub, Mumbai 400001",
        "initial_term_start": "1st January 2024",
        "initial_term_end": "31st December 2025",
        "renewal_term": "Automatic one-year renewals unless non-renewal notice is given 90 days before expiry",
        "monthly_fee": "INR 2,50,000",
        "invoice_due_period": "30 days from receipt of invoice",
        "late_payment_interest": "18% per annum",
        "tax_treatment": "Fees are exclusive of applicable taxes including GST",
        "confidentiality_survival_period": "5 years after termination",
        "liability_cap": "Total fees paid in the three months preceding the claim",
        "termination_for_cause_notice": "30 days",
        "payment_default_cure_period": "15 days after written notice",
        "governing_law": "Laws of India",
        "negotiation_period": "30 days",
        "arbitration_seat": "Pune, India",
    },
    "clauses": [
        {
            "clause_number": "1",
            "heading": "Parties",
            "category": "Parties",
            "summary": "Identifies the service provider and client and records the agreement effective date.",
            "key_obligations": [],
            "risk_flags": [],
        },
        {
            "clause_number": "2",
            "heading": "Term",
            "category": "Term",
            "summary": "Sets the initial term and automatic renewal mechanics.",
            "key_obligations": ["Provide 90 days' notice to avoid automatic renewal."],
            "risk_flags": ["Automatic renewal may continue unless monitored before the 90-day notice deadline."],
        },
        {
            "clause_number": "3",
            "heading": "Payment Terms",
            "category": "Payment",
            "summary": "Requires the client to pay a monthly fee within 30 days and imposes default interest.",
            "key_obligations": [
                "Client must pay INR 2,50,000 per month.",
                "Client must pay invoices within 30 days of receipt.",
            ],
            "risk_flags": ["Late payment interest of 18% per annum can materially increase exposure."],
        },
    ],
}


def _safe_print(message: str) -> None:
    # Some Windows terminals choke on a few banner characters, so fall back to ASCII if needed.
    try:
        print(message)
    except UnicodeEncodeError:
        fallback = message.encode("ascii", errors="replace").decode("ascii")
        print(fallback)


def print_banner() -> None:
    # Small CLI header so manual runs are easier to scan.
    _safe_print("\n" + "=" * 58)
    _safe_print("  Legal Contract Extraction Pipeline")
    _safe_print("  AI-powered extraction for Word contracts")
    _safe_print("=" * 58)


def _summarize_prepared_contract(prepared_contract: Dict[str, Any]) -> None:
    # Show what preprocessing produced before we spend time on the LLM stage.
    text = prepared_contract["text"]
    clauses = prepared_contract["clauses"]
    _safe_print(f"  OK  {len(text.split())} words / {len(text)} chars extracted")
    _safe_print(f"  OK  {len(clauses)} clause block(s) identified before AI analysis")


def run(docx_path: str, output_path: str, use_mock: bool = False) -> Dict[str, Any]:
    # This is the main pipeline: preprocess the contract, run extraction, normalize it, then export.
    t0 = time.time()
    filename = Path(docx_path).name

    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"File not found: {docx_path}")

    print_banner()

    _safe_print("\n[1/3] Reading and structuring the contract...")
    prepared_contract = prepare_contract(docx_path)
    _summarize_prepared_contract(prepared_contract)

    llm_preview = truncate_for_llm(prepared_contract["text"], max_chars=1200)
    if llm_preview:
        _safe_print("  OK  Text normalization complete")

    if use_mock:
        _safe_print("\n[2/3] Using mock AI output...")
        data = MOCK_RESPONSE
    else:
        _safe_print("\n[2/3] Running AI extraction in stages...")
        _safe_print("  - contract type and attributes across text chunks")
        _safe_print("  - clause analysis in small batches for consistency")
        data = extract_contract_data(prepared_contract["text"], prepared_contract["clauses"])

    data = validate_and_fill(data, source_clauses=prepared_contract["clauses"])

    n_attrs = len(data.get("attributes", {}))
    n_clauses = len(data.get("clauses", []))
    n_risks = sum(1 for clause in data["clauses"] if clause.get("risk_flags"))
    _safe_print(f"  OK  Contract type : {data['contract_type']}")
    _safe_print(f"  OK  Attributes    : {n_attrs}")
    _safe_print(f"  OK  Clauses       : {n_clauses}")
    if n_risks:
        _safe_print(f"  !!  Risk flags   : {n_risks} clause(s) flagged")

    _safe_print(f"\n[3/3] Writing Excel -> {output_path}")
    write_excel(data, output_path, source_filename=filename)

    elapsed = time.time() - t0
    _safe_print(f"\n  OK  Done in {elapsed:.1f}s")
    _safe_print(f"  OK  Output: {output_path}")
    _safe_print("=" * 58 + "\n")
    return {"output_path": output_path, "data": data}


def main() -> None:
    # CLI wrapper around a single document run, with optional JSON output for debugging/integration.
    parser = argparse.ArgumentParser(
        description="Extract attributes and clauses from Word contracts into Excel."
    )
    parser.add_argument("docx", help="Path to the .doc or .docx contract file")
    parser.add_argument(
        "--output",
        "-o",
        default=None,
        help="Output .xlsx path (default: <stem>_extracted.xlsx)",
    )
    parser.add_argument(
        "--mock",
        action="store_true",
        help="Skip Ollama and use a built-in mock response for testing.",
    )
    parser.add_argument(
        "--json-output",
        default=None,
        help="Optional path to also save the normalized JSON output.",
    )
    args = parser.parse_args()

    output_path = args.output or (Path(args.docx).stem + "_extracted.xlsx")
    result = run(args.docx, output_path, use_mock=args.mock)

    if args.json_output:
        with open(args.json_output, "w", encoding="utf-8") as handle:
            json.dump(result["data"], handle, indent=2, ensure_ascii=False)
        _safe_print(f"  OK  JSON output: {args.json_output}")

    if not result["output_path"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
