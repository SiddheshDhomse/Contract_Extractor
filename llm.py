"""
llm.py
------
AI extraction helpers for contract metadata and clause enrichment via Ollama.
"""

from __future__ import annotations

import json
import os
import re
from typing import Any, Dict, List

import requests

from preprocess import chunk_text, truncate_for_llm

OLLAMA_URL = os.getenv("OLLAMA_URL", "http://localhost:11434/api/generate")
MODEL = os.getenv("OLLAMA_MODEL", "llama3.1:8b").strip()

CATEGORY_LIST = (
    "Parties | Term | Payment | Security | Permitted Use | Termination | "
    "Confidentiality | Indemnity | Liability | Governing Law | Dispute Resolution | "
    "IP | Force Majeure | Notice | Compliance | Prohibited Acts | General | Other"
)

SYSTEM = (
    "You are an expert legal analyst. You read contracts of many types and return "
    "strict machine-readable JSON only. Never include markdown, fences, or commentary."
)

ATTRIBUTE_PROMPT = """
Analyze the contract text chunk below and return JSON with this exact shape:
{{
  "contract_type": "<best guess or Unknown>",
  "attributes": {{
    "<snake_case_attribute_name>": "<value>"
  }}
}}

Rules:
- Extract factual attributes only.
- Include parties, addresses, dates, money, durations, IDs, governing law,
  renewal terms, notice periods, deposit values, payment timing, tax terms,
  delivery milestones, jurisdiction, annexure facts, and any other named values.
- Always identify each party separately when possible.
- For each party, prefer keys like:
  - party_1_name
  - party_1_reference
  - party_1_address
  - party_1_age
  - party_1_description
  - party_2_name
  - party_2_reference
  - party_2_address
  - party_2_age
  - party_2_description
- `reference` means the defined label used in the contract, such as Client,
  Service Provider, Licensor, Licensee, House Owner, Tenant, Employer, Employee.
- Use concise snake_case keys.
- Omit commentary and omit attributes that are not actually present.

CONTRACT TEXT:
{contract_text}
"""

ATTRIBUTE_MERGE_PROMPT = """
You are given partial attribute extraction results from multiple chunks of the same contract.
Merge them into one final JSON object with this exact shape:
{{
  "contract_type": "<single best contract type>",
  "attributes": {{
    "<snake_case_attribute_name>": "<best merged value>"
  }}
}}

Rules:
- Deduplicate equivalent attributes.
- Prefer the most specific value when duplicates conflict.
- Keep all legitimate factual attributes you can infer from the candidates.
- Return JSON only.

CANDIDATE RESULTS:
{candidate_json}
"""

CLAUSE_PROMPT = """
Analyze the contract clauses below and return JSON with this exact shape:
{{
  "clauses": [
    {{
      "clause_number": "<string>",
      "heading": "<heading>",
      "category": "<one of: {category_list}>",
      "summary": "<short plain-English summary>",
      "key_obligations": ["<obligation 1>", "<obligation 2>"],
      "risk_flags": ["<risk 1>", "<risk 2>"]
    }}
  ]
}}

Rules:
- Return one output object for each input clause.
- Preserve the original clause_number and heading.
- Base the result only on the supplied clause text.
- Use an empty list when there are no obligations or risk flags.
- Keep summaries concise and accurate.

CLAUSES:
{clauses_json}
"""


def _post_to_ollama(prompt: str, num_predict: int = 4096) -> str:
    # Keep all Ollama request settings and error handling in one place instead of repeating them.
    payload = {
        "model": MODEL,
        "prompt": prompt,
        "system": SYSTEM,
        "stream": False,
        "options": {
            "temperature": 0.05,
            "num_predict": num_predict,
            "top_p": 0.9,
            "repeat_penalty": 1.1,
        },
    }

    try:
        resp = requests.post(OLLAMA_URL, json=payload, timeout=300)
        resp.raise_for_status()
    except requests.exceptions.ConnectionError as exc:
        raise ConnectionError(
            f"Cannot reach Ollama at {OLLAMA_URL}\n"
            "Start it with: ollama serve\n"
            f"Pull the model if needed: ollama pull {MODEL}"
        ) from exc
    except requests.exceptions.Timeout as exc:
        raise TimeoutError("Ollama did not respond within 300 seconds.") from exc

    return resp.json().get("response", "")


def parse_llm_response(raw: str) -> Dict[str, Any]:
    # Models do not always return perfect JSON, so strip wrappers and try a small repair before failing.
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.MULTILINE)
    raw = re.sub(r"\s*```\s*$", "", raw, flags=re.MULTILINE)
    raw = raw.strip()

    start = raw.find("{")
    end = raw.rfind("}") + 1
    if start == -1 or end == 0:
        raise ValueError(
            f"No JSON object in LLM response.\nRaw response (first 500 chars):\n{raw[:500]}"
        )

    json_str = raw[start:end]
    try:
        return json.loads(json_str)
    except json.JSONDecodeError as first_error:
        json_str_fixed = re.sub(r",\s*([}\]])", r"\1", json_str)
        try:
            return json.loads(json_str_fixed)
        except json.JSONDecodeError as second_error:
            raise ValueError(
                "Could not parse LLM response as JSON.\n"
                f"Initial error: {first_error}\n"
                f"Second error: {second_error}\n"
                f"Raw (first 800 chars):\n{json_str[:800]}"
            ) from second_error


def _call_json_prompt(prompt: str, num_predict: int = 4096) -> Dict[str, Any]:
    # Convenience wrapper for prompts where the expected output is a single JSON object.
    return parse_llm_response(_post_to_ollama(prompt, num_predict=num_predict))


def _strip_code_fences(raw: str) -> str:
    # Some models still wrap JSON in markdown fences, so remove them before parsing.
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.MULTILINE)
    raw = re.sub(r"\s*```\s*$", "", raw, flags=re.MULTILINE)
    return raw.strip()


def _extract_json_objects(raw: str) -> List[Dict[str, Any]]:
    # Clause responses sometimes come back as several JSON fragments; collect any valid objects we can find.
    objects: List[Dict[str, Any]] = []
    depth = 0
    start_index = -1
    in_string = False
    escape = False

    for index, char in enumerate(raw):
        if in_string:
            if escape:
                escape = False
            elif char == "\\":
                escape = True
            elif char == '"':
                in_string = False
            continue

        if char == '"':
            in_string = True
            continue

        if char == "{":
            if depth == 0:
                start_index = index
            depth += 1
        elif char == "}":
            if depth == 0:
                continue
            depth -= 1
            if depth == 0 and start_index != -1:
                fragment = raw[start_index:index + 1]
                try:
                    parsed = json.loads(fragment)
                except json.JSONDecodeError:
                    continue
                if isinstance(parsed, dict):
                    objects.append(parsed)
                start_index = -1

    return objects


def _parse_clause_batch_response(raw: str) -> Dict[str, Any]:
    # Clause batches are the noisiest responses, so parsing here is intentionally more forgiving.
    cleaned = _strip_code_fences(raw)

    try:
        parsed = parse_llm_response(cleaned)
        if isinstance(parsed, dict) and isinstance(parsed.get("clauses"), list):
            return parsed
    except ValueError:
        pass

    objects = _extract_json_objects(cleaned)
    if objects:
        if len(objects) == 1 and isinstance(objects[0].get("clauses"), list):
            return objects[0]
        return {"clauses": objects}

    raise ValueError(
        "Could not parse clause batch response as JSON.\n"
        f"Raw (first 800 chars):\n{cleaned[:800]}"
    )


def extract_attributes(contract_text: str) -> Dict[str, Any]:
    # Extract attributes from each text chunk and merge them into one contract-level result.
    chunks = chunk_text(contract_text, max_chars=7000)
    if not chunks:
        return {"contract_type": "Unknown", "attributes": {}}

    partial_results = []
    for chunk in chunks:
        prompt = ATTRIBUTE_PROMPT.format(contract_text=truncate_for_llm(chunk, 7000))
        partial_results.append(_call_json_prompt(prompt, num_predict=1800))

    if len(partial_results) == 1:
        return partial_results[0]

    merge_prompt = ATTRIBUTE_MERGE_PROMPT.format(
        candidate_json=json.dumps(partial_results, ensure_ascii=True, indent=2)
    )
    return _call_json_prompt(merge_prompt, num_predict=2500)


def _batch_clauses(clauses: List[Dict[str, str]], batch_size: int = 4) -> List[List[Dict[str, str]]]:
    # Smaller clause batches are usually more stable than asking the model to analyze the whole contract at once.
    return [clauses[i:i + batch_size] for i in range(0, len(clauses), batch_size)]


def extract_clause_insights(clauses: List[Dict[str, str]]) -> List[Dict[str, Any]]:
    # Ask the model to enrich each clause with a summary, category, obligations, and risk flags.
    if not clauses:
        return []

    enriched: List[Dict[str, Any]] = []
    for batch in _batch_clauses(clauses):
        prompt = CLAUSE_PROMPT.format(
            category_list=CATEGORY_LIST,
            clauses_json=json.dumps(batch, ensure_ascii=True, indent=2)
        )
        raw_response = _post_to_ollama(prompt, num_predict=2200)
        result = _parse_clause_batch_response(raw_response)
        batch_clauses = result.get("clauses", [])
        if not isinstance(batch_clauses, list):
            batch_clauses = []
        enriched.extend(batch_clauses)
    return enriched


def _extract_name(segment: str) -> str:
    primary = re.split(r",|\bhereinafter\b|\(\s*\"", segment, maxsplit=1, flags=re.IGNORECASE)[0]
    primary = re.sub(r"^\s*and\s+", "", primary, flags=re.IGNORECASE)
    return primary.strip(" -,:;")


def _extract_address(segment: str) -> str:
    patterns = [
        r"registered office at (?P<value>.*?)(?:,?\s*hereinafter|,?\s*\(\s*\"|$)",
        r"residing at (?P<value>.*?)(?:,?\s*hereinafter|,?\s*called the|$)",
        r"having its registered office at (?P<value>.*?)(?:,?\s*hereinafter|,?\s*\(\s*\"|$)",
        r"having an address at (?P<value>.*?)(?:,?\s*hereinafter|,?\s*\(\s*\"|$)",
    ]
    for pattern in patterns:
        match = re.search(pattern, segment, flags=re.IGNORECASE)
        if match:
            return match.group("value").strip(" ,.;")
    return ""


def _extract_age(segment: str) -> str:
    match = re.search(r"aged\s+(?P<value>\d+\s*(?:years?)?)", segment, flags=re.IGNORECASE)
    return match.group("value").strip() if match else ""


def _extract_description(segment: str) -> str:
    match = re.search(
        r",\s*(?P<value>(?:a|an)\s+.*?)(?:,\s*with its|\s+residing at|\s+having its|\s+hereinafter|,?\s*\(\s*\"|$)",
        segment,
        flags=re.IGNORECASE,
    )
    return match.group("value").strip(" ,.;") if match else ""


def _clean_role(role: str) -> str:
    role = re.sub(r"\s+", " ", role).strip(" ,.;")
    return role.title() if role.isupper() else role


def _extract_parties_from_text(contract_text: str) -> Dict[str, str]:
    # Contracts often introduce parties near the top, so use a rule-based pass there to fill common fields.
    intro_text = contract_text[:4000].replace("\n", " ")
    intro_text = re.sub(r"\s+", " ", intro_text)
    between_match = re.search(r"\bbetween\b[:\s]*", intro_text, flags=re.IGNORECASE)
    if between_match:
        intro_text = intro_text[between_match.end():]

    stop_markers = [" witnesseth", " whereas", " now this", " # 1.", " 1."]
    lowered_intro = intro_text.lower()
    stop_positions = [lowered_intro.find(marker) for marker in stop_markers if lowered_intro.find(marker) != -1]
    if stop_positions:
        intro_text = intro_text[: min(stop_positions)]

    party_pattern = re.compile(
        r"(?P<segment>(?:Mr\.|Mrs\.|Ms\.|M/s\.|[A-Z][A-Za-z0-9&.,'()/ -]+?)[^.]{0,500}?)"
        r"(?:\(\s*\"?(?P<role_q>[^\"\)]+)\"?\s*\)|hereinafter called the (?P<role_h>[A-Z][A-Z ]+?)(?: of the [A-Z ]+)?(?:,|\.| and))",
        flags=re.IGNORECASE,
    )

    parties: Dict[str, str] = {}
    seen_names = set()
    party_index = 1

    for match in party_pattern.finditer(intro_text):
        segment = match.group("segment").strip(" ,.;")
        role = _clean_role(match.group("role_q") or match.group("role_h") or "")
        name = _extract_name(segment)
        if not name or name.lower() in seen_names:
            continue

        seen_names.add(name.lower())
        prefix = f"party_{party_index}"
        parties[f"{prefix}_name"] = name
        if role:
            parties[f"{prefix}_reference"] = role

        address = _extract_address(segment)
        if address:
            parties[f"{prefix}_address"] = address

        age = _extract_age(segment)
        if age:
            parties[f"{prefix}_age"] = age

        description = _extract_description(segment)
        if description:
            parties[f"{prefix}_description"] = description

        party_index += 1
        if party_index > 2:
            break

    if party_index > 1:
        parties["parties"] = str(party_index - 1)

    return parties


def _merge_party_attributes(attributes: Dict[str, str], contract_text: str) -> Dict[str, str]:
    # Only use regex-extracted party details to fill gaps; keep model values when they already exist.
    merged = dict(attributes)
    for key, value in _extract_parties_from_text(contract_text).items():
        if value and not merged.get(key):
            merged[key] = value
    return merged


def extract_contract_data(contract_text: str, clauses: List[Dict[str, str]]) -> Dict[str, Any]:
    # This combines the two AI passes: one over the contract text, one over the clause list.
    attributes_result = extract_attributes(contract_text)
    normalized_attributes = _normalize_attributes(attributes_result.get("attributes", {}))
    merged_attributes = _merge_party_attributes(normalized_attributes, contract_text)
    clause_result = extract_clause_insights(clauses)
    return {
        "contract_type": attributes_result.get("contract_type", "Unknown"),
        "attributes": merged_attributes,
        "clauses": clause_result,
    }


def _normalize_attributes(attributes: Any) -> Dict[str, str]:
    # Normalize model-generated keys into a predictable snake_case shape before export.
    if not isinstance(attributes, dict):
        return {}

    normalized: Dict[str, str] = {}
    for key, value in attributes.items():
        if value in (None, "", [], {}):
            continue
        clean_key = re.sub(r"[^a-z0-9_]+", "_", str(key).strip().lower())
        clean_key = re.sub(r"_+", "_", clean_key).strip("_")
        if not clean_key:
            continue
        normalized[clean_key] = str(value).strip()
    return normalized


def _normalize_clause_number(value: Any, fallback: str) -> str:
    text = str(value).strip()
    return text or fallback


def validate_and_fill(data: Dict[str, Any], source_clauses: List[Dict[str, str]] | None = None) -> Dict[str, Any]:
    # Clean up model output and make sure source clauses are still present even if the model skipped some.
    if not isinstance(data, dict):
        data = {}

    data["contract_type"] = str(data.get("contract_type") or "Unknown").strip()
    data["attributes"] = _normalize_attributes(data.get("attributes", {}))
    data["clauses"] = data.get("clauses", [])

    if not isinstance(data["clauses"], list):
        data["clauses"] = []

    source_lookup = {}
    source_lookup_by_number = {}
    if source_clauses:
        source_lookup = {
            (str(clause.get("clause_number", "")).strip(), str(clause.get("heading", "")).strip()): clause
            for clause in source_clauses
        }
        source_lookup_by_number = {
            str(clause.get("clause_number", "")).strip(): clause for clause in source_clauses
        }

    normalized_clauses: List[Dict[str, Any]] = []
    for idx, clause in enumerate(data["clauses"], start=1):
        if not isinstance(clause, dict):
            clause = {}

        clause_number = _normalize_clause_number(clause.get("clause_number"), str(idx))
        heading = str(clause.get("heading") or "").strip()
        category = str(clause.get("category") or "General").strip() or "General"
        summary = str(clause.get("summary") or "").strip()

        obligations = clause.get("key_obligations", [])
        if not isinstance(obligations, list):
            obligations = [str(obligations)] if obligations else []
        obligations = [str(item).strip() for item in obligations if str(item).strip()]

        risk_flags = clause.get("risk_flags", [])
        if not isinstance(risk_flags, list):
            risk_flags = [str(risk_flags)] if risk_flags else []
        risk_flags = [str(item).strip() for item in risk_flags if str(item).strip()]

        source_clause = source_lookup.get((clause_number, heading)) or source_lookup_by_number.get(clause_number)
        source_text = ""
        if source_clause:
            source_text = str(source_clause.get("text") or "").strip()

        normalized_clauses.append(
            {
                "clause_number": clause_number,
                "heading": heading,
                "category": category,
                "summary": summary,
                "key_obligations": obligations,
                "risk_flags": risk_flags,
                "source_text": source_text,
            }
        )

    if source_clauses:
        seen_numbers = {clause["clause_number"] for clause in normalized_clauses}
        for idx, clause in enumerate(source_clauses, start=1):
            clause_number = _normalize_clause_number(clause.get("clause_number"), str(idx))
            if clause_number in seen_numbers:
                continue
            normalized_clauses.append(
                {
                    "clause_number": clause_number,
                    "heading": str(clause.get("heading") or "").strip(),
                    "category": "General",
                    "summary": "",
                    "key_obligations": [],
                    "risk_flags": [],
                    "source_text": str(clause.get("text") or "").strip(),
                }
            )

    data["clauses"] = normalized_clauses
    return data
