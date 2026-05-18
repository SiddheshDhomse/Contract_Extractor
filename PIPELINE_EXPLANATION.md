# Contract Extraction Pipeline

## Goal
This project reads Word contracts, uses AI to extract structured legal information, and writes the result into Excel.

The intended output is:
- `Attributes`: factual values such as party names, addresses, dates, amounts, duration, notice periods, jurisdiction, deposit, renewal terms, etc.
- `Clauses`: one row per contract clause with AI-generated category, summary, obligations, and risk flags.
- `Summary`: a quick overview of contract type, clause count, risk count, and clause-category breakdown.

## Current Pipeline

### 1. Input handling
Entry point: [extract.py](/C:/Users/User/Downloads/Contract extractor/extract.py)

The script accepts a Word file:
- `.docx` is read directly
- `.doc` is first converted to temporary `.docx` using Microsoft Word automation through `win32com`

Main function flow:
1. Validate input path
2. Read and preprocess the contract
3. Run AI extraction
4. Normalize and validate output
5. Write Excel workbook

### 2. Preprocessing
Preprocessing logic: [preprocess.py](/C:/Users/User/Downloads/Contract extractor/preprocess.py)

What it does:
- Opens the Word document
- Reads paragraphs and tables in document order
- Preserves heading-like structure
- Converts tables into readable text rows
- Cleans repeated whitespace
- Splits the document into deterministic clause blocks before AI is called

Important functions:
- `resolve_word_path()`: supports `.docx` and `.doc`
- `extract_text()`: produces clean contract text
- `split_into_clauses()`: creates clause blocks such as `1 Parties`, `2 Term`, `3 Payment Terms`
- `prepare_contract()`: returns:
  - full cleaned text
  - pre-segmented clause list
- `chunk_text()`: breaks long contracts into smaller pieces for AI

Why this matters:
- The old version pushed one large text blob to the model
- The new version structures the contract first, which is much more reliable for large or mixed-format agreements

### 3. AI extraction
AI logic: [llm.py](/C:/Users/User/Downloads/Contract extractor/llm.py)

The system now uses staged AI extraction instead of one-shot extraction.

Stage A: attribute extraction
- The full contract text is chunked
- Each chunk is sent to Ollama separately
- AI extracts:
  - `contract_type`
  - `attributes`
- If there are multiple chunks, the chunk-level results are merged into one final attribute set

Stage B: clause enrichment
- Clause blocks from preprocessing are grouped into small batches
- Each batch is sent to Ollama
- AI returns structured clause analysis for each clause:
  - `clause_number`
  - `heading`
  - `category`
  - `summary`
  - `key_obligations`
  - `risk_flags`

Stage C: normalization
- Keys are cleaned into snake_case where needed
- Missing fields are filled safely
- Clauses are matched back to their original source text
- If the model misses a clause, the pipeline still keeps that clause in output using fallback data

Important functions:
- `_post_to_ollama()`
- `extract_attributes()`
- `extract_clause_insights()`
- `extract_contract_data()`
- `validate_and_fill()`

### 4. Excel output
Excel writer: [excel_writer.py](/C:/Users/User/Downloads/Contract extractor/excel_writer.py)

Workbook structure:
- `Summary`
- `Attributes`
- `Clauses`

The `Clauses` sheet now includes:
- Clause number
- Heading
- Category
- Summary
- Key obligations
- Risk flags
- Source text

This makes the output easier to audit because the AI summary is shown alongside the clause’s original extracted text.

## Changes Made

### 1. Replaced one-shot AI extraction with a staged pipeline
Before:
- One truncated contract blob
- One prompt
- One JSON response

Problems:
- Easy to miss clauses in long contracts
- Truncation could remove important sections
- More likely to break on different contract types

Now:
- Text is chunked for attributes
- Clauses are segmented before AI
- Clauses are analyzed in batches

This is the biggest reliability improvement.

### 2. Added deterministic clause segmentation
Before:
- Clause boundaries were left entirely to the model

Now:
- The parser tries to identify headings and clause numbers before the AI step
- The model enriches clauses instead of inventing clause boundaries

Benefit:
- Better consistency across MSA, SOW, NDA, lease, rent agreement, and similar formats

### 3. Added `.doc` support
Before:
- Only `.docx` was realistically supported by `python-docx`

Now:
- Legacy `.doc` files are converted to temporary `.docx` via Word automation

Note:
- This depends on Microsoft Word being installed and usable on the machine

### 4. Improved validation and fallback behavior
Before:
- If the AI returned malformed or incomplete structure, output quality dropped sharply

Now:
- Top-level structure is normalized
- Attribute keys are cleaned
- Missing clause fields are filled
- Original clause text is preserved
- Missed clauses are still included with fallback values

### 5. Fixed Windows console issues
Before:
- Some Unicode banner/output characters caused `UnicodeEncodeError` on this environment

Now:
- Console output is ASCII-safe
- The script is less likely to crash just while printing progress

### 6. Improved Excel output
Before:
- Clauses sheet had only processed AI fields

Now:
- Clauses sheet also stores `Source Text`
- Better for manual review and debugging

## Current Working

### What the pipeline is doing now
When you run:

```powershell
python extract.py your_contract.docx
```

the current behavior is:
1. Reads the Word contract
2. Converts `.doc` to `.docx` if needed
3. Extracts cleaned text and tables
4. Splits the contract into clause blocks
5. Sends chunked text to AI for contract type and attributes
6. Sends clause batches to AI for clause-level analysis
7. Normalizes the AI result
8. Writes Excel with summary, attributes, and clauses

### Expected output quality
The current version is better suited for:
- NDAs
- MSAs
- SOWs
- service agreements
- rent / leave and license agreements
- vendor agreements
- other structured legal contracts with headings and clause numbering

### Current limitations
It is improved, but not yet "flawless" in the strict sense.

Known limits:
- Clause batching on local models can be slow
- Output quality still depends on the Ollama model quality
- Very poorly formatted contracts may weaken clause detection
- `.doc` conversion depends on Word automation being available
- AI may still vary in how it names attributes unless we enforce a stronger schema layer later

## Recommended Next Improvements
If you want to push this further, the next high-value steps would be:

1. Add a canonical attribute schema layer
This would map variant keys like `party_1_name`, `service_provider_name`, `licensor_name` into standard business fields.

2. Add contract-type-specific post-processors
For example:
- NDA-specific fields
- SOW-specific milestone fields
- MSA-specific renewal and liability fields
- lease-specific rent and premises fields

3. Add JSON logging for each AI stage
This would help debug which chunk or clause batch failed.

4. Add retry logic around Ollama failures
Especially for clause batches.

5. Add sample-based evaluation
Keep a folder of representative contracts and compare extracted results to expected answers.

## File Responsibilities

- [extract.py](/C:/Users/User/Downloads/Contract extractor/extract.py): command-line pipeline runner
- [preprocess.py](/C:/Users/User/Downloads/Contract extractor/preprocess.py): Word parsing, cleaning, clause splitting, chunking
- [llm.py](/C:/Users/User/Downloads/Contract extractor/llm.py): prompts, Ollama calls, staged AI extraction, validation
- [excel_writer.py](/C:/Users/User/Downloads/Contract extractor/excel_writer.py): Excel workbook creation

## Short Summary
The project no longer relies on a single fragile AI prompt. It now:
- preprocesses contracts more carefully
- splits clauses before AI analysis
- extracts attributes from text chunks
- analyzes clauses in batches
- normalizes the output
- writes a more auditable Excel file

This makes it substantially more robust for different contract types than the original version.
