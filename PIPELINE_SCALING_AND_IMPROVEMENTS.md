# Contract Extraction Pipeline: Current State, Improvements, and Scale Plan

## Purpose
This document explains:

1. The current pipeline implemented in this repository
2. The main strengths and weaknesses of the current approach
3. Improvements that can be made in the next iteration
4. How to scale the pipeline to process 10,000 `.docx` files
5. How to support different LLMs instead of relying on a single local model

## Current Code Layout

- [extract.py](/C:/Users/User/Downloads/Contract extractor/extract.py): CLI entry point and pipeline orchestration
- [preprocess.py](/C:/Users/User/Downloads/Contract extractor/preprocess.py): Word parsing, cleanup, clause splitting, chunking
- [llm.py](/C:/Users/User/Downloads/Contract extractor/llm.py): LLM prompts, Ollama calls, JSON parsing, normalization
- [excel_writer.py](/C:/Users/User/Downloads/Contract extractor/excel_writer.py): Excel workbook generation
- [PIPELINE_EXPLANATION.md](/C:/Users/User/Downloads/Contract extractor/PIPELINE_EXPLANATION.md): shorter overview of the current flow

## Current Pipeline Overview

The implemented pipeline is a staged extraction system:

1. Read a `.docx` or `.doc`
2. Convert `.doc` to temporary `.docx` if needed
3. Extract document text and tables in document order
4. Normalize the extracted text
5. Split the contract into clause-like blocks
6. Send full text chunks to the LLM for contract type and attribute extraction
7. Send clause batches to the LLM for clause-level summaries, categories, obligations, and risk flags
8. Normalize and validate the LLM response
9. Write the output to Excel

This is already better than a one-shot prompt because it separates:

- deterministic parsing work
- map-style attribute extraction
- clause-level AI enrichment
- post-processing and validation

## Detailed Current Pipeline

### 1. Entry point and orchestration
The user runs:

```powershell
python extract.py contract.docx
```

The `run()` function in [extract.py](/C:/Users/User/Downloads/Contract extractor/extract.py) does the following:

1. Validates that the input file exists
2. Calls `prepare_contract()` to parse and structure the contract
3. Optionally uses a mock response when `--mock` is provided
4. Otherwise calls `extract_contract_data()` for AI extraction
5. Calls `validate_and_fill()` to normalize the result and preserve missing clauses
6. Calls `write_excel()` to create the final workbook

The output currently targets Excel as the main review artifact, with optional JSON export.

### 2. Input resolution and legacy `.doc` handling
`resolve_word_path()` in [preprocess.py](/C:/Users/User/Downloads/Contract extractor/preprocess.py) supports:

- `.docx` directly
- `.doc` by converting it to a temporary `.docx`

`.doc` conversion uses Microsoft Word automation through `win32com`. That means:

- it works only on Windows environments with Word installed
- it is not suitable for containerized or Linux-first scaling without a replacement strategy
- it introduces a machine dependency that becomes a bottleneck at scale

### 3. Text extraction
`extract_text()` loads the document with `python-docx` and extracts lines via `_extract_lines()`.

Current behavior:

- paragraphs are read in document order
- heading styles like `Heading1`, `Heading2` are converted into `#`-prefixed lines
- tables are flattened into pipe-separated row text
- tables are wrapped with `[TABLE]` and `[/TABLE]`
- repeated spaces and overly large blank-line gaps are cleaned

This is a good practical compromise because it preserves enough structure for the LLM without requiring a complex document-layout engine.

### 4. Clause segmentation
`split_into_clauses()` converts cleaned text into clause blocks before the LLM sees them.

The current clause logic looks for:

- numbered headings like `1 Term`
- nested headings like `2.1 Payment`
- roman numerals
- single-letter headings
- number-only lines followed by the actual heading text

Each output clause contains:

- `clause_number`
- `heading`
- `text`

If no clause heading has been found yet, the pipeline creates a fallback `Preamble` clause.

This is one of the most important improvements in the current implementation because the LLM is enriching pre-built clause blocks instead of inventing the clause boundaries from scratch.

### 5. Contract chunking for attribute extraction
`chunk_text()` splits long contract text into paragraph-based chunks, with a default max size of 7,000 characters.

Then `extract_attributes()` in [llm.py](/C:/Users/User/Downloads/Contract extractor/llm.py):

1. Sends each chunk to the LLM with the attribute extraction prompt
2. Receives per-chunk JSON results
3. Merges the partial outputs if the contract required multiple chunks

This is effectively a map-reduce pattern:

- map: extract attributes from each chunk
- reduce: merge chunk-level outputs into one contract-level attribute set

This is much safer than truncating the contract and hoping critical fields are in the visible window.

### 6. Clause-level enrichment
`extract_clause_insights()` groups clauses into batches of 4 using `_batch_clauses()`.

Each clause batch is sent to the LLM with instructions to return:

- `clause_number`
- `heading`
- `category`
- `summary`
- `key_obligations`
- `risk_flags`

The current category list includes values such as:

- Parties
- Term
- Payment
- Termination
- Confidentiality
- Indemnity
- Liability
- Governing Law
- Dispute Resolution
- IP
- Notice
- Compliance
- General
- Other

This batching keeps prompt size controlled and reduces the chance that the model forgets later clauses in a long contract.

### 7. LLM transport and prompt behavior
The current LLM layer is built around Ollama:

- URL from `OLLAMA_URL`
- model from `OLLAMA_MODEL`
- default model: `llama3.1:8b`

`_post_to_ollama()` sends a non-streaming generation request with:

- low temperature
- `top_p`
- repeat penalty
- timeout of 300 seconds

Prompt strategy today:

- one system prompt for strict JSON-only behavior
- one attribute prompt
- one attribute merge prompt
- one clause prompt

This is a clean starting point, but the current code assumes:

- one provider
- one API contract
- one generation style

That is fine for a prototype, but it should be abstracted before scaling.

### 8. Response parsing and validation
The current code is defensive in a useful way.

`parse_llm_response()`:

- strips code fences
- locates the outer JSON object
- attempts JSON parsing
- tries a trailing-comma cleanup fallback

`_parse_clause_batch_response()` also tries to recover from responses that contain:

- extra objects
- malformed wrappers
- multiple JSON fragments

Then `validate_and_fill()`:

- normalizes `contract_type`
- normalizes attribute keys into snake_case
- normalizes list fields
- attaches `source_text` back onto each clause
- restores source clauses that the model failed to return

This fallback behavior is important because it keeps the output auditable even when the model is imperfect.

### 9. Additional rule-based party extraction
The current pipeline does not rely only on the LLM for party metadata.

`_extract_parties_from_text()` attempts to pull:

- party names
- party roles
- addresses
- age
- short descriptions

from the introductory part of the contract using regex heuristics.

Then `_merge_party_attributes()` fills missing party fields if the LLM did not return them.

This is a strong design choice because party extraction is one of the few places where simple rules often outperform a smaller LLM.

### 10. Excel output
`write_excel()` creates three sheets:

- `Summary`
- `Attributes`
- `Clauses`

Important output details:

- `Summary` gives counts and clause-category distribution
- `Attributes` stores extracted factual values
- `Clauses` stores both AI output and `Source Text`
- clauses with risk flags are visually highlighted

The inclusion of original clause text is especially useful for reviewers, debugging, and model evaluation.

## Strengths of the Current Implementation

The current pipeline already does several things right:

- deterministic preprocessing before AI
- chunked extraction instead of full-document truncation
- clause-level analysis instead of one giant generation
- JSON normalization and fallback recovery
- preservation of source text for auditability
- rule-based enrichment for party extraction
- clean separation between preprocessing, LLM logic, orchestration, and Excel output

For a local prototype, this is a solid foundation.

## Current Limitations

### 1. Single-provider design
`llm.py` is tightly coupled to Ollama. There is no abstraction for:

- OpenAI
- Anthropic
- Gemini
- Azure OpenAI
- Together
- local vLLM / TGI

That makes testing or swapping models harder than it should be.

### 2. No structured schema enforcement beyond prompt instructions
The prompts ask for specific JSON, but the runtime does not enforce a strict schema with validation libraries such as:

- Pydantic
- JSON Schema
- provider-native structured outputs

This increases downstream cleanup effort.

### 3. Sequential processing
The current flow is synchronous and single-document oriented.

For one contract this is fine. For 10,000 contracts it becomes a bottleneck because:

- contracts are processed one after another
- chunk calls are sequential
- clause batches are sequential
- Excel writing is per-document and synchronous

### 4. No persistence layer for intermediate stages
If the process fails mid-run, the current code does not store:

- extracted raw text
- clause segmentation results
- per-chunk LLM responses
- per-batch clause outputs
- final normalized JSON status

That makes restart and debugging harder at scale.

### 5. No metrics or evaluation framework
There is no built-in tracking for:

- success rate
- average latency
- average clauses per document
- parse-failure rate
- model disagreement rate
- extraction accuracy against a gold dataset

Without this, scaling will be operationally risky.

### 6. `.doc` conversion does not scale well
Microsoft Word automation is fragile for large batch jobs. It is not ideal for:

- parallel workers
- headless servers
- cloud deployment
- Linux-based processing nodes

### 7. No queueing, retries, or idempotency
The current script is great as a CLI, but batch processing at 10,000 documents needs:

- job queueing
- retry policies
- document IDs
- deduplication
- resumability

### 8. Attribute vocabulary is still open-ended
The model can generate valid but inconsistent keys such as:

- `service_provider_name`
- `vendor_name`
- `supplier_name`
- `party_1_name`

This is useful for exploration, but not enough for a reliable downstream data product.

## Recommended Improvements

## Improvement Group 1: Make outputs more consistent

### 1. Introduce a canonical attribute schema
Add a schema layer that maps extracted keys into standard fields such as:

- `agreement_type`
- `effective_date`
- `party_1_name`
- `party_1_role`
- `party_2_name`
- `party_2_role`
- `governing_law`
- `jurisdiction`
- `initial_term_start`
- `initial_term_end`
- `renewal_term`
- `payment_amount`
- `payment_frequency`
- `security_deposit`
- `termination_notice_period`
- `liability_cap`

Recommended design:

1. Keep raw extracted attributes
2. Add normalized canonical fields
3. Store unmapped attributes separately for review

This prevents data loss while still giving the business a stable schema.

### 2. Add contract-type-specific enrichment
After identifying contract type, run a second pass tuned for that family:

- NDA
- MSA
- SOW
- lease / rent agreement
- employment agreement
- vendor agreement

Example:

- leases need premises, rent, deposit, lock-in, maintenance, notice period
- SOWs need milestones, deliverables, acceptance criteria, timelines
- NDAs need confidentiality scope, exceptions, survival, disclosure rules

This usually improves field completeness more than trying to create one universal prompt.

### 3. Enforce structured output validation
Introduce Pydantic or JSON Schema models for:

- attribute extraction result
- merged contract result
- clause analysis result

Benefits:

- cleaner failure handling
- less post-hoc key cleanup
- easier provider switching
- easier test generation

## Improvement Group 2: Improve reliability

### 4. Save intermediate artifacts
For each document, save:

- extracted text
- clause JSON
- chunk-level attribute outputs
- merged attribute output
- clause-batch outputs
- final normalized JSON
- final Excel path

A simple folder or DB-backed structure makes restart and QA much easier.

### 5. Add retries and fallback model routing
If the primary model fails or returns invalid JSON:

1. retry once with the same provider
2. retry with a smaller prompt or smaller batch
3. route to a stronger fallback model

This is especially useful for clause batches with malformed outputs.

### 6. Add better observability
Track at least:

- document ID
- file name
- processing stage
- model used
- token or character volume
- latency
- parse success or failure
- retry count
- final status

Even lightweight JSON logs are enough to start.

### 7. Add evaluation samples
Create a benchmark folder of representative contracts with expected outputs.

Track:

- attribute precision and recall
- clause coverage
- category accuracy
- risk-flag usefulness

Without this, model upgrades will be guesswork.

## Improvement Group 3: Improve preprocessing

### 8. Strengthen clause segmentation
Current regex segmentation is good, but it can be extended for:

- `Section 1`, `Article II`, `Clause 3`
- schedules and annexures
- bullet-led obligations under a clause
- contracts with all-caps headings
- contracts where the heading is on one line and body starts immediately after punctuation

This will reduce clause misses before the LLM step.

### 9. Improve table extraction
Some legal facts live in tables, especially in:

- SOW deliverable tables
- rent schedules
- milestone pricing tables
- signature / party blocks

Recommended improvement:

- preserve row and column meaning more explicitly
- optionally tag table origin and nearby heading
- mark whether a clause came from paragraph text or a table

### 10. Replace `.doc` conversion dependency for scaled systems
For scale, consider:

- pre-converting `.doc` files in a Windows-only preprocessing stage
- rejecting `.doc` from the main pipeline and converting them upstream
- using a document-conversion service if quality is acceptable

The key point is to remove Word automation from the hot path of large batch processing.

## How to Scale to 10,000 `.docx` Files

Processing 10,000 documents is not just a "run the script in a loop" problem. The pipeline needs to become a batch system.

## Recommended target architecture

Use a multi-stage architecture:

1. Intake stage
2. Preprocessing stage
3. LLM extraction stage
4. Normalization and validation stage
5. Output generation stage
6. Monitoring and reprocessing stage

### Stage 1: Intake
Responsibilities:

- assign a unique `document_id`
- record input metadata
- detect file type
- hash the file for deduplication
- register job state in a database

Suggested metadata:

- `document_id`
- `source_path`
- `original_filename`
- `file_hash`
- `file_type`
- `received_at`
- `status`

### Stage 2: Preprocessing workers
Responsibilities:

- extract clean text
- segment clauses
- store intermediate JSON

Store outputs such as:

- `document_text`
- `clauses`
- `clause_count`
- `text_length`
- `preprocess_status`

This stage should be deterministic and parallelizable.

### Stage 3: LLM extraction workers
Responsibilities:

- attribute extraction on text chunks
- chunk merge
- clause enrichment in clause batches
- retries and fallback routing

This stage should be the only expensive AI stage and should run on a queue.

### Stage 4: Normalization workers
Responsibilities:

- canonicalize attribute names
- validate clause structure
- attach source text
- mark confidence or review-required flags

### Stage 5: Output generation
Responsibilities:

- generate final JSON
- optionally generate Excel
- optionally push data into a database or API

At 10,000 documents, JSON should be treated as the system-of-record output. Excel should be optional because workbook generation is slower and less machine-friendly.

### Stage 6: Monitoring and recovery
Responsibilities:

- identify failed documents
- requeue only failed stages
- inspect model-specific failure patterns
- support partial reruns

## Operational design for 10,000 documents

### Use a queue
Use a job queue such as:

- Celery + Redis
- RQ + Redis
- RabbitMQ workers
- cloud queue equivalents

Each document becomes an independent job.

### Make jobs idempotent
If the same file is retried, it should not create duplicate outputs.

A job should check:

- has preprocessing already succeeded
- has attribute extraction already succeeded
- has clause extraction already succeeded
- has final output already been written

### Parallelize by document and by stage
You can parallelize at two levels:

1. document-level parallelism
2. subtask-level parallelism within a document

Recommended first step:

- parallelize by document first
- keep within-document logic simple

Then later:

- parallelize chunk extraction for very large contracts
- parallelize clause-batch calls only if provider rate limits allow it

### Store intermediate data outside memory
For 10,000 files, persist intermediate results to:

- a database
- object storage
- filesystem job folders

Minimum outputs to persist:

- raw extracted text
- clause segmentation JSON
- LLM raw outputs
- normalized final JSON
- processing logs

### Separate review artifacts from machine outputs
Recommended output contract:

- JSON for downstream systems
- Excel only for human review or sample audits

If every document must generate Excel, do that as a later stage, not in the critical extraction path.

## Throughput strategy

Actual throughput depends on:

- average contract length
- average clause count
- model latency
- hardware
- concurrency limits

But the design target should be:

- preprocessing is cheap and highly parallel
- LLM stage is rate-limited and carefully routed
- output generation is asynchronous and non-blocking

Example approach:

1. Preprocess all 10,000 docs first
2. Prioritize short and medium contracts for quick wins
3. Route only hard or large documents to more expensive models
4. Re-run only failure cases, not the full dataset

## Using Different LLMs

The current code assumes Ollama. To scale well, the LLM layer should be converted into a provider abstraction.

## Recommended LLM abstraction

Introduce a provider interface with methods like:

- `generate_attributes(text_chunk, prompt_config)`
- `merge_attributes(candidate_results, prompt_config)`
- `analyze_clause_batch(clauses, prompt_config)`

Then implement provider adapters:

- `OllamaProvider`
- `OpenAIProvider`
- `AnthropicProvider`
- `GeminiProvider`
- `AzureOpenAIProvider`
- `LocalVLLMProvider`

This lets the rest of the pipeline remain unchanged while the backend model changes.

## Recommended multi-LLM routing strategy

Do not use the same model for every task.

Recommended task split:

### Option A: economical hybrid strategy

- small local or cheap hosted model for preprocessing-adjacent extraction tasks
- stronger hosted model for merge and hard clause batches

Example use:

- local model for first-pass attributes
- stronger remote model for malformed outputs, long contracts, or low-confidence cases

### Option B: tiered strategy by document complexity

- Tier 1: short, standard agreements -> cheaper model
- Tier 2: medium complexity contracts -> balanced model
- Tier 3: long or messy contracts -> strongest model

Routing signals:

- text length
- clause count
- number of tables
- parse anomalies
- previous retry failures

### Option C: specialist-by-task strategy

- Model A for attribute extraction
- Model B for clause summarization
- Model C for final review or normalization

This is often better than asking one model to do everything equally well.

## Suggested model roles

Without tying the design to one vendor, a practical pattern is:

- local model: cheap bulk processing, development, and privacy-sensitive environments
- mid-tier hosted model: standard production extraction
- top-tier hosted model: exception handling and highest-risk contracts

This gives better cost control than running the strongest model on all 10,000 files.

## Confidence-based routing

Add confidence heuristics to decide when a second model should be used.

Possible triggers:

- invalid JSON
- too few extracted attributes
- missing both party names
- zero clause summaries on a document with many clauses
- too many `Other` categories
- empty risk flags on a clearly high-risk contract
- mismatch between source clause count and returned clause count

When these occur:

1. retry with smaller batches
2. retry with fallback prompt
3. escalate to a stronger model

## Cost and performance design

For 10,000 documents, cost control matters.

Recommended principle:

- use the cheapest model that reliably succeeds for the task
- reserve premium models for exceptions

Practical cost reducers:

- preprocess once and cache permanently
- do not resend the same text on retries if only the clause batch failed
- do not regenerate Excel during repeated extraction attempts
- skip merge calls when there is only one chunk
- route short documents to smaller models

## Suggested data model for a scaled system

Each document should have durable records such as:

- `document_id`
- `source_filename`
- `file_hash`
- `preprocess_version`
- `prompt_version`
- `model_provider`
- `model_name`
- `attribute_status`
- `clause_status`
- `final_status`
- `retry_count`
- `needs_review`
- `output_json_path`
- `output_excel_path`

This is critical for reproducibility when prompts and models change over time.

## Suggested rollout plan

### Phase 1: stabilize current single-document pipeline

- add canonical schema
- add JSON artifact saving
- add structured validation
- add logging
- add benchmark test set

### Phase 2: introduce provider abstraction

- separate Ollama-specific transport from business logic
- add one hosted provider
- add fallback routing

### Phase 3: introduce batch processing

- queue-based worker architecture
- persistent document state
- retries and resumability

### Phase 4: optimize for 10,000-document throughput

- parallel preprocessing
- model routing by complexity
- review queue for low-confidence outputs
- optional Excel generation stage

## Concrete Next Steps for This Repository

If this repo is the one you want to evolve, the most practical next implementation steps are:

1. Refactor `llm.py` into provider-independent business logic plus provider adapters
2. Add a canonical contract schema and validation models
3. Save intermediate JSON artifacts beside each run
4. Add a batch runner for folder-based processing
5. Add retry and logging around every LLM call
6. Make Excel generation optional in batch mode
7. Add a benchmark dataset with expected outputs

## Summary

The current repository already has a good prototype architecture because it:

- preprocesses deterministically
- chunks attribute extraction
- enriches clauses in batches
- normalizes outputs
- preserves source text for auditability

To move from prototype to a 10,000-document production pipeline, the biggest changes should be:

- provider abstraction for different LLMs
- persistent intermediate artifacts
- canonical schema enforcement
- queue-based batch execution
- retries, observability, and benchmark evaluation

The main scaling idea is simple: keep preprocessing deterministic and cheap, keep LLM work modular and retryable, and route only the hardest contracts to the most expensive models.
