#!/usr/bin/env python3
"""
Validate DeepSeek RE classifications with local Ollama qwen3:30b.

V5 strengthens validation for multi-issue reviews so one valid atomic row
is not rejected merely because another issue appears in the same review.

V4 fixes repeated technical fallback rows by:
- calling Ollama's LOCAL REST API directly, without the ollama Python package;
- disabling thinking at the HTTP request level when supported;
- requesting simple marker-based output instead of strict JSON schemas;
- parsing marker, pipe-delimited, and JSON responses;
- preserving the original DeepSeek fields when Qwen3 chooses KEEP;
- stopping on an unparseable technical failure instead of falsely writing
  "Not valid";
- logging the raw Ollama response for diagnosis;
- checkpointing completed rows and resuming safely.

Only a successfully completed run is allowed to report that no eligible
validation row is blank.
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import shutil
import time
import urllib.error
import urllib.request
from copy import copy
from pathlib import Path
from typing import Any, Literal

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from pydantic import BaseModel, Field, model_validator
from tqdm import tqdm


VALIDATION_HEADER = "Qwen3 Validation (Valid/Not valid)"
REASON_HEADER = "Qwen3 Validation Reason"
FINAL_HEADER = "Qwen3 Final Result"

COLUMN_ALIASES = {
    "review_id": ["Review ID", "review_id", "ID", "ReviewID", "reviewId"],
    "review_title": [
        "Review Title", "Title", "Review Summary", "review_title"
    ],
    "review_text": [
        "Review Text", "Base_Reviews", "Review", "Review Content",
        "Review Body", "review_text", "content"
    ],
    "extracted_statement": [
        "Extracted Requirement Statement", "Proposed Extracted Requirement Statement",
        "RE Statement", "RE Unit",  # RE Unit is a legacy input-column alias.
        "Extracted Requirement"
    ],
    "category": [
        "RE Category", "Requirement Engineering RE Category",
        "Requirement Category", "Category"
    ],
    "main_type": [
        "Main Requirement Type",
        "Main Requirement Engineering RE Type",
        "Main RE Type", "Requirement Type"
    ],
    "quality_attribute": ["Quality Attribute", "NFR Quality Attribute"],
    "category_explanation": [
        "Category Explanation", "Classification Explanation",
        "RE Explanation", "Explanation"
    ],
    "classification_method": [
        "Classification Method", "Filter Method", "Model",
        "LLM Model", "Classifier"
    ],
}

ALLOWED_CATEGORIES = (
    "Feature Request",
    "Function-related Bug/Issue",
    "Functional Requirement",
    "Usability",
    "Performance",
    "Reliability/Availability",
    "Security",
    "Privacy",
    "Compatibility/Portability",
    "Maintainability",
    "Scalability",
    "Other Non-Functional Requirement",
    "Not RE-related",
)

FUNCTIONAL_CATEGORIES = {
    "Feature Request",
    "Function-related Bug/Issue",
    "Functional Requirement",
}


class ValidationOutput(BaseModel):
    qwen3_validation: Literal["Valid", "Not valid"]
    reason: str = Field(min_length=5, max_length=2000)
    final_decision: Literal["Keep", "Correct", "Exclude"]
    final_re_statement: str = Field(max_length=2000)
    final_re_category: Literal[
        "Feature Request",
        "Function-related Bug/Issue",
        "Functional Requirement",
        "Usability",
        "Performance",
        "Reliability/Availability",
        "Security",
        "Privacy",
        "Compatibility/Portability",
        "Maintainability",
        "Scalability",
        "Other Non-Functional Requirement",
        "Not RE-related",
    ]
    final_main_requirement_type: Literal[
        "Functional", "Non-Functional", "Not applicable"
    ]

    @model_validator(mode="after")
    def make_consistent(self) -> "ValidationOutput":
        if self.final_re_category == "Not RE-related":
            self.final_decision = "Exclude"

        if self.final_decision == "Exclude":
            self.qwen3_validation = "Not valid"
            self.final_re_statement = ""
            self.final_re_category = "Not RE-related"
            self.final_main_requirement_type = "Not applicable"
            return self

        self.qwen3_validation = (
            "Valid" if self.final_decision == "Keep" else "Not valid"
        )

        if self.final_main_requirement_type == "Not applicable":
            self.final_main_requirement_type = (
                "Functional"
                if self.final_re_category in FUNCTIONAL_CATEGORIES
                else "Non-Functional"
            )

        return self


SYSTEM_PROMPT = r"""
You are an independent senior Requirements Engineering researcher validating
classifications produced by DeepSeek-r1:32b. Judge each classification only
against the supplied app-review text.

IMPORTANT TARGET-STATEMENT RULE
The current DeepSeek Extracted Requirement Statement is the specific atomic issue being
validated. A review may contain several separate valid issues, and those issues
may appear as different rows. Do not replace the current statement with another
issue from the same review merely because that other issue seems more prominent.

First ask:
"Is this proposed atomic statement directly supported anywhere in the review?"

If yes, and its RE category and Functional/Non-Functional type are correct,
choose KEEP.

Choose KEEP only when:
1. the proposed Extracted Requirement Statement is directly supported by at least one clear
   statement in the review;
2. it describes a concrete software requirement, missing capability, defect,
   expected behavior, or software quality concern;
3. the proposed RE category is correct;
4. the Functional/Non-Functional type is correct; and
5. no unsupported facts are introduced.

Choose CORRECT only when the current proposed statement itself is materially wrong,
unsupported, misleading, non-atomic, or categorized incorrectly.

Choose EXCLUDE only when the current proposed issue is not supported as a valid
software RE statement.

CRITICAL MULTI-ISSUE RULE
A review can legitimately generate multiple classification rows. Validate only
the proposed issue in the current row.

For example, a review may report all of these:
- login fails;
- a valid email is rejected;
- an alias cannot be created.

Each can be a separate valid Function-related Bug/Issue row. Do not reject the
alias-creation row simply because the login or email issue is also present.

Do not require the proposed issue to be the review's main issue. It only needs
to be directly and clearly supported.

CRITICAL PARAPHRASING RULE
Do not choose CORRECT merely because you can rewrite the extracted statement more
clearly, formally, concisely, or with different words. If its substantive
meaning and category/type are correct, choose KEEP.

CATEGORY GUIDANCE:
- Missing/new capability: Feature Request.
- Existing or expected function fails: Function-related Bug/Issue.
- Explicit system behavior: Functional Requirement.
- Navigation, clarity, readability, accessibility: Usability.
- Speed and latency: Performance.
- Crashes, freezes, instability, outages, data loss:
  Reliability/Availability.
- Unauthorized access, vulnerabilities, security controls: Security.
- Permissions, personal-data collection, consent, tracking, disclosure:
  Privacy.
- Device, OS, platform, or file-format operation:
  Compatibility/Portability.

Pure praise, ratings, insults, political/content opinions, and vague
dissatisfaction without a concrete software behavior are not RE.
""".strip()


OUTPUT_CONTRACT = r"""
Return only these six marker lines, with no JSON, Markdown, analysis, or text
outside the markers:

DECISION: KEEP
REASON: One to three evidence-based sentences.
STATEMENT: Final atomic RE statement.
CATEGORY: Feature Request
TYPE: Functional
END: YES

Allowed DECISION values:
KEEP
CORRECT
EXCLUDE

Allowed CATEGORY values:
Feature Request
Function-related Bug/Issue
Functional Requirement
Usability
Performance
Reliability/Availability
Security
Privacy
Compatibility/Portability
Maintainability
Scalability
Other Non-Functional Requirement
Not RE-related

Allowed TYPE values:
Functional
Non-Functional
Not applicable

For EXCLUDE use:
STATEMENT:
CATEGORY: Not RE-related
TYPE: Not applicable
""".strip()


def clean(value: Any) -> str:
    return "" if value is None else str(value).strip()


def norm(value: Any) -> str:
    return " ".join(clean(value).lower().split())


def map_headers(ws) -> dict[str, int]:
    actual = {
        norm(ws.cell(1, col).value): col
        for col in range(1, ws.max_column + 1)
        if clean(ws.cell(1, col).value)
    }

    resolved: dict[str, int] = {}

    for logical_name, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            key = norm(alias)
            if key in actual:
                resolved[logical_name] = actual[key]
                break

    required = ["review_text", "extracted_statement", "category", "main_type"]
    missing = [name for name in required if name not in resolved]

    if missing:
        headers = [
            clean(ws.cell(1, col).value)
            for col in range(1, ws.max_column + 1)
        ]
        raise KeyError(
            "Could not identify required columns: "
            + ", ".join(missing)
            + "\nHeaders found: "
            + ", ".join(headers)
        )

    return resolved


def find_or_add_header(ws, header: str) -> int:
    target = norm(header)

    for col in range(1, ws.max_column + 1):
        if norm(ws.cell(1, col).value) == target:
            return col

    col = ws.max_column + 1
    cell = ws.cell(1, col, header)

    if col > 1 and ws.cell(1, col - 1).has_style:
        cell._style = copy(ws.cell(1, col - 1)._style)

    cell.font = Font(bold=True)
    cell.alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    return col


def get_cell(ws, row: int, columns: dict[str, int], name: str) -> str:
    col = columns.get(name)
    return clean(ws.cell(row, col).value) if col else ""


def build_record(ws, row: int, columns: dict[str, int]) -> dict[str, str]:
    return {
        name: get_cell(ws, row, columns, name)
        for name in COLUMN_ALIASES
    }


def eligible(record: dict[str, str]) -> bool:
    return bool(
        record.get("review_text")
        or record.get("extracted_statement")
        or record.get("category")
    )


def build_prompt(record: dict[str, str], excel_row: int) -> str:
    return f"""
/no_think

{SYSTEM_PROMPT}

Validate Excel row {excel_row}.

Review ID: {record.get("review_id", "")}
Review Title: {record.get("review_title", "")}
Review Text: {record.get("review_text", "")}

DeepSeek Extracted Requirement Statement: {record.get("extracted_statement", "")}
DeepSeek RE Category: {record.get("category", "")}
DeepSeek Main Requirement Type: {record.get("main_type", "")}
DeepSeek Quality Attribute: {record.get("quality_attribute", "")}
DeepSeek Explanation: {record.get("category_explanation", "")}

TARGET ISSUE TO VALIDATE:
{record.get("extracted_statement", "")}

Evaluate this target issue independently. Do not substitute another issue from
the same review. If this target issue is directly supported and its category
and type are correct, return KEEP.

Remember:
- harmless paraphrasing is KEEP, not CORRECT;
- a review may have multiple separate valid rows;
- the target issue does not need to be the most important issue in the review.

{OUTPUT_CONTRACT}
""".strip()


def canonical_decision(value: Any) -> str:
    raw = norm(value)

    if raw in {"keep", "valid", "accept", "accepted"}:
        return "Keep"
    if raw in {"correct", "correction", "revise", "revised", "invalid",
               "not valid"}:
        return "Correct"
    if raw in {"exclude", "excluded", "not re-related", "not re related"}:
        return "Exclude"

    raise ValueError(f"Unsupported decision: {value!r}")


def canonical_category(value: Any) -> str:
    raw = norm(value)

    aliases = {norm(category): category for category in ALLOWED_CATEGORIES}
    aliases.update({
        "feature": "Feature Request",
        "bug": "Function-related Bug/Issue",
        "functional bug": "Function-related Bug/Issue",
        "function related bug": "Function-related Bug/Issue",
        "reliability": "Reliability/Availability",
        "availability": "Reliability/Availability",
        "compatibility": "Compatibility/Portability",
        "portability": "Compatibility/Portability",
        "other nfr": "Other Non-Functional Requirement",
        "non re": "Not RE-related",
        "not re related": "Not RE-related",
    })

    if raw in aliases:
        return aliases[raw]

    raise ValueError(f"Unsupported category: {value!r}")


def canonical_type(value: Any) -> str:
    raw = norm(value).replace("-", " ").replace("_", " ")

    if raw in {"functional", "fr"}:
        return "Functional"
    if raw in {"non functional", "nonfunctional", "nfr"}:
        return "Non-Functional"
    if raw in {"not applicable", "na", "n a", "none"}:
        return "Not applicable"

    raise ValueError(f"Unsupported requirement type: {value!r}")


def strip_thinking(text: str) -> str:
    return re.sub(
        r"<think>.*?</think>",
        "",
        clean(text),
        flags=re.I | re.S,
    ).strip()


def extract_json_object(text: str) -> dict[str, Any] | None:
    value = strip_thinking(text)
    value = re.sub(
        r"^```(?:json)?\s*|\s*```$",
        "",
        value,
        flags=re.I | re.S,
    ).strip()

    try:
        parsed = json.loads(value)
        return parsed if isinstance(parsed, dict) else None
    except json.JSONDecodeError:
        pass

    start = value.find("{")
    end = value.rfind("}")

    if start >= 0 and end > start:
        try:
            parsed = json.loads(value[start:end + 1])
            return parsed if isinstance(parsed, dict) else None
        except json.JSONDecodeError:
            return None

    return None


def parse_marker_response(text: str) -> ValidationOutput:
    value = strip_thinking(text)

    marker_pattern = re.compile(
        r"^\s*(DECISION|REASON|STATEMENT|UNIT|CATEGORY|TYPE|END)\s*:\s*(.*?)\s*$",
        flags=re.I | re.M,
    )

    fields: dict[str, str] = {}

    for match in marker_pattern.finditer(value):
        marker = match.group(1).upper()
        if marker == "UNIT":  # Legacy model-response marker.
            marker = "STATEMENT"
        fields[marker] = clean(match.group(2))

    if "DECISION" not in fields:
        raise ValueError(
            "No DECISION marker was found in the model response."
        )

    decision = canonical_decision(fields["DECISION"])
    reason = fields.get("REASON", "")

    if not reason:
        raise ValueError("No REASON marker was found.")

    if decision == "Exclude":
        return ValidationOutput(
            qwen3_validation="Not valid",
            reason=reason,
            final_decision="Exclude",
            final_re_statement="",
            final_re_category="Not RE-related",
            final_main_requirement_type="Not applicable",
        )

    statement = fields.get("STATEMENT", "")
    category = fields.get("CATEGORY", "")
    main_type = fields.get("TYPE", "")

    if not statement:
        raise ValueError("No STATEMENT marker was found.")

    return ValidationOutput(
        qwen3_validation=(
            "Valid" if decision == "Keep" else "Not valid"
        ),
        reason=reason,
        final_decision=decision,
        final_re_statement=statement,
        final_re_category=canonical_category(category),
        final_main_requirement_type=canonical_type(main_type),
    )


def parse_pipe_response(text: str) -> ValidationOutput:
    value = strip_thinking(text)

    lines = [line.strip() for line in value.splitlines() if line.strip()]
    line = next(
        (
            item for item in reversed(lines)
            if item.upper().startswith(
                ("KEEP ||", "CORRECT ||", "EXCLUDE ||")
            )
        ),
        "",
    )

    if not line:
        raise ValueError("No supported pipe-delimited line was found.")

    parts = [part.strip() for part in line.split("||")]

    if len(parts) < 5:
        raise ValueError("Pipe-delimited response has fewer than five fields.")

    decision = canonical_decision(parts[0])
    reason = parts[1]

    if decision == "Exclude":
        return ValidationOutput(
            qwen3_validation="Not valid",
            reason=reason,
            final_decision="Exclude",
            final_re_statement="",
            final_re_category="Not RE-related",
            final_main_requirement_type="Not applicable",
        )

    return ValidationOutput(
        qwen3_validation=(
            "Valid" if decision == "Keep" else "Not valid"
        ),
        reason=reason,
        final_decision=decision,
        final_re_statement=parts[2],
        final_re_category=canonical_category(parts[3]),
        final_main_requirement_type=canonical_type(parts[4]),
    )


def parse_json_response(text: str) -> ValidationOutput:
    data = extract_json_object(text)

    if not data:
        raise ValueError("No valid JSON object was found.")

    lowered = {
        norm(key).replace(" ", "_"): value
        for key, value in data.items()
    }

    decision_value = (
        lowered.get("decision")
        or lowered.get("final_decision")
        or lowered.get("validation")
        or lowered.get("qwen3_validation")
    )

    decision = canonical_decision(decision_value)
    reason = clean(
        lowered.get("reason")
        or lowered.get("explanation")
        or lowered.get("rationale")
    )

    if not reason:
        raise ValueError("JSON response has no reason.")

    if decision == "Exclude":
        return ValidationOutput(
            qwen3_validation="Not valid",
            reason=reason,
            final_decision="Exclude",
            final_re_statement="",
            final_re_category="Not RE-related",
            final_main_requirement_type="Not applicable",
        )

    statement = clean(
        lowered.get("statement")
        or lowered.get("final_re_statement")
        or lowered.get("corrected_re_statement")
        # Legacy JSON keys retained for older model responses.
        or lowered.get("unit")
        or lowered.get("final_re_unit")
        or lowered.get("corrected_re_unit")
    )
    category = (
        lowered.get("category")
        or lowered.get("final_re_category")
    )
    main_type = (
        lowered.get("type")
        or lowered.get("final_main_requirement_type")
        or lowered.get("main_requirement_type")
    )

    return ValidationOutput(
        qwen3_validation=(
            "Valid" if decision == "Keep" else "Not valid"
        ),
        reason=reason,
        final_decision=decision,
        final_re_statement=statement,
        final_re_category=canonical_category(category),
        final_main_requirement_type=canonical_type(main_type),
    )


def parse_any_response(text: str) -> ValidationOutput:
    errors: list[str] = []

    for parser in (
        parse_marker_response,
        parse_pipe_response,
        parse_json_response,
    ):
        try:
            return parser(text)
        except Exception as exc:
            errors.append(f"{parser.__name__}: {exc}")

    raise ValueError(" | ".join(errors))


def post_ollama(
    host: str,
    payload: dict[str, Any],
    timeout: int,
) -> dict[str, Any]:
    url = host.rstrip("/") + "/api/chat"
    body = json.dumps(payload).encode("utf-8")

    request = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    try:
        with urllib.request.urlopen(
            request,
            timeout=timeout,
        ) as response:
            raw = response.read().decode("utf-8")
            parsed = json.loads(raw)

            if not isinstance(parsed, dict):
                raise RuntimeError(
                    "Ollama returned a non-object JSON response."
                )

            return parsed

    except urllib.error.HTTPError as exc:
        error_body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(
            f"Ollama HTTP {exc.code}: {error_body}"
        ) from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(
            f"Cannot connect to local Ollama at {url}: {exc}"
        ) from exc


def response_candidates(api_response: dict[str, Any]) -> list[str]:
    message = api_response.get("message", {})
    candidates: list[str] = []

    if isinstance(message, dict):
        content = clean(message.get("content"))
        thinking = clean(message.get("thinking"))

        if content:
            candidates.append(content)
        if thinking and thinking not in candidates:
            candidates.append(thinking)

    top_response = clean(api_response.get("response"))

    if top_response and top_response not in candidates:
        candidates.append(top_response)

    return candidates


def append_raw_failure(
    error_log: Path,
    row: int,
    attempt: int,
    payload: dict[str, Any],
    api_response: dict[str, Any] | None,
    error: Exception,
) -> None:
    entry = {
        "excel_row": row,
        "attempt": attempt,
        "error": str(error),
        "request_model": payload.get("model"),
        "raw_response": api_response,
    }

    with error_log.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(entry, ensure_ascii=False) + "\n")


def call_qwen3(
    host: str,
    model: str,
    prompt: str,
    num_ctx: int,
    max_retries: int,
    timeout: int,
    excel_row: int,
    error_log: Path,
) -> ValidationOutput:
    last_error: Exception | None = None

    for attempt in range(1, max(max_retries, 1) + 1):
        payload: dict[str, Any] = {
            "model": model,
            "messages": [
                {"role": "user", "content": prompt}
            ],
            "stream": False,
            "think": False,
            "keep_alive": "30m",
            "options": {
                "temperature": 0.0 if attempt == 1 else 0.1,
                "seed": 1600 + attempt,
                "num_ctx": num_ctx,
                "num_predict": 700,
                "top_p": 0.9,
                "repeat_penalty": 1.05,
            },
        }

        api_response: dict[str, Any] | None = None

        try:
            try:
                api_response = post_ollama(host, payload, timeout)
            except RuntimeError as exc:
                message = str(exc).lower()

                if (
                    "think" in message
                    and (
                        "unknown" in message
                        or "unsupported" in message
                        or "invalid" in message
                    )
                ):
                    payload.pop("think", None)
                    api_response = post_ollama(host, payload, timeout)
                else:
                    raise

            candidates = response_candidates(api_response)

            if not candidates:
                raise ValueError(
                    "Ollama response has no content, thinking, or response text."
                )

            parse_errors: list[str] = []

            for candidate in candidates:
                try:
                    return parse_any_response(candidate)
                except Exception as exc:
                    parse_errors.append(str(exc))

            raise ValueError(" || ".join(parse_errors))

        except Exception as exc:
            last_error = exc
            append_raw_failure(
                error_log=error_log,
                row=excel_row,
                attempt=attempt,
                payload=payload,
                api_response=api_response,
                error=exc,
            )

        if attempt < max(max_retries, 1):
            time.sleep(min(attempt * 2, 5))

    raise RuntimeError(
        f"Qwen3 failed for Excel row {excel_row} after "
        f"{max(max_retries, 1)} attempts. "
        f"Raw responses were saved to {error_log.name}. "
        f"Last error: {last_error}"
    )


def normalize_result(
    result: ValidationOutput,
    record: dict[str, str],
) -> ValidationOutput:
    """
    Preserve submitted DeepSeek fields when Qwen3 accepts the classification.
    This prevents harmless paraphrasing from appearing as a correction.
    """
    if result.final_decision == "Keep":
        result.qwen3_validation = "Valid"
        result.final_re_statement = record.get("extracted_statement", "").strip()
        result.final_re_category = record.get("category", "").strip()
        result.final_main_requirement_type = record.get(
            "main_type", ""
        ).strip()
    else:
        result.qwen3_validation = "Not valid"

    return result


def format_final(result: ValidationOutput) -> str:
    if result.final_decision == "Exclude":
        return "Decision: Exclude\nFinal result: Not RE-related"

    decision = (
        "Keep DeepSeek classification"
        if result.final_decision == "Keep"
        else "Correct DeepSeek classification"
    )

    return (
        f"Decision: {decision}\n"
        f"Extracted Requirement Statement: {result.final_re_statement.strip()}\n"
        f"RE Category: {result.final_re_category}\n"
        f"Main Requirement Type: "
        f"{result.final_main_requirement_type}"
    )


def row_complete(
    ws,
    row: int,
    validation_col: int,
    reason_col: int,
    final_col: int,
) -> bool:
    return all(
        clean(ws.cell(row, col).value)
        for col in (validation_col, reason_col, final_col)
    )


def save_safely(wb, output_path: Path) -> None:
    temporary = output_path.with_suffix(
        output_path.suffix + ".tmp.xlsx"
    )
    wb.save(temporary)
    os.replace(temporary, output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Validate DeepSeek classifications using local Ollama "
            "qwen3:30b through the REST API."
        )
    )
    parser.add_argument(
        "--input",
        default="RE_Classification_DeepSeek_Output.xlsx",
    )
    parser.add_argument(
        "--output",
        default="RE_Classification_DeepSeek_Qwen3_Validated_V5.xlsx",
    )
    parser.add_argument("--model", default="qwen3:30b")
    parser.add_argument(
        "--host",
        default="http://127.0.0.1:11434",
    )
    parser.add_argument("--sheet", default=None)
    parser.add_argument("--num-ctx", type=int, default=4096)
    parser.add_argument("--max-retries", type=int, default=3)
    parser.add_argument("--checkpoint-every", type=int, default=5)
    parser.add_argument("--timeout", type=int, default=1800)
    parser.add_argument("--limit", type=int, default=None)
    parser.add_argument("--overwrite", action="store_true")
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
    )

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve()
    error_log = output_path.with_suffix(".raw_failures.jsonl")

    if not input_path.exists():
        raise FileNotFoundError(f"Input not found: {input_path}")

    if input_path == output_path:
        raise ValueError("Input and output files must be different.")

    output_path.parent.mkdir(parents=True, exist_ok=True)

    if not output_path.exists():
        shutil.copy2(input_path, output_path)

    wb = load_workbook(output_path)

    if args.sheet:
        if args.sheet not in wb.sheetnames:
            raise KeyError(
                f"Sheet {args.sheet!r} not found. "
                f"Available sheets: {wb.sheetnames}"
            )
        ws = wb[args.sheet]
    elif "Classified Reviews" in wb.sheetnames:
        ws = wb["Classified Reviews"]
    else:
        ws = wb[wb.sheetnames[0]]

    columns = map_headers(ws)
    validation_col = find_or_add_header(ws, VALIDATION_HEADER)
    reason_col = find_or_add_header(ws, REASON_HEADER)
    final_col = find_or_add_header(ws, FINAL_HEADER)

    pending_rows: list[int] = []

    for row in range(2, ws.max_row + 1):
        record = build_record(ws, row, columns)

        if not eligible(record):
            continue

        if args.overwrite or not row_complete(
            ws,
            row,
            validation_col,
            reason_col,
            final_col,
        ):
            pending_rows.append(row)

    if args.limit is not None:
        pending_rows = pending_rows[:max(args.limit, 0)]

    print(f"Input: {input_path.name}")
    print(f"Output: {output_path.name}")
    print(f"Sheet: {ws.title}")
    print(f"Model: {args.model}")
    print(f"Pending rows: {len(pending_rows)}")

    if not pending_rows:
        print("No pending rows were found.")
        return 0

    completed_since_save = 0

    try:
        for row in tqdm(
            pending_rows,
            desc="Qwen3 V5 validation",
            statement="row",
        ):
            record = build_record(ws, row, columns)

            result = call_qwen3(
                host=args.host,
                model=args.model,
                prompt=build_prompt(record, row),
                num_ctx=args.num_ctx,
                max_retries=args.max_retries,
                timeout=args.timeout,
                excel_row=row,
                error_log=error_log,
            )

            result = normalize_result(result, record)

            ws.cell(
                row,
                validation_col,
                result.qwen3_validation,
            )
            ws.cell(
                row,
                reason_col,
                result.reason.strip(),
            )
            ws.cell(
                row,
                final_col,
                format_final(result),
            )

            for col in (
                validation_col,
                reason_col,
                final_col,
            ):
                ws.cell(row, col).alignment = Alignment(
                    wrap_text=True,
                    vertical="top",
                )

            completed_since_save += 1

            if completed_since_save >= max(
                args.checkpoint_every,
                1,
            ):
                save_safely(wb, output_path)
                completed_since_save = 0

    except KeyboardInterrupt:
        save_safely(wb, output_path)
        print("\nInterrupted safely. Completed progress was saved.")
        return 130
    except Exception as exc:
        save_safely(wb, output_path)
        print("\nVALIDATION STOPPED — no fake Not-valid result was written.")
        print(str(exc))
        print(
            f"Inspect raw local Ollama output in: {error_log}"
        )
        return 2

    save_safely(wb, output_path)

    incomplete: list[int] = []
    valid_count = 0
    not_valid_count = 0

    for row in range(2, ws.max_row + 1):
        record = build_record(ws, row, columns)

        if eligible(record) and not row_complete(
            ws,
            row,
            validation_col,
            reason_col,
            final_col,
        ):
            incomplete.append(row)

        value = clean(ws.cell(row, validation_col).value)

        if value == "Valid":
            valid_count += 1
        elif value == "Not valid":
            not_valid_count += 1

    print("\nValidation completed.")
    print(f"Valid: {valid_count}")
    print(f"Not valid: {not_valid_count}")
    print(f"Output: {output_path}")

    if incomplete:
        print(f"ERROR: {len(incomplete)} eligible rows are incomplete.")
        print("First incomplete Excel rows:", incomplete[:30])
        return 2

    print(
        "Completeness check passed: "
        "no eligible validation row is blank."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
