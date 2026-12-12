#!/usr/bin/env python3
"""
Regenerate clean Functional and Non-Functional user stories using local
DeepSeek through Ollama.

V2 removes premature stop sequences, provides enough output tokens for a
reasoning model, and extracts only the final canonical story.

This version prevents the contamination observed in the earlier generation:
- no placeholders;
- no copied format instructions;
- no meta-commentary;
- no model reasoning;
- no multiple stories in one cell;
- no incomplete role-goal-benefit structure.

Only these two columns are populated:
    Generated User Story
    Generation Model

Functional and Non-Functional RE statements use separate prompts but remain in the
same original worksheet.

Default model:
    deepseek-r1:32b

No online API or API key is used.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import time
import urllib.error
import urllib.request
from copy import copy
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from tqdm import tqdm


STORY_HEADER = "Generated User Story"
MODEL_HEADER = "Generation Model"

COLUMN_ALIASES = {
    "app_name": [
        "App Name", "Application", "App",
    ],
    "extracted_statement": [
        "Extracted Requirement Statement",
        "Proposed Extracted Requirement Statement",
        "RE Statement",
        "RE Unit",  # Legacy input-column alias for older workbooks.
        "Extracted Requirement",
    ],
    "category": [
        "Requirement Engineering RE Category",
        "RE Category",
        "Requirement Category",
    ],
    "main_type": [
        "Main Requirement Engineering RE Type",
        "Main Requirement Type",
        "Main RE Type",
        "Requirement Type",
    ],
    "validation": [
        "Qwen3 Validation (Valid/Not valid)",
        "Validation (Valid/Not valid)",
        "Qwen3 Validation",
    ],
}


FUNCTIONAL_INSTRUCTIONS = r"""
You are a senior Requirements Engineer.

Create exactly one clean FUNCTIONAL user story from the supplied validated
atomic RE statement.

The sentence must:
- start with "As an app user,";
- contain the exact phrase "I want";
- contain the exact phrase "so that";
- express one functional capability or corrected system behavior;
- remain faithful to only the supplied RE statement;
- be concise, atomic, implementation-neutral, and testable.

When the RE statement describes a failed function, express the positive behavior
that should work correctly.

When the RE statement describes a requested feature, express that capability.

Use "app user" as the role.

Do not include:
- placeholders or angle brackets;
- instructions or format descriptions;
- analysis, reasoning, explanations, or commentary;
- headings, labels, bullets, numbering, or quotation marks;
- another issue from the source review;
- unsupported functionality, actors, causes, platforms, or outcomes.
""".strip()


NON_FUNCTIONAL_INSTRUCTIONS = r"""
You are a senior Requirements Engineer.

Create exactly one clean NON-FUNCTIONAL user story from the supplied validated
atomic RE statement.

The sentence must:
- start with "As an app user,";
- contain the exact phrase "I want";
- contain the exact phrase "so that";
- preserve the supplied quality category;
- express the quality concern as a positive expectation;
- remain faithful to only the supplied RE statement;
- be concise, atomic, implementation-neutral, and testable.

Use "app user" as the role.

Do not include:
- placeholders or angle brackets;
- instructions or format descriptions;
- analysis, reasoning, explanations, or commentary;
- headings, labels, bullets, numbering, or quotation marks;
- another issue from the source review;
- invented thresholds, devices, platforms, attacks, harms, or solutions;
- an unrelated functional feature.

Quality guidance:
- Usability: clear, accessible, understandable, and easy to operate.
- Reliability/Availability: stable, dependable, available, and crash-free.
- Performance: responsive, fast, and efficient.
- Privacy: request or access only necessary personal information.
- Security: prevent unauthorized access and protect accounts or data.
- Compatibility/Portability: operate correctly in the stated environment.
- Maintainability: remain supportable and consistently updatable.
- Scalability: continue operating effectively as usage grows.
""".strip()


OUTPUT_INSTRUCTION = r"""
Return only the final user-story sentence between these two markers:

STORY_BEGIN
final sentence
STORY_END

Do not write anything before STORY_BEGIN or after STORY_END.
Do not copy the words "final sentence".
""".strip()


FORBIDDEN_MARKERS = (
    "<user role>",
    "<goal>",
    "<benefit>",
    "<one functional goal>",
    "<one user benefit>",
    "using the format",
    "using the specified format",
    "the user role here",
    "the goal is",
    "the benefit is",
    "i'll use",
    "i will use",
    "i need to",
    "first, i'll",
    "first, i will",
    "since the user",
    "the user didn't specify",
    "the user did not specify",
    "as a user story",
    "as a feature request",
    "the requested format",
    "here is",
    "here's",
    "analysis:",
    "reasoning:",
    "story_begin",
    "story_end",
    "final sentence",
)


def clean(value: Any) -> str:
    return "" if value is None else str(value).strip()


def norm(value: Any) -> str:
    return " ".join(clean(value).lower().split())


def compact(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", norm(value))


def header_map(ws) -> dict[str, int]:
    return {
        norm(ws.cell(1, col).value): col
        for col in range(1, ws.max_column + 1)
        if clean(ws.cell(1, col).value)
    }


def resolve_column(
    mapping: dict[str, int],
    aliases: list[str],
    required: bool = True,
) -> int | None:
    for alias in aliases:
        key = norm(alias)
        if key in mapping:
            return mapping[key]

    compact_mapping = {
        compact(header): col
        for header, col in mapping.items()
    }

    for alias in aliases:
        key = compact(alias)
        if key in compact_mapping:
            return compact_mapping[key]

    if required:
        raise KeyError(
            "Could not find any of these columns: "
            + ", ".join(aliases)
        )

    return None


def find_data_sheet(workbook):
    for ws in workbook.worksheets:
        mapping = header_map(ws)

        statement_col = resolve_column(
            mapping,
            COLUMN_ALIASES["extracted_statement"],
            required=False,
        )
        type_col = resolve_column(
            mapping,
            COLUMN_ALIASES["main_type"],
            required=False,
        )

        if statement_col and type_col:
            return ws

    raise KeyError(
        "No worksheet contains Extracted Requirement Statement and "
        "Main Requirement Type columns."
    )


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


def request_json(
    url: str,
    payload: dict[str, Any] | None = None,
    timeout: int = 1800,
) -> dict[str, Any]:
    data = None
    method = "GET"

    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        method = "POST"

    request = urllib.request.Request(
        url,
        data=data,
        headers={"Content-Type": "application/json"},
        method=method,
    )

    try:
        with urllib.request.urlopen(
            request,
            timeout=timeout,
        ) as response:
            parsed = json.loads(
                response.read().decode("utf-8")
            )

            if not isinstance(parsed, dict):
                raise RuntimeError(
                    "Ollama returned a non-object response."
                )

            return parsed

    except urllib.error.HTTPError as exc:
        body = exc.read().decode(
            "utf-8",
            errors="replace",
        )
        raise RuntimeError(
            f"Ollama HTTP {exc.code}: {body}"
        ) from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(
            f"Cannot connect to local Ollama at {url}: {exc}"
        ) from exc


def exact_model_name(host: str, requested_model: str) -> str:
    response = request_json(
        host.rstrip("/") + "/api/tags",
        timeout=30,
    )

    models = [
        clean(item.get("name"))
        for item in response.get("models", [])
        if isinstance(item, dict)
    ]

    if requested_model in models:
        return requested_model

    base_matches = [
        model
        for model in models
        if model.split(":")[0]
        == requested_model.split(":")[0]
    ]

    if len(base_matches) == 1:
        return base_matches[0]

    raise RuntimeError(
        f"Model {requested_model!r} is not installed.\n"
        f"Installed models: {', '.join(models)}"
    )


def response_candidates(response: dict[str, Any]) -> list[str]:
    candidates: list[str] = []
    message = response.get("message", {})

    if isinstance(message, dict):
        for field in ("content", "thinking"):
            value = clean(message.get(field))
            if value and value not in candidates:
                candidates.append(value)

    top_response = clean(response.get("response"))

    if top_response and top_response not in candidates:
        candidates.append(top_response)

    return candidates


def strip_thinking(value: str) -> str:
    return re.sub(
        r"<think>.*?</think>",
        "",
        clean(value),
        flags=re.I | re.S,
    ).strip()


def normalize_story(value: str) -> str:
    story = strip_thinking(value)

    story = re.sub(
        r"^(?:[-*•]\s*|\d+[.)]\s*)",
        "",
        story.strip(),
    )
    story = re.sub(
        r"^(?:generated\s+)?(?:user\s*story|story)\s*:\s*",
        "",
        story,
        flags=re.I,
    ).strip()

    replacements = {
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u00a0": " ",
    }

    for old, new in replacements.items():
        story = story.replace(old, new)

    story = " ".join(story.split())
    story = story.strip("`\"' ")

    if story and story[-1] not in ".!?":
        story += "."

    return story


def extract_story(text: str) -> str:
    """
    Extract the final user story from:
    - STORY_BEGIN / STORY_END markers;
    - <story> tags;
    - a plain canonical story;
    - a story without an explicit role, which is repaired locally by adding
      the required app-user role.

    DeepSeek may include reasoning before the final answer. Only the final
    canonical story is written to Excel.
    """
    value = clean(text)

    # Remove explicit reasoning tags but retain any text returned separately
    # through Ollama's thinking field.
    without_tagged_thinking = re.sub(
        r"<think>.*?</think>",
        "",
        value,
        flags=re.I | re.S,
    ).strip()

    candidates: list[str] = []

    marked = re.findall(
        r"STORY_BEGIN\s*(.*?)\s*STORY_END",
        without_tagged_thinking,
        flags=re.I | re.S,
    )
    candidates.extend(marked)

    tagged = re.findall(
        r"<story>\s*(.*?)\s*</story>",
        without_tagged_thinking,
        flags=re.I | re.S,
    )
    candidates.extend(tagged)

    # Search all complete role-goal-benefit sentences. Prefer the last one,
    # because reasoning models often place the final answer at the end.
    direct_matches = re.findall(
        r"\bAs\s+(?:a|an)\s+.+?"
        r"\bI\s+want\b.+?"
        r"\bso\s+that\b.+?"
        r"(?=(?:\n|$|STORY_END|</story>|```))",
        without_tagged_thinking,
        flags=re.I | re.S,
    )
    candidates.extend(direct_matches)

    # Accept a goal-benefit sentence without a role and add the fixed role.
    goal_benefit_matches = re.findall(
        r"\bI\s+want\b.+?"
        r"\bso\s+that\b.+?"
        r"(?=(?:\n|$|STORY_END|</story>|```))",
        without_tagged_thinking,
        flags=re.I | re.S,
    )
    for item in goal_benefit_matches:
        candidates.append(
            "As an app user, " + item.strip()
        )

    errors: list[str] = []

    for candidate in reversed(candidates):
        try:
            return canonicalize_story(candidate)
        except Exception as exc:
            errors.append(str(exc))

    raise ValueError(
        "No complete user story was found."
        + (
            " Candidate errors: " + " || ".join(errors[-3:])
            if errors
            else ""
        )
    )


def canonicalize_story(value: str) -> str:
    story = normalize_story(value)
    parse_value = story.rstrip(".!? ").strip()

    # Accept any plausible role from the model, but standardize it to the
    # required neutral role: app user.
    match = re.match(
        r"^\s*As\s+(?:a|an)\s+.+?"
        r"\s*[,;:\-]?\s*"
        r"I\s+want\s+(.+?)"
        r"\s*[,;:\-]?\s*"
        r"so\s+that\s+(.+?)\s*$",
        parse_value,
        flags=re.I | re.S,
    )

    if not match:
        # Secondary form after a fixed role has been prepended.
        match = re.match(
            r"^\s*As\s+an?\s+app\s+user"
            r"\s*[,;:\-]?\s*"
            r"I\s+want\s+(.+?)"
            r"\s*[,;:\-]?\s*"
            r"so\s+that\s+(.+?)\s*$",
            parse_value,
            flags=re.I | re.S,
        )

    if not match:
        raise ValueError(
            "The candidate does not contain one recognizable goal "
            "and benefit."
        )

    goal = " ".join(match.group(1).split()).strip(" ,;:-.")
    benefit = " ".join(match.group(2).split()).strip(" ,;:-.")

    # Remove accidental trailing output markers or labels.
    goal = re.split(
        r"\s*(?:STORY_END|</story>|Analysis:|Reasoning:)\s*",
        goal,
        maxsplit=1,
        flags=re.I,
    )[0].strip(" ,;:-.")
    benefit = re.split(
        r"\s*(?:STORY_END|</story>|Analysis:|Reasoning:)\s*",
        benefit,
        maxsplit=1,
        flags=re.I,
    )[0].strip(" ,;:-.")

    if not goal or not benefit:
        raise ValueError(
            "The candidate contains an empty goal or benefit."
        )

    candidate = (
        f"As an app user, I want {goal}, "
        f"so that {benefit}."
    )

    validate_clean_story(candidate)
    return candidate


def validate_clean_story(story: str) -> None:
    value = normalize_story(story)
    lower = value.lower()

    problems: list[str] = []

    if any(marker in lower for marker in FORBIDDEN_MARKERS):
        problems.append(
            "placeholder, prompt text, or meta-commentary"
        )

    if "<" in value or ">" in value:
        problems.append("angle-bracket placeholder")

    if len(
        re.findall(
            r"\bAs\s+an?\s+app\s+user\b",
            value,
            flags=re.I,
        )
    ) != 1:
        problems.append(
            "missing or multiple app-user role clauses"
        )

    if len(
        re.findall(
            r"\bI\s+want\b",
            value,
            flags=re.I,
        )
    ) != 1:
        problems.append(
            "missing or multiple goal clauses"
        )

    if len(
        re.findall(
            r"\bso\s+that\b",
            value,
            flags=re.I,
        )
    ) != 1:
        problems.append(
            "missing or multiple benefit clauses"
        )

    if len(value.split()) < 12:
        problems.append("story is too short")

    if len(value.split()) > 70:
        problems.append("story is too long")

    if "\n" in value:
        problems.append("multiple-line output")

    if problems:
        raise ValueError(
            "Invalid generated story: "
            + "; ".join(problems)
        )


def build_prompt(
    requirement_type: str,
    extracted_statement: str,
    category: str,
    app_name: str,
    retry_number: int,
) -> str:
    instructions = (
        FUNCTIONAL_INSTRUCTIONS
        if requirement_type == "Functional"
        else NON_FUNCTIONAL_INSTRUCTIONS
    )

    if retry_number == 1:
        return f"""
/no_think

{instructions}

VALIDATED REQUIREMENT
Application: {app_name}
Extracted Requirement Statement: {extracted_statement}
RE Category: {category}
Main Requirement Type: {requirement_type}

Return one final sentence only.

STORY_BEGIN
As an app user, I want a specific goal supported by the requirement, so that a
specific user benefit is achieved.
STORY_END

Replace the example content with the actual requirement. Do not copy the
example words "a specific goal" or "a specific user benefit".
""".strip()

    if retry_number == 2:
        return f"""
/no_think

Convert this validated {requirement_type} requirement into exactly one clean
user story:

{extracted_statement}

Category: {category}

Return only one sentence beginning exactly with:
As an app user, I want

The same sentence must contain:
so that

Do not include analysis, labels, placeholders, instructions, or commentary.
""".strip()

    return f"""
/no_think

Write one sentence only for this requirement:

{extracted_statement}

Use exactly:
As an app user, I want [actual goal], so that [actual benefit].

Replace both bracketed parts with real content. Output no other text.
""".strip()


def append_failure(
    path: Path,
    excel_row: int,
    attempt: int,
    response: dict[str, Any] | None,
    error: Exception,
) -> None:
    record = {
        "excel_row": excel_row,
        "attempt": attempt,
        "error": str(error),
        "raw_response": response,
    }

    with path.open("a", encoding="utf-8") as handle:
        handle.write(
            json.dumps(record, ensure_ascii=False)
            + "\n"
        )


def generate_story(
    host: str,
    model: str,
    requirement_type: str,
    extracted_statement: str,
    category: str,
    app_name: str,
    num_ctx: int,
    max_retries: int,
    timeout: int,
    excel_row: int,
    raw_log: Path,
) -> str:
    last_error: Exception | None = None

    for attempt in range(1, max(max_retries, 1) + 1):
        prompt = build_prompt(
            requirement_type=requirement_type,
            extracted_statement=extracted_statement,
            category=category,
            app_name=app_name,
            retry_number=attempt,
        )

        payload: dict[str, Any] = {
            "model": model,
            "messages": [
                {"role": "user", "content": prompt}
            ],
            "stream": False,
            "think": False,
            "keep_alive": "30m",
            "options": {
                "temperature": 0.0,
                "seed": 5200 + attempt,
                "num_ctx": num_ctx,
                "num_predict": 1000,
                "top_p": 0.85,
                "repeat_penalty": 1.10,
            },
        }

        response: dict[str, Any] | None = None

        try:
            try:
                response = request_json(
                    host.rstrip("/") + "/api/chat",
                    payload=payload,
                    timeout=timeout,
                )
            except RuntimeError as exc:
                lower = str(exc).lower()

                if (
                    "think" in lower
                    and (
                        "unknown" in lower
                        or "unsupported" in lower
                        or "invalid" in lower
                    )
                ):
                    payload.pop("think", None)
                    response = request_json(
                        host.rstrip("/") + "/api/chat",
                        payload=payload,
                        timeout=timeout,
                    )
                else:
                    raise

            candidates = response_candidates(response)

            if not candidates:
                raise ValueError(
                    "Ollama returned no usable response text."
                )

            candidate_errors: list[str] = []

            for candidate in candidates:
                try:
                    story = extract_story(candidate)
                    validate_clean_story(story)
                    return story
                except Exception as exc:
                    candidate_errors.append(str(exc))

            raise ValueError(
                " || ".join(candidate_errors)
            )

        except Exception as exc:
            last_error = exc
            append_failure(
                path=raw_log,
                excel_row=excel_row,
                attempt=attempt,
                response=response,
                error=exc,
            )

        if attempt < max(max_retries, 1):
            time.sleep(min(attempt * 2, 5))

    raise RuntimeError(
        f"Clean DeepSeek generation failed for Excel row "
        f"{excel_row} after {max(max_retries, 1)} attempts. "
        f"No contaminated story was written. "
        f"Raw output: {raw_log.name}. "
        f"Last error: {last_error}"
    )


def save_safely(workbook, output_path: Path) -> None:
    temporary = output_path.with_suffix(
        output_path.suffix + ".tmp.xlsx"
    )
    workbook.save(temporary)
    os.replace(temporary, output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Regenerate clean Functional and Non-Functional "
            "user stories using local DeepSeek."
        )
    )

    parser.add_argument(
        "--input",
        default=(
            "500_Qwen3_Validated_DeepSeek_"
            "User_Story_Regeneration_Input.xlsx"
        ),
    )
    parser.add_argument(
        "--output",
        default=(
            "500_Qwen3_Validated_DeepSeek_"
            "User_Stories_Regenerated.xlsx"
        ),
    )
    parser.add_argument(
        "--model",
        default="deepseek-r1:32b",
    )
    parser.add_argument(
        "--host",
        default="http://127.0.0.1:11434",
    )
    parser.add_argument(
        "--num-ctx",
        type=int,
        default=3072,
    )
    parser.add_argument(
        "--max-retries",
        type=int,
        default=5,
    )
    parser.add_argument(
        "--checkpoint-every",
        type=int,
        default=5,
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=1800,
    )
    parser.add_argument(
        "--limit-functional",
        type=int,
        default=None,
    )
    parser.add_argument(
        "--limit-nonfunctional",
        type=int,
        default=None,
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help=(
            "Regenerate rows that already contain both output values."
        ),
    )

    return parser.parse_args()


def main() -> int:
    args = parse_args()

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve()
    raw_log = output_path.with_suffix(
        ".raw_failures.jsonl"
    )

    if not input_path.exists():
        raise FileNotFoundError(
            f"Input file not found: {input_path}"
        )

    if input_path == output_path:
        raise ValueError(
            "Input and output files must be different."
        )

    model = exact_model_name(
        args.host,
        args.model,
    )
    print(f"Local Ollama model: {model}")

    if not output_path.exists():
        shutil.copy2(input_path, output_path)

    workbook = load_workbook(output_path)
    ws = find_data_sheet(workbook)
    mapping = header_map(ws)

    app_col = resolve_column(
        mapping,
        COLUMN_ALIASES["app_name"],
        required=False,
    )
    statement_col = resolve_column(
        mapping,
        COLUMN_ALIASES["extracted_statement"],
    )
    category_col = resolve_column(
        mapping,
        COLUMN_ALIASES["category"],
    )
    type_col = resolve_column(
        mapping,
        COLUMN_ALIASES["main_type"],
    )
    validation_col = resolve_column(
        mapping,
        COLUMN_ALIASES["validation"],
        required=False,
    )

    story_col = find_or_add_header(
        ws,
        STORY_HEADER,
    )
    model_col = find_or_add_header(
        ws,
        MODEL_HEADER,
    )

    functional_rows: list[int] = []
    nonfunctional_rows: list[int] = []

    for row in range(2, ws.max_row + 1):
        validation = (
            clean(ws.cell(row, validation_col).value)
            if validation_col
            else "Valid"
        )

        if validation_col and norm(validation) != "valid":
            continue

        requirement_type = clean(
            ws.cell(row, type_col).value
        )

        if requirement_type not in {
            "Functional",
            "Non-Functional",
        }:
            continue

        complete = (
            clean(ws.cell(row, story_col).value)
            and clean(ws.cell(row, model_col).value)
        )

        if complete and not args.overwrite:
            continue

        if requirement_type == "Functional":
            functional_rows.append(row)
        else:
            nonfunctional_rows.append(row)

    if args.limit_functional is not None:
        functional_rows = functional_rows[
            :max(args.limit_functional, 0)
        ]

    if args.limit_nonfunctional is not None:
        nonfunctional_rows = nonfunctional_rows[
            :max(args.limit_nonfunctional, 0)
        ]

    print(f"Worksheet: {ws.title}")
    print(
        f"Functional pending rows: {len(functional_rows)}"
    )
    print(
        f"Non-Functional pending rows: "
        f"{len(nonfunctional_rows)}"
    )

    generated_in_run = 0
    since_save = 0

    try:
        for requirement_type, rows in (
            ("Functional", functional_rows),
            ("Non-Functional", nonfunctional_rows),
        ):
            for row in tqdm(
                rows,
                desc=f"{requirement_type} clean stories",
                unit="story",
            ):
                story = generate_story(
                    host=args.host,
                    model=model,
                    requirement_type=requirement_type,
                    extracted_statement=clean(
                        ws.cell(row, statement_col).value
                    ),
                    category=clean(
                        ws.cell(row, category_col).value
                    ),
                    app_name=(
                        clean(ws.cell(row, app_col).value)
                        if app_col
                        else ""
                    ),
                    num_ctx=args.num_ctx,
                    max_retries=args.max_retries,
                    timeout=args.timeout,
                    excel_row=row,
                    raw_log=raw_log,
                )

                ws.cell(row, story_col, story)
                ws.cell(
                    row,
                    model_col,
                    f"ollama:{model}",
                )

                ws.cell(
                    row,
                    story_col,
                ).alignment = Alignment(
                    vertical="top",
                    wrap_text=True,
                )
                ws.cell(
                    row,
                    model_col,
                ).alignment = Alignment(
                    vertical="top",
                    wrap_text=True,
                )

                generated_in_run += 1
                since_save += 1

                if since_save >= max(
                    args.checkpoint_every,
                    1,
                ):
                    save_safely(
                        workbook,
                        output_path,
                    )
                    since_save = 0

    except KeyboardInterrupt:
        save_safely(workbook, output_path)
        print(
            "\nInterrupted safely. Clean stories were saved."
        )
        return 130
    except Exception as exc:
        save_safely(workbook, output_path)
        print(
            "\nGENERATION STOPPED. "
            "No contaminated fallback story was written."
        )
        print(str(exc))
        print(f"Raw model-output log: {raw_log}")
        return 2

    save_safely(workbook, output_path)

    eligible = 0
    generated_total = 0
    invalid_rows: list[int] = []
    incomplete_rows: list[int] = []

    for row in range(2, ws.max_row + 1):
        validation = (
            clean(ws.cell(row, validation_col).value)
            if validation_col
            else "Valid"
        )
        requirement_type = clean(
            ws.cell(row, type_col).value
        )

        if (
            (not validation_col or norm(validation) == "valid")
            and requirement_type in {
                "Functional",
                "Non-Functional",
            }
        ):
            eligible += 1
            story = clean(
                ws.cell(row, story_col).value
            )
            model_value = clean(
                ws.cell(row, model_col).value
            )

            if story and model_value:
                try:
                    validate_clean_story(story)
                    generated_total += 1
                except Exception:
                    invalid_rows.append(row)
            else:
                incomplete_rows.append(row)

    print("\nClean user-story generation completed.")
    print(
        f"Generated in this run: {generated_in_run}"
    )
    print(
        f"Clean generated stories: "
        f"{generated_total}/{eligible}"
    )
    print(f"Output: {output_path}")

    if invalid_rows:
        print(
            "ERROR: Structurally contaminated stories remain in "
            f"Excel rows: {invalid_rows[:30]}"
        )
        return 2

    if incomplete_rows:
        print(
            "The workbook was saved. Run the same command again "
            "to continue pending rows."
        )
        print(
            "First pending Excel rows:",
            incomplete_rows[:20],
        )
    else:
        print(
            "Completeness check passed: all eligible RE statements "
            "have clean user stories with no placeholders or "
            "meta-commentary."
        )

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
