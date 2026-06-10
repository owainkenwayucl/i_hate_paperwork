#!/usr/bin/env python3
"""Fill the LBC form using OpenAI to generate content from a project description.

Usage:
    python -m autofil.fill form-structure.json --description "Build a student housing system"
    python -m autofil.fill form-structure.json --description "..." --plan "longer plan here"
    python -m autofil.fill form-structure.json --plan "$(cat plan.md)"
"""

from __future__ import annotations

import configparser
import json
import re
import shutil
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt
from openai import OpenAI
from tqdm import tqdm

from autofil.schema import FormStructure

# ---------------------------------------------------------------------------
# OpenAI helpers
# ---------------------------------------------------------------------------


def load_config(config_path: str = "config.ini") -> dict:
    """Load OpenAI config from INI file."""
    cp = configparser.ConfigParser()
    cp.read(config_path)
    return {
        "api_key": cp.get("openai", "api_key"),
        "endpoint": cp.get("openai", "endpoint"),
        "model": cp.get("openai", "model"),
    }


def init_client(cfg: dict) -> OpenAI:
    """Create an OpenAI client from config."""
    return OpenAI(
        api_key=cfg["api_key"],
        base_url=cfg["endpoint"],
    )


def chat_completion(client: OpenAI, model: str, system: str, user: str,
                    max_tokens: int = 4096, retries: int = 2) -> str:
    """Call the OpenAI-compatible chat endpoint with retries."""
    for attempt in range(retries + 1):
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": system},
                    {"role": "user", "content": user},
                ],
                max_tokens=max_tokens,
                temperature=0.7,
            )
            content = resp.choices[0].message.content or ""
            result = content.strip()
            if result:
                return result
            if attempt < retries:
                continue  # retry on empty response
            return result
        except Exception:
            if attempt < retries:
                continue
            raise
    return ""


def parse_json_response(text: str) -> dict:
    """Extract a JSON object from model output (may include markdown fences)."""
    # Try fenced code block first
    m = re.search(r"```(?:json)?\s*\n(.*?)\n```", text, re.DOTALL)
    if m:
        text = m.group(1)
    return json.loads(text)


# ---------------------------------------------------------------------------
# Field grouping
# ---------------------------------------------------------------------------

# Group fields by their table_index so we can batch-prompt per table
def group_fields_by_table(fields: list) -> dict[int, list]:
    """Group fields by table index, preserving order."""
    groups: dict[int, list] = {}
    for f in fields:
        groups.setdefault(f.table_index, []).append(f)
    return groups


# ---------------------------------------------------------------------------
# AI generation
# ---------------------------------------------------------------------------

PLAN_SYSTEM = (
    "You are an expert at creating detailed project plans for university IT "
    "initiatives. Given a high-level project description, expand it into a "
    "comprehensive plan. Include: implementation approach, people/process/technology "
    "considerations, benefits (cashable and non-cashable), risks and mitigations, "
    "costs (implementation and ongoing), and resource impact. "
    "Keep it concise but thorough. Use UK English."
)

FIELD_FILL_SYSTEM = (
    "You are filling out a Lean Business Case (LBC) Part A form for a UCL IT initiative. "
    "Fill in each field based on the project description and plan below. "
    "Return ONLY a valid JSON object mapping field_ids to their values. "
    "For yes_no fields, use exactly \"Yes\" or \"No\". "
    "For monetary fields, enter a number (in thousands of GBP). "
    "For text fields, write concise relevant content. "
    "For date fields, use DD Month YYYY format. "
    "Every field_id in the prompt MUST have a value in the JSON. "
    "Do not skip any fields. Do not include any text outside the JSON."
)


def generate_plan(client: OpenAI, model: str, description: str) -> str:
    """Expand a brief description into a detailed project plan."""
    prompt = (
        f"Project description: {description}\n\n"
        "Expand this into a detailed project plan covering all aspects needed "
        "for a university IT Lean Business Case."
    )
    return chat_completion(client, model, PLAN_SYSTEM, prompt, max_tokens=4096)


def build_field_prompt(fields: list, project_description: str,
                       project_plan: str) -> str:
    """Build the user prompt for filling a group of fields."""
    lines = [
        f"Project Description: {project_description}",
        f"Project Plan: {project_plan}",
        "",
        "Fill these fields. Return ONLY a JSON object: {\"field_id\": value, ...}",
        "",
    ]
    for f in fields:
        type_hint = ""
        if f.field_type == "yes_no":
            type_hint = " [Yes|No]"
        elif f.field_type == "monetary":
            type_hint = " [number in GBP-k]"
        elif f.field_type == "date":
            type_hint = " [DD Month YYYY]"

        label_text = getattr(f, "label", "") or ""
        instruction_text = getattr(f, "instruction", "") or ""

        # Compact format: field_id:hint [label] [instruction truncated]
        compact = f'  "{f.field_id}":{type_hint}'
        if label_text:
            compact += f' ({label_text[:50]})'
        if instruction_text and label_text:
            compact += f' [{instruction_text[:50]}]'
        lines.append(compact)
        lines.append("")

    return "\n".join(lines)


def fill_fields_grouped(client: OpenAI, model: str, form: FormStructure,
                        description: str, plan: str) -> dict[str, str]:
    """Fill all editable fields, chunked per table for API size limits."""
    fields = form.editable_fields()
    table_groups = group_fields_by_table(fields)
    filled: dict[str, str] = {}
    CHUNK_SIZE = 15  # max fields per API call

    for t_idx in tqdm(sorted(table_groups), desc="Filling fields"):
        group = table_groups[t_idx]
        # Skip purely label/header tables
        text_fields = [f for f in group if f.field_type not in ("label", "table_header", "section_header")]
        if not text_fields:
            continue

        # Split into chunks to avoid truncating long API responses
        # Use smaller chunks for large tables to avoid empty API responses
        table_size = len(text_fields)
        effective_chunk = min(CHUNK_SIZE, 8) if table_size > 30 else CHUNK_SIZE
        for i in range(0, len(text_fields), effective_chunk):
            chunk = text_fields[i:i + effective_chunk]
            prompt = build_field_prompt(chunk, description, plan)
            try:
                response = chat_completion(
                    client, model, FIELD_FILL_SYSTEM,
                    prompt, max_tokens=4096,
                )
                if not response:
                    raise ValueError("empty response")
                result = parse_json_response(response)
                # Verify all fields are present
                result_fields = set(result.keys())
                chunk_fields = {f.field_id for f in chunk}
                missing = chunk_fields - result_fields
                if missing:
                    print(f"\n  Warning: Missing {len(missing)} fields in table {t_idx} chunk {i//effective_chunk}")
                for fid, value in result.items():
                    filled[fid] = str(value)
            except Exception as e:
                # On failure, fill with placeholder
                for f in chunk:
                    filled[f.field_id] = f"[FILL: {f.label or f.field_id}]"
                print(f"\n  Warning: Failed to fill table {t_idx} chunk {i//effective_chunk}: {e}")

    return filled


# ---------------------------------------------------------------------------
# Writing back to docx
# ---------------------------------------------------------------------------


def copy_and_fill(form: FormStructure, filled: dict[str, str],
                  docx_path: str, output_path: str) -> None:
    """Copy the original docx and fill fields with generated content."""
    # Copy original to preserve formatting
    shutil.copy2(docx_path, output_path)
    doc = Document(output_path)

    # Build a lookup from field_id -> (table_index, row, col, col_span)
    fill_targets: dict[str, tuple] = {}
    for table in form.tables:
        for field in table.cells:
            if field.field_type not in ("label", "table_header", "section_header"):
                fill_targets[field.field_id] = (
                    table.table_index, field.row, field.col, field.col_span
                )

    # Track which cells we've already written to (in case multiple field_ids map to same cell)
    written = set()

    for field in tqdm(form.editable_fields(), desc="Writing to docx"):
        fid = field.field_id
        if fid not in fill_targets:
            continue
        if fid in written:
            continue

        table_idx, row, col, col_span = fill_targets[fid]
        value = filled.get(fid, "")
        if not value:
            continue

        # Find the table (doc.tables is 0-indexed matching our table_index)
        if table_idx < 0 or table_idx >= len(doc.tables):
            continue
        table = doc.tables[table_idx]
        if row < 0 or row >= len(table.rows):
            continue
        try:
            cell = table.cell(row, col)
        except IndexError:
            # Cell index out of bounds — skip
            continue

        # Clear existing paragraphs
        for para in cell.paragraphs:
            para.clear()

        # Insert new text, preserving formatting from original cell
        if cell.paragraphs:
            ref_para = cell.paragraphs[0]
            ref_runs = ref_para.runs
            if ref_runs:
                ref_run = ref_runs[0]
                run = ref_para.add_run(value)
                if ref_run.font:
                    run.font.name = ref_run.font.name
                    run.font.size = ref_run.font.size
                else:
                    run.font.size = Pt(10)
            else:
                run = ref_para.add_run(value)
                run.font.size = Pt(10)
        else:
            p = cell.paragraphs[0]
            run = p.add_run(value)
            run.font.size = Pt(10)

        written.add(fid)

    doc.save(output_path)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main():
    import argparse

    parser = argparse.ArgumentParser(description="Fill an LBC form with AI-generated content")
    parser.add_argument("structure_path", help="Path to form-structure.json")
    parser.add_argument("--description", "-d", help="High-level project description")
    parser.add_argument("--plan", "-p", help="Detailed project plan (overrides --description)")
    parser.add_argument("--output", "-o", help="Output docx path (default: filled_<input>)")
    parser.add_argument("--config", "-c", default="config.ini", help="Config file path")
    args = parser.parse_args()

    # Load form structure
    if not Path(args.structure_path).exists():
        print(f"Error: file not found: {args.structure_path}", file=sys.stderr)
        sys.exit(1)
    form = FormStructure.load(args.structure_path)

    # Validate args
    if not args.description and not args.plan:
        print("Error: --description or --plan is required", file=sys.stderr)
        sys.exit(1)

    # Load OpenAI config
    cfg = load_config(args.config)
    client = init_client(cfg)
    model = cfg["model"]

    # Generate or use provided plan
    if args.plan:
        plan = args.plan
        description = args.description or plan[:200]
    else:
        description = args.description
        print("Step 1: Generating detailed project plan...")
        plan = generate_plan(client, model, description)

    # Fill fields
    print("Step 2: Filling form fields...")
    filled = fill_fields_grouped(client, model, form, description, plan)

    # Save processed.json
    processed_path = str(Path(args.structure_path).stem) + "-processed.json"
    processed = {
        "schema_version": form.schema_version,
        "form_name": form.form_name,
        "project_description": description,
        "fields": {fid: value for fid, value in filled.items()},
    }
    with open(processed_path, "w") as f:
        json.dump(processed, f, indent=2)
    print(f"  Saved: {processed_path}")

    # Generate output docx
    output_path = args.output or str(Path(args.structure_path).stem) + "-filled.docx"
    # Use original docx path from form_name
    original_docx = Path("forms") / form.form_name
    if not original_docx.exists():
        # Try parent directory
        original_docx = Path(form.form_name)
    if not original_docx.exists():
        print(f"Warning: original docx not found at {original_docx}", file=sys.stderr)
        return

    print(f"Step 3: Writing filled document to {output_path}...")
    copy_and_fill(form, filled, str(original_docx), output_path)
    print("Done!")


if __name__ == "__main__":
    main()
