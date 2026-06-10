#!/usr/bin/env python3
"""Survey the LBC form document and produce form-structure.json.

Usage:
    python -m autofil.survey forms/2025-26_LBC_Part_A_v1.4.docx [--output form-structure.json]
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from tqdm import tqdm

from autofil.schema import FormStructure, FieldInfo, TableStructure

# Known section headers (text -> section key)
SECTION_PATTERNS = [
    (r"^Section 1\s*:", "scoping"),
    (r"^Section 1\.1\s+", "scoping"),
    (r"^Section 1\.2\s+", "strategic_outline"),
    (r"^Section 1\.3\s+", "outline_proposal"),
    (r"^Section 2\s*:", "planning"),
    (r"^Section 2\.1\s+", "financial"),
    (r"^Section 2\.2\s+", "benefits"),
    (r"^Section 2\.3\s+", "delivery"),
]

# Known header metadata fields in Table 0
HEADER_FIELDS = {
    "Change Portfolio:": "change_portfolio",
    "LBC Reference:": "lbc_reference",
    "Funding Source(s):": "funding_source",
    "LBC Author:": "lbc_author",
    "Type:": "lbc_type",
    "LBC Name:": "lbc_name",
    "LBC Sponsor:": "lbc_sponsor",
    "Last Revision Date:": "last_revision_date",
    "Delivered Solely By This Change Portfolio?:": "delivered_solely",
    'If "no" what other portfolio(s):': "other_portfolios",
    "Estimated Duration": "estimated_duration",
    "Start": "duration_start",
    "Finish": "duration_finish",
}

# Known label texts that indicate non-editable cells
LABEL_PATTERNS = [
    "Version History",
    "Part A Approval History",
    "Role",
    "Name",
    "Signature",
    "Date",
    "Options",
    "Total",
    "Approved In Prior Years",
    "Spent In Prior Years",
    "FY",
]


def get_cell_shading(cell) -> str | None:
    """Return the fill colour hex of a cell, or None."""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is not None:
        return shd.get(qn("w:fill"), "").upper()
    return None


def get_grid_span(cell) -> int:
    """Return the grid span of a cell (1 if not merged)."""
    tc_pr = cell._tc.get_or_add_tcPr()
    grid_span = tc_pr.find(qn("w:gridSpan"))
    if grid_span is not None:
        try:
            return int(grid_span.get(qn("w:val")))
        except (ValueError, AttributeError):
            pass
    return 1


def is_label_cell(text: str, shading: str | None) -> bool:
    """Determine if a cell is a static label (not to be filled)."""
    # Empty cell → not a label (it's an editable field)
    if not text:
        return False

    # Bracketed text → instruction / editable field
    if text.startswith("["):
        return False

    # Known label texts
    for pattern in LABEL_PATTERNS:
        if pattern in text:
            return True

    # Known header metadata labels
    if text in HEADER_FIELDS:
        return True

    # Grey-shaded cells are labels
    if shading and shading in ("F2F2F2", "EDEDED", "002060"):
        return True

    # Cells ending with ":" (field labels)
    if text.endswith(":"):
        return True

    # Single-word row headers in data tables
    single_words = {"Pay/Non-Pay", "Pay", "Non-Pay", "Type", "Option",
                    "Risks", "Dependencies", "Outcomes/Benefits",
                    "Indicative Cost To Implement", "Benefits Type",
                    "Organisational KPIs", "Description", "Benefit Owner",
                    "Baseline Information (Current State)", "When Will The Benefit Be Realised",
                    "By How Much Are We Aiming To Improve", "Measures of Success"}
    if text.strip() in single_words:
        return True

    return False


def classify_field_type(text: str, shading: str | None, label_text: str = "",
                        table_text: str = "") -> str:
    """Classify the field type for editable cells."""
    # Yes/no questions
    yes_no_keywords = ["yes/no", "yes / no", "can this", "do we need",
                       "is there any", "statutory", "regulatory"]
    lower_label = label_text.lower() if label_text else text.lower()
    for kw in yes_no_keywords:
        if kw in lower_label:
            return "yes_no"

    # Monetary values
    monetary_keywords = ["cost", "value", "amount", "npv", "payback",
                         "hardware", "software", "consultancy", "operating",
                         "implementation cost", "ongoing cost", "total"]
    for kw in monetary_keywords:
        if kw in table_text.lower() or kw in lower_label:
            return "monetary"

    # Dates
    if "date" in lower_label or "duration" in lower_label:
        return "date"

    return "text"


def assign_section(row_text: str, prev_section: str, is_section_header: bool) -> str:
    """Determine the section for a cell based on position and context."""
    if is_section_header:
        text = row_text.strip()
        # Strip any leading non-word characters (e.g. stray "S" from table cell artifacts)
        text = re.sub(r"^[^A-Za-z]*", "", text)
        for pattern, section_key in SECTION_PATTERNS:
            if re.search(pattern, text, re.IGNORECASE):
                return section_key
        if "Overview" in text:
            return "scoping"
        if "Strategic" in text:
            return "strategic_outline"
        if "Proposal" in text:
            return "outline_proposal"
        if "Planning" in text:
            return "planning"
        if "Financial" in text or "NPV" in text:
            return "financial"
        if "Benefits" in text:
            return "benefits"
        if "Delivery" in text or "Phasing" in text:
            return "delivery"
    return prev_section


def assign_field_id(section: str, label: str, cell_idx: int) -> str:
    """Generate a unique field_id for a field."""
    # Strip trailing colon and non-alpha chars
    cleaned = re.sub(r"[\s:]+", "_", label.lower().strip().rstrip("_"))
    cleaned = re.sub(r"_+", "_", cleaned)
    cleaned = cleaned[:40]  # cap length
    if not cleaned:
        cleaned = f"field_{cell_idx}"
    return f"{section}_{cleaned}"


def build_field_map(structure: FormStructure) -> dict[str, FieldInfo]:
    """Build a flat field_map from tables."""
    field_map = {}
    for table in structure.tables:
        for cell in table.cells:
            if cell.field_type != "label":
                field_map[cell.field_id] = cell
    structure.field_map = field_map
    return field_map


def survey(docx_path: str) -> FormStructure:
    """Analyze a docx document and return a FormStructure."""
    doc = Document(docx_path)
    tables = doc.tables

    structure = FormStructure(
        form_name=Path(docx_path).name,
        schema_version="1.0",
    )

    prev_section = "header"
    table_idx = 0

    for table in tqdm(tables, desc="Surveying tables"):
        t_idx = table_idx
        logical_rows = len(table.rows)
        logical_cols = len(table.columns)

        cells = []
        section = prev_section
        row_idx = 0

        for row in table.rows:
            cells_in_row = []
            # Track which logical columns are occupied by merged cells
            occupied = set()

            for col_idx, cell in enumerate(row.cells):
                # Skip if this cell is covered by a merge from a previous column
                if col_idx in occupied:
                    continue

                grid_span = get_grid_span(cell)
                text = cell.text.strip()
                shading = get_cell_shading(cell)

                # Mark occupied columns
                for span_i in range(grid_span):
                    occupied.add(col_idx + span_i)

                # Detect section headers (single-cell table or cell spanning all columns)
                is_section_header = (
                    logical_cols == 1 and logical_rows == 1
                ) or (
                    grid_span >= logical_cols and text and not text.startswith("[")
                    and re.search(r"Section\s+\d", text)
                )

                # Detect table headers (header row of data tables)
                is_table_header = row_idx == 0 and len(table.rows) > 2 and text and not is_section_header

                # Classify
                if is_section_header:
                    section = assign_section(text, section, True)
                    cells_in_row.append(FieldInfo(
                        field_id=f"{section}_header",
                        table_index=t_idx, row=row_idx, col=col_idx,
                        col_span=grid_span,
                        label=text, instruction="",
                        field_type="section_header",
                        content_type="header",
                        section=section,
                        shading_fill=shading,
                    ))
                elif is_label_cell(text, shading):
                    cells_in_row.append(FieldInfo(
                        field_id=f"label_{t_idx}_{row_idx}_{col_idx}",
                        table_index=t_idx, row=row_idx, col=col_idx,
                        col_span=grid_span,
                        label=text, instruction="",
                        field_type="label",
                        content_type="header",
                        section=section,
                        shading_fill=shading,
                    ))
                elif is_table_header:
                    cells_in_row.append(FieldInfo(
                        field_id=f"table_header_{t_idx}_{col_idx}",
                        table_index=t_idx, row=row_idx, col=col_idx,
                        col_span=grid_span,
                        label=text, instruction="",
                        field_type="table_header",
                        content_type="header",
                        section=section,
                        shading_fill=shading,
                    ))
                else:
                    # Editable cell
                    field_type = classify_field_type(text, shading, text, table.rows[0].cells[0].text if row_idx < len(table.rows) else "")
                    instruction = text if text.startswith("[") else ""
                    label_text = text if not text.startswith("[") else ""

                    # Check if adjacent left cell is a label for better identification
                    # Assign field id
                    field_id = assign_field_id(section, label_text or f"cell_{row_idx}_{col_idx}", len(cells_in_row))

                    cells_in_row.append(FieldInfo(
                        field_id=field_id,
                        table_index=t_idx, row=row_idx, col=col_idx,
                        col_span=grid_span,
                        label=label_text,
                        instruction=instruction,
                        field_type=field_type,
                        content_type=field_type,
                        section=section,
                        shading_fill=shading,
                        is_merged=(grid_span > 1),
                    ))

            cells.extend(cells_in_row)
            row_idx += 1

        structure.tables.append(TableStructure(
            table_index=t_idx,
            logical_rows=logical_rows,
            logical_columns=logical_cols,
            section=section,
            section_label=section,
            cells=cells,
        ))

        # Update prev section for next table
        prev_section = section

        table_idx += 1

    # Fix sections: some tables need explicit section assignment
    _fix_table_sections(structure)

    build_field_map(structure)
    return structure


def _is_signoff_header_row(cells: list) -> bool:
    """Check if a row of cells is the sign-off header (Role/Name/Signature/Date)."""
    labels = [c.label for c in cells if c.label]
    return any(l in labels for l in ["Name", "Signature", "Role", "Date"])


def _fix_table_sections(structure: FormStructure) -> None:
    """Assign sections to tables, with known overrides for signoff/approval."""
    section_map: dict[int, tuple[str, str]] = {}

    # 1. Approval/version tables → metadata, and mark ALL cells as non-editable
    for table in structure.tables:
        first_label = table.cells[0].label if table.cells else ""
        if "Approval" in first_label or "Version" in first_label:
            section_map[table.table_index] = ("metadata", "Approval History")
            # These tables are for human sign-offs only — classify all cells as labels
            for cell in table.cells:
                if cell.field_type not in ("label", "table_header", "section_header"):
                    cell.field_type = "label"
                    cell.content_type = "header"

    # 2. Sign-off tables: identify by role/label cells inside them
    signoff_labels = {
        "Service Management": ("signoff", "Service Management"),
        "Portfolio Architect": ("signoff", "Architectural Alignment"),
        "Info Security Rep": ("signoff", "Information Security"),
        "Service Rep": ("signoff", "UI/UX & Accessibility"),
        "Commercial Director": ("signoff", "Procurement & Contractual"),
        "IT Category Rep": ("signoff", "Commercial Considerations"),
    }
    for table in structure.tables:
        for cell in table.cells:
            for key, val in signoff_labels.items():
                if cell.label and key in cell.label:
                    section_map[table.table_index] = val
                    break

    # 3. Sign-off tables with Name/Signature columns: mark those columns as non-editable
    for table in structure.tables:
        # Build row -> cells lookup
        by_row: dict[int, list] = {}
        for cell in table.cells:
            by_row.setdefault(cell.row, []).append(cell)
        # Find the sign-off header row (contains "Name" or "Signature" label)
        signoff_row_idx = None
        for row_idx, row_cells in sorted(by_row.items()):
            if _is_signoff_header_row(row_cells):
                signoff_row_idx = row_idx
                break
        # Mark all editable cells after the sign-off header row as labels
        if signoff_row_idx is not None:
            for cell in table.cells:
                if cell.field_type not in ("label", "table_header", "section_header"):
                    if cell.row > signoff_row_idx:
                        cell.field_type = "label"
                        cell.content_type = "header"

    # 4. Remaining tables: inherit from first editable cell
    for table in structure.tables:
        if table.table_index in section_map:
            continue
        editable = [c for c in table.cells
                     if c.field_type not in ("label", "table_header", "section_header")]
        if editable:
            section_map[table.table_index] = (editable[0].section, editable[0].section)
        else:
            section_map[table.table_index] = ("metadata", "metadata")

    # 5. Apply
    for table in structure.tables:
        if table.table_index in section_map:
            sec, label = section_map[table.table_index]
            table.section = sec
            table.section_label = label
            for cell in table.cells:
                if cell.field_type not in ("label", "table_header", "section_header"):
                    if cell.section != sec:
                        cell.section = sec


def main():
    parser = argparse.ArgumentParser(description="Survey an LBC form document")
    parser.add_argument("docx_path", help="Path to the LBC form .docx file")
    parser.add_argument("--output", "-o", default="form-structure.json",
                        help="Output JSON file path (default: form-structure.json)")
    args = parser.parse_args()

    if not Path(args.docx_path).exists():
        print(f"Error: file not found: {args.docx_path}", file=sys.stderr)
        sys.exit(1)

    structure = survey(args.docx_path)
    structure.save(args.output)

    total_cells = sum(len(t.cells) for t in structure.tables)
    editable = len(structure.field_map)
    sections = set(t.section for t in structure.tables)
    print(f"Survey complete: {args.docx_path}")
    print(f"  Tables: {len(structure.tables)}")
    print(f"  Total cells: {total_cells}")
    print(f"  Editable fields: {editable}")
    print(f"  Sections: {', '.join(sorted(sections))}")
    print(f"  Saved to: {args.output}")


if __name__ == "__main__":
    main()
