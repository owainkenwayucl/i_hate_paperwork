"""Shared data models for the LBC form structure.

All Pydantic models used by both survey.py and fill.py.
Supports JSON round-tripping via save/load.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Optional

from pydantic import BaseModel


class FieldInfo(BaseModel):
    """Description of one editable cell in the form."""
    field_id: str
    table_index: int = 0
    row: int = 0
    col: int = 0
    col_span: int = 1
    label: str = ""
    instruction: str = ""
    field_type: str = "text"       # text, yes_no, date, monetary
    content_type: str = "text"     # text, yes_no, date, monetary, header
    section: str = ""
    table_section_label: str = ""
    shading_fill: Optional[str] = None
    is_merged: bool = False

    class Config:
        use_enum_values = True


class TableStructure(BaseModel):
    """One table in the form document."""
    table_index: int
    logical_rows: int
    logical_columns: int
    section: str = ""
    section_label: str = ""
    cells: list[FieldInfo] = []


class FormStructure(BaseModel):
    """Complete structure of the LBC form."""
    schema_version: str = "1.0"
    form_name: str = ""
    tables: list[TableStructure] = []
    field_map: dict[str, FieldInfo] = {}

    # -- serialization ---------------------------------------------------------

    def save(self, path: str | Path) -> None:
        """Serialize to JSON."""
        p = Path(path)
        data = self.model_dump()
        data["field_map"] = {k: v.model_dump() for k, v in self.field_map.items()}
        p.write_text(json.dumps(data, indent=2))

    @classmethod
    def load(cls, path: str | Path) -> "FormStructure":
        """Load from JSON."""
        p = Path(path)
        data = json.loads(p.read_text())
        tables = [TableStructure(**t) for t in data.get("tables", [])]
        field_map = {k: FieldInfo(**v) for k, v in data.get("field_map", {}).items()}
        return cls(
            schema_version=data.get("schema_version", "1.0"),
            form_name=data.get("form_name", ""),
            tables=tables,
            field_map=field_map,
        )

    # -- helpers ---------------------------------------------------------------

    def fields_by_section(self, section: str) -> list[FieldInfo]:
        """Return all fields belonging to a given section."""
        return [f for f in self.field_map.values() if f.section == section]

    def fields_by_table(self, table_index: int) -> list[FieldInfo]:
        """Return all fields in a given table."""
        return [f for f in self.field_map.values() if f.table_index == table_index]

    def editable_fields(self) -> list[FieldInfo]:
        """Return all editable (non-label) fields."""
        return [f for f in self.field_map.values() if f.field_type not in ("label",)]
