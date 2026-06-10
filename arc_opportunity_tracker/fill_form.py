#!/usr/bin/env python3
"""Fill out the ARC opportunities tracker form using OpenAI.

Usage:
    python fill_form.py --description "..." --funding-source "..." --amount "..." --pi "..." [--output file.yaml]

Two-stage pipeline:
  Stage 1 — expands brief project info into structured detail.
  Stage 2 — populates the form YAML template with the structured data.
"""

import argparse
import configparser
import copy
import json
import sys
from pathlib import Path

import yaml
from openai import OpenAI

FORM_PATH = Path("forms/form.yaml")
CONFIG_PATH = Path("config.ini")

TABLE_FIELDS = {"required", "arc-led", "risk", "management"}


# ---------------------------------------------------------------------------
# Config / form loading
# ---------------------------------------------------------------------------

def load_config():
    cfg = configparser.ConfigParser()
    cfg.read(CONFIG_PATH)
    return (
        OpenAI(
            api_key=cfg["openai"]["api_key"],
            base_url=cfg["openai"]["endpoint"],
        ),
        cfg["openai"]["model"],
    )


def load_form():
    with open(FORM_PATH) as f:
        return yaml.safe_load(f)


# ---------------------------------------------------------------------------
# Stage 1 — expand brief project info into structured detail
# ---------------------------------------------------------------------------

def expand_project(client, model, description, funding_source, amount, pi):
    """Ask the model to produce detailed, structured project content."""
    resp = client.chat.completions.create(
        model=model,
        messages=[
            {
                "role": "system",
                "content": (
                    "You are an expert research software engineer at UCL's ARC. "
                    "Given brief project information, produce a detailed project "
                    "description and plan. Return ONLY a JSON object (no markdown "
                    "code fences) with these keys:\n"
                    "  description: A detailed project description (~200-300 words), "
                    "including a paragraph suitable for a public projects page.\n"
                    "  keywords: A comma-separated list of key technologies, "
                    "languages, and libraries. Use 'unknown' if nothing is known.\n"
                    "  design: A sentence or two about the technical design.\n"
                    "  risk_notes: A JSON object mapping each risk-question key to a "
                    "brief mitigation comment. Keys:\n"
                    "    reluctant, postpone, deadlines, collaborators,\n"
                    "    skills_match, reuse, technology_choices, relationship,\n"
                    "    pi_clarity, collaborator_commitment, project_size,\n"
                    "    dependencies, sensitive_data, data_processing,\n"
                    "    ethics, certifications, other_concerns\n"
                    "    Each value: context-specific mitigation or 'No concerns noted.'\n"
                    "  project_details: JSON object with\n"
                    "    pi_name, department, named_arc_lead, funding_source,\n"
                    "    funding_call_links, suggested_size, flexibility,\n"
                    "    worktribe_link, administrator_contact, plan_link,\n"
                    "    external_institutions: [{institution, department, full_name}]\n"
                    "    Values: 'TBC' if not determinable.\n"
                    "  management: JSON object mapping management-item names to values:\n"
                    "    arc_staff, harvest_hours, harvest_link, management_board,\n"
                    "    repositories, ci_links, documentation, zotero_link,\n"
                    "    other_reading, licensing\n"
                    "    Values: 'TBC' if not determinable."
                ),
            },
            {
                "role": "user",
                "content": (
                    f"PI: {pi}\n"
                    f"Funding source: {funding_source}\n"
                    f"Suggested size: {amount}\n"
                    f"Project description: {description}\n\n"
                    f"Produce the detailed project content as described."
                ),
            },
        ],
        temperature=0.7,
    )
    text = _extract_json(resp.choices[0].message.content)
    return json.loads(text)


# ---------------------------------------------------------------------------
# Table builders — render structured data into markdown tables
# ---------------------------------------------------------------------------

def _build_required_table(details):
    """Build the 'Required information' table from structured data."""
    pd = details.get("project_details", {})
    lines = [
        "| Project information item | Project information value |",
        "| :-- | :-- |",
        f"| PI name | {pd.get('pi_name', 'TBC')} |",
        f"| Department | {pd.get('department', 'TBC')} |",
        f"| Named ARC lead | {pd.get('named_arc_lead', 'TBC')} |",
        f"| Funding source | {pd.get('funding_source', 'TBC')} |",
        f"| Funding call links | {pd.get('funding_call_links', 'TBC')} |",
        f"| Suggested size of the opportunity | {pd.get('suggested_size', 'TBC')} |",
        f"| Flexibility on dates, if any | {pd.get('flexibility', 'TBC')} |",
        f"| Worktribe link | {pd.get('worktribe_link', 'TBC')} |",
        f"| Administrator contact (if relevant) | {pd.get('administrator_contact', 'TBC')} |",
        f"| Link to plan of work / grant proposal | {pd.get('plan_link', 'TBC')} |",
    ]
    return "\n".join(lines)


def _build_arc_led_table(details):
    """Build the 'ARC-led grants' table from structured data."""
    pd = details.get("project_details", {})
    inst = pd.get("external_institutions", [])
    lines = [
        "| Institution | Department | Full name |",
        "| :-- | :-- | :-- |",
    ]
    if inst:
        for entry in inst:
            lines.append(
                f"| {entry.get('institution', 'TBC')} | "
                f"{entry.get('department', 'TBC')} | "
                f"{entry.get('full_name', 'TBC')} |"
            )
    else:
        lines.append("| TBC | TBC | TBC |")
    return "\n".join(lines)


def _build_risk_table(risk_notes):
    """Build the risk-assessment table with <details> wrapper."""
    questions = [
        ("reluctant", "Is it a project we're reluctant to work on for any reason?"),
        ("postpone", "How easy is it to postpone the work?"),
        ("deadlines", "Does it have tight (external) deadlines, and if so, when are they?"),
        ("collaborators", "Do we have colleagues/collaborators outside ARC that we could comfortably refer to or 'subcontract' if needed?"),
        ("skills_match", "How well does it match to existing skills/expertise within ARC?"),
        ("reuse", "Can we reuse something we built before to make rapid progress?"),
        ("technology_choices", "Are technology choices that we disagree with being imposed?"),
        ("relationship", "How strong is our existing relationship with the collaborators?"),
        ("pi_clarity", "Is the PI clear in the direction of the project and their expectations from us?"),
        ("collaborator_commitment", "How committed do we think the collaborators are to our ways of working?"),
        ("project_size", "Is it a big enough commitment that people aren't spread too thin?"),
        ("dependencies", "Are there dependencies which may impact on delivery?"),
    ]
    lines = [
        "<details><summary>Click to expand the table</summary>",
        "",
        "| Question | Comments / mitigations |",
        "| :------- | :--------------------- |",
    ]
    for key, question in questions:
        comment = risk_notes.get(key, "TBC")
        lines.append(f"| {question} | {comment} |")
    lines.append("| | |")
    sensitive = [
        ("sensitive_data", "Does the project involve handling any form of sensitive data (e.g. healthcare, genomics, policing, children, students)?"),
        ("data_processing", "Is it clear where the data can be processed?"),
        ("ethics", "Are ethics and/or data sharing/access agreements already in place?"),
        ("certifications", "Is an NHS honorary contract, security certification, or similar required?"),
    ]
    for key, question in sensitive:
        comment = risk_notes.get(key, "TBC")
        lines.append(f"| {question} | {comment} |")
    other = risk_notes.get("other_concerns", "No concerns noted.")
    lines.append(f"| Are there any other concerns not listed above? | {other} |")
    lines.append("")
    lines.append("</details>")
    return "\n".join(lines)


def _build_management_table(management):
    """Build the project management information table."""
    lines = [
        "| Project management item | Project management value |",
        "| --- | --- |",
        f"| ARC staff that have been involved | {management.get('arc_staff', 'TBC')} |",
        f"| Calculation of Harvest hours budget | {management.get('harvest_hours', 'TBC')} |",
        f"| Link to project on Harvest: | {management.get('harvest_link', 'TBC')} |",
        f"| Link to project management board | {management.get('management_board', 'TBC')} |",
        f"| Repositories | {management.get('repositories', 'TBC')} |",
        f"| CI link(s) | {management.get('ci_links', 'TBC')} |",
        f"| Documentation link(s) | {management.get('documentation', 'TBC')} |",
        f"| Zotero link for publications | {management.get('zotero_link', 'TBC')} |",
        f"| Other useful reading | {management.get('other_reading', 'TBC')} |",
        f"| Software licensing constraints | {management.get('licensing', 'TBC')} |",
    ]
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Stage 2 — populate the form YAML with structured data
# ---------------------------------------------------------------------------

def populate_form(form, detailed):
    """Walk the form template and fill each field from structured data."""
    risk_notes = detailed.get("risk_notes", {})
    mgmt = detailed.get("management", {})

    for item in form["body"]:
        field_id = item.get("id")

        if field_id == "description":
            item["attributes"]["value"] = detailed.get("description", "")

        elif field_id == "keywords":
            item["attributes"]["value"] = detailed.get("keywords", "unknown")

        elif field_id == "design":
            item["attributes"]["value"] = detailed.get("design", "TBC")

        elif field_id == "required":
            item["attributes"]["value"] = _build_required_table(detailed)

        elif field_id == "arc-led":
            item["attributes"]["value"] = _build_arc_led_table(detailed)

        elif field_id == "risk":
            item["attributes"]["value"] = _build_risk_table(risk_notes)

        elif field_id == "management":
            item["attributes"]["value"] = _build_management_table(mgmt)

        # Skip: guidance, checklist-committing, checklist-project
        # These remain as-is from the template.

    return form


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _extract_json(text):
    """Strip optional markdown code fences from model output."""
    text = text.strip()
    if text.startswith("```"):
        lines = text.split("\n")
        lines = lines[1:]
        while lines and lines[-1].startswith("```"):
            lines.pop()
        text = "\n".join(lines)
    return text


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Fill out the ARC opportunities tracker form.",
    )
    parser.add_argument("--description", required=True,
                        help="Brief description of the proposed project.")
    parser.add_argument("--funding-source", required=True,
                        help="Funding source.")
    parser.add_argument("--amount", required=True,
                        help="Suggested size of the opportunity.")
    parser.add_argument("--pi", required=True,
                        help="Principal Investigator name.")
    parser.add_argument("--output", "-o", default=None,
                        help="Output YAML file (default: stdout).")
    args = parser.parse_args()

    client, model = load_config()
    form = load_form()

    print("Stage 1: Expanding project details...", file=sys.stderr)
    detailed = expand_project(
        client, model,
        description=args.description,
        funding_source=args.funding_source,
        amount=args.amount,
        pi=args.pi,
    )

    print("Stage 2: Populating form template...", file=sys.stderr)
    # Deep-copy the form so we don't mutate the loaded object.
    # All form fields store their value inside attributes.value.
    # We overwrite these in-place with generated content.
    result = copy.deepcopy(form)
    populate_form(result, detailed)

    output = yaml.safe_dump(result, default_flow_style=False, sort_keys=False)
    if args.output:
        Path(args.output).write_text(output, encoding="utf-8")
        print(f"Written to {args.output}", file=sys.stderr)
    else:
        print(output, end="")


if __name__ == "__main__":
    main()
