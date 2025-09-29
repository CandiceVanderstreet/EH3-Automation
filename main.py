#!/usr/bin/env python3
"""
Appendix Builder (text interface)

- Reads a mapping file to get the ordered list of appendix sections.
- Starts from an optional Word shell.
- Writes a DOCX with a TOC and per-section placeholders (ready to receive tables later).

Usage:
    python main.py

You will be prompted for paths, with defaults pre-filled for the Enola Holmes 3 project.
"""

from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Tuple, Any
import sys
import traceback
import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

DEFAULTS = {
    "mapping": "/mnt/data/Netflix NPC Metric Mapping.xlsx",
    "topline": "/mnt/data/NPC Enola Holmes 3 - Topline.xlsx",
    "pct": "/mnt/data/EnolaHolmes3(NPC)(weighted)_Pct.xlsx",
    "shell": "/mnt/data/NPC Enola Holmes 3 Appendix Shell_Final.docx",
    "out": "/mnt/data/Appendix_Auto_From_Main.docx",
}

BULLET = "\u2022"

# ---------------------------- Console UI helpers ----------------------------

def banner(title: str) -> None:
    print("=" * 72)
    print(title)
    print("=" * 72)

def info(msg: str) -> None:
    print(f"[INFO] {msg}")

def warn(msg: str) -> None:
    print(f"[WARN] {msg}")

def error(msg: str) -> None:
    print(f"[ERROR] {msg}", file=sys.stderr)

def prompt_path(label: str, default: str) -> Path:
    raw = input(f"{label} [{default}]: ").strip()
    return Path(raw) if raw else Path(default)

# ---------------------------- Core data logic -------------------------------

def load_mapping(path: Path) -> pd.DataFrame:
    """
    Load the mapping Excel and return a DataFrame with at least a 'Name' column.
    Raises ValueError if missing.
    """
    try:
        df = pd.read_excel(path)
    except Exception as e:
        raise ValueError(f"Could not read mapping file: {path} ({e})") from e
    df.columns = [str(c).strip() for c in df.columns]
    if "Name" not in df.columns:
        raise ValueError("Mapping file must include a 'Name' column.")
    return df

def extract_sections(mapping_df: pd.DataFrame) -> List[str]:
    names = (
        mapping_df["Name"]
        .dropna()
        .map(lambda x: str(x).strip())
        .tolist()
    )
    # Deduplicate while preserving order
    seen = set()
    ordered = []
    for n in names:
        if n and n not in seen:
            seen.add(n)
            ordered.append(n)
    return ordered

# --------------------------- Document rendering -----------------------------

def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text)
    if level == 1:
        run.bold = True
        run.font.size = Pt(20)
    elif level == 2:
        run.bold = True
        run.font.size = Pt(16)
    else:
        run.font.size = Pt(14)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

def add_body(doc: Document, text: str) -> None:
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)

def add_bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(f"{BULLET} {text}")
    p.paragraph_format.space_after = Pt(2)

def safe_open_shell(shell_path: Path) -> Document:
    if shell_path.exists():
        try:
            info(f"Opening shell: {shell_path}")
            return Document(str(shell_path))
        except Exception as e:
            warn(f"Shell could not be opened ({e}); using a blank document.")
            return Document()
    else:
        warn(f"Shell not found at {shell_path}; using a blank document.")
        return Document()

def render_toc(doc: Document, sections: List[str]) -> None:
    add_heading(doc, "APPENDIX – TABLE OF CONTENTS", level=1)
    for sec in sections:
        add_bullet(doc, sec)

def render_section_placeholder(doc: Document, section_name: str) -> None:
    add_heading(doc, section_name, level=2)
    add_body(doc, f"[Placeholder] Content for '{section_name}' will be auto-populated here.")

# --------------------------- High-level workflow ----------------------------

def build_appendix(mapping_path: Path, shell_path: Path, out_path: Path) -> Tuple[Path, List[str]]:
    info("Loading mapping...")
    mapping_df = load_mapping(mapping_path)
    sections = extract_sections(mapping_df)
    if not sections:
        raise ValueError("No sections found in mapping 'Name' column.")

    info("Preparing document...")
    doc = safe_open_shell(shell_path)

    render_toc(doc, sections)
    doc.add_page_break()

    for sec in sections:
        render_section_placeholder(doc, sec)
        doc.add_paragraph("")

    info(f"Saving to: {out_path}")
    doc.save(str(out_path))
    return out_path, sections

# ------------------------------ Main program --------------------------------

def main() -> int:
    banner("Appendix Builder (Text Interface)")
    print("Enter paths or press Enter to accept defaults.")
    mapping_path = prompt_path("Mapping Excel", DEFAULTS["mapping"])
    topline_path = prompt_path("Topline Excel (optional for future use)", DEFAULTS["topline"])
    pct_path = prompt_path("Pct Excel (optional for future use)", DEFAULTS["pct"])
    shell_path = prompt_path("Word Shell (optional)", DEFAULTS["shell"])
    out_path = prompt_path("Output DOCX", DEFAULTS["out"])

    # Basic validation
    try:
        if not mapping_path.exists():
            raise FileNotFoundError(f"Mapping file not found: {mapping_path}")
        if not shell_path.exists():
            warn(f"Shell not found at {shell_path}; a blank document will be used.")
        # Topline/Pct are optional for now; warn if missing
        if not topline_path.exists():
            warn(f"Topline not found: {topline_path}")
        if not pct_path.exists():
            warn(f"Pct not found: {pct_path}")
    except Exception as e:
        error(str(e))
        return 2

    try:
        out_file, sections = build_appendix(mapping_path, shell_path, out_path)
        banner("Build Complete")
        print(f"Output: {out_file}")
        print(f"Sections created: {len(sections)}")
        # Show a preview of first few section names
        for s in sections[:10]:
            print(f" - {s}")
        if len(sections) > 10:
            print(f" ... and {len(sections)-10} more")
        return 0
    except Exception as e:
        error("An error occurred while building the appendix.")
        error(str(e))
        # Print concise traceback for debugging while keeping CLI friendly
        tb = traceback.format_exc(limit=3)
        error(tb)
        return 1

if __name__ == "__main__":
    sys.exit(main())
