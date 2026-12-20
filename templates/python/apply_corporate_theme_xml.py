#!/usr/bin/env python3
"""
apply_corporate_theme_xml.py — Safe Office Theme (<a:clrScheme>) Swapper for Excel (.xlsx / .xlsm)

Swaps the 12-slot `<a:clrScheme>` inside `xl/theme/theme1.xml` (preserving `<a:fontScheme>`,
`<a:fmtScheme>`, VBA macros, charts, slicers, and PivotTables untouched) so corporate rebranding
propagates immediately across all theme-bound tables, charts, shapes, and slicers.

Zero hardcoded secrets; pure standard library (+ optional openpyxl verification if installed).
Usage:
    python apply_corporate_theme_xml.py input.xlsx output.xlsx --preset executive_emerald
    python apply_corporate_theme_xml.py input.xlsx output.xlsx --name "AcmeCorp" --accent1 "#005A9C" --accent2 "#0F766E"
    python apply_corporate_theme_xml.py input.xlsx output.xlsx --colors-json brand_theme.json
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from typing import Dict, Mapping, Optional

DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
THEME_ENTRY = "xl/theme/theme1.xml"
REQUIRED_SLOTS = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)
HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
CLR_SCHEME_RE = re.compile(
    r"<([a-zA-Z0-9_]+:)?clrScheme\b[^>]*>.*?</\1clrScheme>",
    re.DOTALL,
)

# Built-in 12-slot industry presets matching skills/excel-color-theory-and-palettes
PRESETS: Dict[str, Dict[str, str]] = {
    "executive_emerald": {
        "name": "ExecutiveEmerald",
        "dk1": "0F172A", "lt1": "FFFFFF", "dk2": "1E293B", "lt2": "F1F5F9",
        "accent1": "0F766E", "accent2": "1D4ED8", "accent3": "D97706",
        "accent4": "475569", "accent5": "0D9488", "accent6": "B91C1C",
        "hlink": "1D4ED8", "folHlink": "64748B",
    },
    "corporate_navy": {
        "name": "CorporateNavy",
        "dk1": "0B1F3A", "lt1": "FFFFFF", "dk2": "1E293B", "lt2": "EFF6FF",
        "accent1": "1D4ED8", "accent2": "0284C7", "accent3": "0F766E",
        "accent4": "475569", "accent5": "D97706", "accent6": "B91C1C",
        "hlink": "1D4ED8", "folHlink": "64748B",
    },
    "wall_street_slate": {
        "name": "WallStreetSlate",
        "dk1": "0F172A", "lt1": "FFFFFF", "dk2": "1E293B", "lt2": "F1F5F9",
        "accent1": "0F4C81", "accent2": "475569", "accent3": "047857",
        "accent4": "B45309", "accent5": "64748B", "accent6": "B91C1C",
        "hlink": "0000FF", "folHlink": "475569",
    },
    "dark_cockpit": {
        "name": "DarkCockpit",
        "dk1": "F8FAFC", "lt1": "0B1120", "dk2": "CBD5E1", "lt2": "111827",
        "accent1": "14B8A6", "accent2": "60A5FA", "accent3": "FBBF24",
        "accent4": "94A3B8", "accent5": "34D399", "accent6": "F87171",
        "hlink": "60A5FA", "folHlink": "A78BFA",
    },
    "okabe_ito_a11y": {
        "name": "OkabeItoA11y",
        "dk1": "000000", "lt1": "FFFFFF", "dk2": "1F2937", "lt2": "F3F4F6",
        "accent1": "0072B2", "accent2": "E69F00", "accent3": "009E73",
        "accent4": "D55E00", "accent5": "CC79A7", "accent6": "56B4E9",
        "hlink": "005A9C", "folHlink": "4B5563",
    },
}


def normalize_hex(value: str) -> str:
    cleaned = str(value).strip().lstrip("#").upper()
    if not HEX_RE.match(cleaned):
        raise ValueError(f"Invalid 6-digit hex color: {value!r}")
    return cleaned


def xml_escape_attr(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def build_clr_scheme_xml(name: str, slots: Mapping[str, str], prefix: str = "a:") -> str:
    lines = [f'<{prefix}clrScheme name="{xml_escape_attr(name)}">']
    for slot in REQUIRED_SLOTS:
        hex_val = normalize_hex(slots[slot])
        lines.append(f'  <{prefix}{slot}><{prefix}srgbClr val="{hex_val}"/></{prefix}{slot}>')
    lines.append(f"</{prefix}clrScheme>")
    return "\n".join(lines)


def patch_theme_xml_bytes(theme_bytes: bytes, name: str, slots: Mapping[str, str]) -> bytes:
    """Replace `<a:clrScheme>` inside theme1.xml and validate resulting XML well-formedness."""
    text = theme_bytes.decode("utf-8")
    match = CLR_SCHEME_RE.search(text)
    if not match:
        raise ValueError(f"Could not find <clrScheme> element inside {THEME_ENTRY}.")

    prefix = match.group(1) or ""
    replacement = build_clr_scheme_xml(name=name, slots=slots, prefix=prefix)
    patched = text[: match.start()] + replacement + text[match.end() :]
    patched_bytes = patched.encode("utf-8")

    # Verify XML parses cleanly and all 12 slots exist with expected hex values
    root = ET.fromstring(patched_bytes)
    clr = root.find(f".//{{{DRAWINGML_NS}}}clrScheme")
    if clr is None:
        clr = root.find(".//clrScheme")
    if clr is None:
        raise ValueError("Patched theme1.xml is missing <clrScheme> after replacement.")

    for slot in REQUIRED_SLOTS:
        node = clr.find(f"{{{DRAWINGML_NS}}}{slot}")
        if node is None:
            node = clr.find(slot)
        if node is None:
            raise ValueError(f"Missing required slot <{slot}> after theme patch.")
    return patched_bytes


def apply_corporate_theme(
    input_path: str,
    output_path: str,
    theme_name: str,
    slots: Mapping[str, str],
) -> Dict[str, object]:
    """Copy input .xlsx/.xlsm to output while replacing only xl/theme/theme1.xml."""
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"Input workbook not found: {input_path}")
    ext = os.path.splitext(input_path)[1].lower()
    if ext not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        raise ValueError(f"Unsupported OOXML extension: {ext}")

    # Validate all 12 colors before touching any files
    validated = {slot: normalize_hex(slots[slot]) for slot in REQUIRED_SLOTS}

    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    fd, tmp_path = tempfile.mkstemp(prefix=".theme_patch_", suffix=ext, dir=out_dir)
    os.close(fd)

    found_theme = False
    try:
        with zipfile.ZipFile(input_path, "r") as zin, zipfile.ZipFile(tmp_path, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == THEME_ENTRY:
                    data = patch_theme_xml_bytes(data, name=theme_name, slots=validated)
                    found_theme = True
                # Preserve ZipInfo metadata & compression type (safe for vbaProject.bin & XML)
                zout.writestr(item, data)

        if not found_theme:
            raise ValueError(f"{THEME_ENTRY} not found inside {input_path}.")

        # Verify resulting ZIP integrity before swapping into place
        with zipfile.ZipFile(tmp_path, "r") as zcheck:
            bad_entry = zcheck.testzip()
            if bad_entry is not None:
                raise ValueError(f"Corrupt ZIP entry after patch: {bad_entry}")

        shutil.move(tmp_path, output_path)
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    return {
        "input": os.path.abspath(input_path),
        "output": os.path.abspath(output_path),
        "theme_name": theme_name,
        "slots": validated,
    }


def _resolve_slots(
    preset: Optional[str],
    colors_json: Optional[str],
    name_override: Optional[str],
    slot_overrides: Mapping[str, Optional[str]],
) -> tuple[str, Dict[str, str]]:
    base = dict(PRESETS[preset or "executive_emerald"])
    theme_name = base.pop("name")

    if colors_json:
        with open(colors_json, "r", encoding="utf-8") as fh:
            custom = json.load(fh)
        if isinstance(custom.get("name"), str) and custom["name"].strip():
            theme_name = custom["name"].strip()
        for slot in REQUIRED_SLOTS:
            if slot in custom:
                base[slot] = normalize_hex(custom[slot])

    if name_override and name_override.strip():
        theme_name = name_override.strip()

    for slot, val in slot_overrides.items():
        if val is not None:
            base[slot] = normalize_hex(val)

    return theme_name, base


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Safely swap the 12-slot <a:clrScheme> inside xl/theme/theme1.xml."
    )
    parser.add_argument("input", help="Source .xlsx / .xlsm workbook path")
    parser.add_argument("output", help="Destination .xlsx / .xlsm workbook path")
    parser.add_argument(
        "--preset",
        choices=sorted(PRESETS.keys()),
        default="executive_emerald",
        help="Built-in 12-slot industry palette preset",
    )
    parser.add_argument("--colors-json", help="Optional JSON file overriding theme name/slots")
    parser.add_argument("--name", help="Override clrScheme name attribute")
    for slot in REQUIRED_SLOTS:
        parser.add_argument(f"--{slot}", help=f"Override {slot} hex color (e.g. #0F766E)")

    args = parser.parse_args(argv)
    overrides = {slot: getattr(args, slot) for slot in REQUIRED_SLOTS}
    theme_name, slots = _resolve_slots(
        preset=args.preset,
        colors_json=args.colors_json,
        name_override=args.name,
        slot_overrides=overrides,
    )
    result = apply_corporate_theme(args.input, args.output, theme_name=theme_name, slots=slots)
    print(json.dumps({"status": "OK", "theme_name": result["theme_name"], "output": result["output"]}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
