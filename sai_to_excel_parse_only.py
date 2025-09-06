from __future__ import annotations

import argparse
import os
import sys
from typing import Dict, List
import xml.etree.ElementTree as ET

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from tqdm import tqdm


def read_text_file_try_encodings(path: str) -> str:
    """Read file bytes and try decoding as utf-8, then latin-1 as fallback."""
    with open(path, "rb") as f:
        b = f.read()
    try:
        return b.decode("utf-8")
    except Exception:
        try:
            return b.decode("latin-1")
        except Exception:
            # final fallback: replace undecodable bytes
            return b.decode("utf-8", errors="replace")


def flatten_element_children(root: ET.Element) -> Dict[str, str]:
    """
    Flatten XML starting from root's children (skip root tag itself).
    - Nested tags become dot-separated: Parent.Child.Grandchild
    - Repeated sibling tags use index: Tag[0], Tag[1], ...
    - Attributes are represented as Tag@attr
    - Leaf text content is included; whitespace trimmed.
    """
    result: Dict[str, str] = {}

    def _flatten(elem: ET.Element, path: str):
        # capture attributes
        for attr_name, attr_val in elem.attrib.items():
            key = f"{path}@{attr_name}"
            result[key] = attr_val

        children = list(elem)
        text = (elem.text or "").strip()
        if not children:
            # leaf node: use text if present (empty string allowed)
            result[path] = text
            return

        # if element has both text and children, keep the text as the element value too
        if text:
            result[path] = text

        # count occurrences of each child tag to index repeated tags
        counts = {}
        for c in children:
            counts[c.tag] = counts.get(c.tag, 0) + 1

        idxs = {}
        for c in children:
            tag = c.tag
            idx = idxs.get(tag, 0)
            idxs[tag] = idx + 1
            if counts[tag] > 1:
                child_path = f"{path}.{tag}[{idx}]"
            else:
                child_path = f"{path}.{tag}"
            _flatten(c, child_path)

    # iterate root's children as top-level keys (skip root.tag itself)
    children = list(root)
    if not children:
        # root has no children: treat root tag as single value
        text = (root.text or "").strip()
        if text:
            result[root.tag] = text
        return result

    # handle siblings at top-level similarly (with indexing if needed)
    top_counts = {}
    for c in children:
        top_counts[c.tag] = top_counts.get(c.tag, 0) + 1
    top_idxs = {}
    for c in children:
        tag = c.tag
        idx = top_idxs.get(tag, 0)
        top_idxs[tag] = idx + 1
        if top_counts[tag] > 1:
            top_path = f"{tag}[{idx}]"
        else:
            top_path = tag
        _flatten(c, top_path)

    return result


def parse_sai_to_dict(path: str) -> Dict[str, str]:
    """
    Try to parse the .sai file as XML and return a flattened dict of tag -> value.
    If parsing fails, return a single-key dict {'raw': <full file text>} so user still
    gets the file content (no extra metadata).
    """
    text = read_text_file_try_encodings(path)
    # Quick strip to avoid BOM/leading bytes issues
    stripped = text.strip()
    try:
        root = ET.fromstring(stripped)
        return flatten_element_children(root)
    except ET.ParseError:
        # Some .sai sources may include leading garbage before XML; try to find first '<'
        first_lt = stripped.find('<')
        if first_lt > 0:
            try:
                root = ET.fromstring(stripped[first_lt:])
                return flatten_element_children(root)
            except ET.ParseError:
                pass
        # Fallback: return raw text as-is (no metadata)
        return {"raw": stripped}


def write_dict_to_excel(data: Dict[str, str], out_path: str) -> None:
    """
    Write a single-row DataFrame to Excel file at out_path.
    Sheet named 'data'. Header bold and columns auto-sized.
    """
    # create DataFrame with one row; columns ordered alphabetically (stable)
    if not data:
        # create empty workbook with single blank sheet
        df = pd.DataFrame([{}])
    else:
        # Ensure consistent ordering - put keys in insertion order (python >=3.7) or sorted
        # We'll preserve insertion order (from dict), but you can switch to sorted(data.keys())
        df = pd.DataFrame([data])

    # Write to Excel with pandas
    df.to_excel(out_path, sheet_name="data", index=False)

    # Open with openpyxl to style header and set column widths
    try:
        wb = load_workbook(out_path)
        ws = wb["data"]
        # Bold header
        header_font = Font(bold=True)
        for cell in ws[1]:
            cell.font = header_font

        # Auto-adjust column widths based on header and first row content
        for i, col in enumerate(ws.columns, start=1):
            max_length = 0
            col_letter = get_column_letter(i)
            for cell in col:
                try:
                    val = cell.value if cell.value is not None else ""
                    l = len(str(val))
                except Exception:
                    l = 0
                if l > max_length:
                    max_length = l
            # set width with some padding, but limit max width to avoid extremely wide columns
            adjusted_width = min(max(10, max_length + 2), 60)
            ws.column_dimensions[col_letter].width = adjusted_width

        wb.save(out_path)
    except Exception as e:
        # If styling fails, ignore — the file was still written
        print(f"Warning: couldn't style Excel file {out_path}: {e}", file=sys.stderr)


def find_sai_files(root_dir: str) -> List[str]:
    sai_files: List[str] = []
    for dirpath, dirnames, filenames in os.walk(root_dir):
        for f in filenames:
            if f.lower().endswith(".sai"):
                sai_files.append(os.path.join(dirpath, f))
    return sai_files


def main() -> None:
    parser = argparse.ArgumentParser(description="Parse .sai files (XML-like) and write each to an Excel workbook containing only the parsed tags and values.")
    parser.add_argument("--root", "-r", required=True, help="Root directory to recursively scan for .sai files.")
    parser.add_argument("--out", "-o", default="./sai_xlsx_output", help="Output directory to store Excel files.")
    args = parser.parse_args()

    root = args.root
    outdir = args.out
    os.makedirs(outdir, exist_ok=True)

    sai_list = find_sai_files(root)
    if not sai_list:
        print(f"Found 0 .sai files under {root}. Exiting.")
        sys.exit(0)

    for sai_path in tqdm(sai_list, desc="Parsing .sai files"):
        try:
            parsed = parse_sai_to_dict(sai_path)
            base = os.path.splitext(os.path.basename(sai_path))[0]
            safe_base = base.replace(os.sep, "_")
            out_file = os.path.join(outdir, f"{safe_base}.xlsx")
            write_dict_to_excel(parsed, out_file)
        except Exception as exc:
            print(f"Failed processing {sai_path}: {exc}", file=sys.stderr)

    print("Done. Excel files are in:", os.path.abspath(outdir))


if __name__ == "__main__":
    main()
