#!/usr/bin/env python3
# SPDX-License-Identifier: MIT
"""
xlsx_shift_rows.py — Insert or delete rows on ONE sheet of an unpacked xlsx and
update every reference to that sheet across the workbook.

Usage:
    # Insert 2 empty rows at row 5 of "Budget" (rows 5+ shift down by 2)
    python3 xlsx_shift_rows.py <work_dir> insert 5 2 --sheet "Budget"

    # Delete row 8 of "Budget" (row 8 is removed, rows 9+ shift up by 1)
    python3 xlsx_shift_rows.py <work_dir> delete 8 1 --sheet "Budget"

--sheet may be omitted only when the workbook has a single worksheet.

What it updates:
  - Rows, cells, merges, conditional formatting, validations, autofilter,
    hyperlinks and dimension of the target sheet
  - Formulas on the target sheet, and formulas on other sheets that name it
  - Named ranges and print areas in xl/workbook.xml
  - Tables that belong to the target sheet, chart ranges and pivot sources
    that point at it

A reference to a deleted cell becomes #REF!, as in Excel, and is counted in the
output.

NOT updated: structured table references (Table[@Column]), whole-row
references (5:5), 3-D sheet spans (Jan:Mar!A1), external links, comments, and
the anchors of pictures, charts and other drawings.
"""

import argparse
import os
import posixpath
import re
import xml.etree.ElementTree as ET

from _ooxml import NS_SS, find_sheet, force_recalc, list_sheets, parse, resolve_target, write

_CELL = r"\$?[A-Za-z]{1,3}\$?[1-9]\d*"
_TOKEN = re.compile(
    r'"[^"]*"'                                              # text literal
    r"|(?P<sheet>'(?:[^']|'')+'!|(?<![\w.\]:])[^\W\d][\w.]*!)?"  # optional sheet prefix
    rf"(?<![\w.$\]\[])(?P<a>{_CELL})(?::(?P<b>{_CELL}))?(?![\w.(!\[])"
)
_PARTS = re.compile(r"(\$?[A-Za-z]{1,3}\$?)(\d+)")


def _tag(local: str) -> str:
    return f"{{{NS_SS}}}{local}"


class Shift:
    def __init__(self, sheet: str, at: int, count: int, insert: bool):
        self.sheet, self.at, self.count, self.insert = sheet, at, count, insert
        self.broken = 0

    def _row(self, row: int) -> int | None:
        """New row number, or None if the row is deleted."""
        if row < self.at:
            return row
        if self.insert:
            return row + self.count
        return None if row < self.at + self.count else row - self.count

    def ref(self, a: str, b: str | None) -> str | None:
        """Shift a cell or range; None when it is deleted entirely."""
        ca, ra = _PARTS.fullmatch(a).groups()
        na = self._row(int(ra))
        if b is None:
            return None if na is None else f"{ca}{na}"
        cb, rb = _PARTS.fullmatch(b).groups()
        nb = self._row(int(rb))
        if na is None:
            na = self.at            # range now starts at the first row kept below
        if nb is None:
            nb = self.at - 1        # range now ends at the last row kept above
        return None if nb < na else f"{ca}{na}:{cb}{nb}"

    def formula(self, text: str, on_target: bool) -> str:
        def repl(m: re.Match) -> str:
            if not m.group("a"):
                return m.group(0)
            prefix = m.group("sheet") or ""
            if prefix:
                name = prefix[:-1]
                if name.startswith("'"):
                    name = name[1:-1].replace("''", "'")
                if name.lower() != self.sheet.lower():
                    return m.group(0)
            elif not on_target or m.string[max(0, m.start() - 1):m.start()] == "!":
                return m.group(0)
            new = self.ref(m.group("a"), m.group("b"))
            if new is None:
                self.broken += 1
                return prefix + "#REF!"
            return prefix + new
        return _TOKEN.sub(repl, text)

    def sqref(self, text: str) -> str:
        """Shift a space-separated list of ranges, dropping deleted ones."""
        out = []
        for part in text.split():
            a, _, b = part.partition(":")
            if not _PARTS.fullmatch(a) or (b and not _PARTS.fullmatch(b)):
                out.append(part)    # whole rows or columns
                continue
            new = self.ref(a, b or None)
            if new:
                out.append(new)
        return " ".join(out)


# Elements whose text is a formula
_FORMULA_TAGS = {_tag(t) for t in ("f", "formula", "formula1", "formula2")}
# Element -> attribute that holds an address on the same sheet
_RANGE_ATTRS = {
    _tag("dimension"): "ref", _tag("mergeCell"): "ref", _tag("autoFilter"): "ref",
    _tag("hyperlink"): "ref", _tag("sortState"): "ref", _tag("sortCondition"): "ref",
    _tag("conditionalFormatting"): "sqref", _tag("dataValidation"): "sqref",
    _tag("f"): "ref",
}


def _shift_ranges(root: ET.Element, sh: Shift) -> int:
    changes = 0
    for parent in list(root.iter()):
        for el in list(parent):
            attr = _RANGE_ATTRS.get(el.tag)
            old = el.get(attr) if attr else None
            if not old:
                continue
            new = sh.sqref(old)
            if new == old:
                continue
            changes += 1
            if new:
                el.set(attr, new)
            else:
                parent.remove(el)
        if parent.tag in (_tag("mergeCells"), _tag("dataValidations")) and parent.get("count"):
            parent.set("count", str(len(parent)))
    for container in ("mergeCells", "dataValidations", "hyperlinks"):
        for el in root.findall(_tag(container)):
            if len(el) == 0:
                root.remove(el)
    return changes


def _shift_formulas(root: ET.Element, sh: Shift, on_target: bool) -> int:
    changes = 0
    for el in root.iter():
        if el.tag in _FORMULA_TAGS and el.text:
            new = sh.formula(el.text, on_target)
            if new != el.text:
                el.text = new
                changes += 1
    return changes


def process_target(root: ET.Element, sh: Shift) -> int:
    changes = 0
    sheet_data = root.find(_tag("sheetData"))
    for row_el in list(sheet_data) if sheet_data is not None else []:
        if not row_el.get("r"):
            raise SystemExit("ERROR: a <row> has no r attribute; cannot shift this sheet safely")
        old = int(row_el.get("r"))
        new = sh._row(old)
        if new is None:
            sheet_data.remove(row_el)
            changes += 1
        elif new != old:
            row_el.set("r", str(new))
            changes += 1
            for cell in row_el:
                if cell.get("r"):
                    cell.set("r", re.sub(r"\d+$", str(new), cell.get("r")))
    # after the rows, so formulas in deleted rows are not counted as broken
    return changes + _shift_formulas(root, sh, True) + _shift_ranges(root, sh)


def _sheet_tables(ws_path: str) -> list[str]:
    """Paths of the table parts that belong to a worksheet."""
    folder, fname = os.path.split(ws_path)
    rels = os.path.join(folder, "_rels", fname + ".rels")
    if not os.path.isfile(rels):
        return []
    root_dir = os.path.dirname(os.path.dirname(folder))
    out = []
    for rel in ET.parse(rels).getroot():
        if rel.get("Type", "").endswith("/table"):
            part = resolve_target(rel.get("Target", ""), posixpath.join("xl", "worksheets"))
            out.append(os.path.join(root_dir, *part.split("/")))
    return out


def main() -> None:
    p = argparse.ArgumentParser(description="Insert or delete rows on one sheet of an unpacked xlsx")
    p.add_argument("work_dir")
    p.add_argument("operation", choices=["insert", "delete"])
    p.add_argument("at", type=int, help="First row to insert at / delete")
    p.add_argument("count", type=int, help="Number of rows")
    p.add_argument("--sheet", default=None, help="Sheet to change (required if there are several)")
    args = p.parse_args()
    if args.at < 1 or args.count < 1:
        p.error("row and count must be 1 or more")

    sheets = list_sheets(args.work_dir)
    if args.sheet is None and len(sheets) > 1:
        p.error(f"this workbook has several sheets, pass --sheet. Sheets: {[s for s, _ in sheets]}")
    name, target = find_sheet(args.work_dir, args.sheet)
    sh = Shift(name, args.at, args.count, args.operation == "insert")
    print(f"Operation : {args.operation} {args.count} row(s) at row {args.at} of '{name}'")

    total = 0

    def update(path: str, fn) -> None:
        nonlocal total
        tree = parse(path)
        n = fn(tree.getroot())
        if n:
            write(tree, path)
            print(f"  Updated {n:3d} references in {os.path.relpath(path, args.work_dir)}")
            total += n

    for sheet, path in sheets:
        if path == target:
            update(path, lambda r: process_target(r, sh))
        else:
            update(path, lambda r: _shift_formulas(r, sh, False))

    def names(root: ET.Element) -> int:
        n = 0
        for dn in root.iter(_tag("definedName")):
            new = sh.formula(dn.text or "", False)
            if new != (dn.text or ""):
                dn.text = new
                n += 1
        return n
    update(os.path.join(args.work_dir, "xl", "workbook.xml"), names)

    def table(root: ET.Element) -> int:
        old = root.get("ref", "")
        new = sh.sqref(old)
        if not new:
            raise SystemExit("ERROR: this would delete a whole table; remove the table first")
        n = _shift_ranges(root, sh)
        if new != old:
            root.set("ref", new)
            n += 1
        return n
    for path in _sheet_tables(target):
        update(path, table)

    def chart(root: ET.Element) -> int:
        n = 0
        for el in root.iter():
            if el.tag.endswith("}f") and el.text:
                new = sh.formula(el.text, False)
                if new != el.text:
                    el.text = new
                    n += 1
        return n

    def pivot(root: ET.Element) -> int:
        n = 0
        for el in root.iter(_tag("worksheetSource")):
            if el.get("sheet", "").lower() == name.lower() and el.get("ref"):
                new = sh.sqref(el.get("ref"))
                if new and new != el.get("ref"):
                    el.set("ref", new)
                    n += 1
        return n

    for folder, fn in (("charts", chart), ("pivotCache", pivot), ("pivotCaches", pivot)):
        d = os.path.join(args.work_dir, "xl", folder)
        for fname in sorted(os.listdir(d)) if os.path.isdir(d) else []:
            is_cache = "Definition" in fname or folder == "charts"
            if fname.endswith(".xml") and is_cache:
                update(os.path.join(d, fname), fn)

    force_recalc(args.work_dir)

    print(f"\nTotal changes: {total}")
    if sh.broken:
        print(f"WARNING: {sh.broken} reference(s) pointed at deleted cells and are now #REF!")
    print("Not updated: Table[@Col] references, comments, picture and chart positions.")
    print(f"\nNext: python3 xlsx_pack.py {args.work_dir} output.xlsx, then formula_check.py output.xlsx")


if __name__ == "__main__":
    main()
