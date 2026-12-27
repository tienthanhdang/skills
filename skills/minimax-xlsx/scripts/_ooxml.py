# SPDX-License-Identifier: MIT
"""Shared helpers for the xlsx scripts: safe XML round-trips and part lookup."""

import os
import posixpath
import re
import xml.etree.ElementTree as ET

NS_SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_SST_REL = NS_REL + "/sharedStrings"
_SST_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"


def _tag(local: str) -> str:
    return f"{{{NS_SS}}}{local}"


def parse(path: str) -> ET.ElementTree:
    """Parse XML and keep the file's own namespace prefixes for write()."""
    declared = {}
    for _, (prefix, uri) in ET.iterparse(path, events=["start-ns"]):
        declared.setdefault(prefix, uri)
    for prefix, uri in declared.items():
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass  # reserved ns0-style prefix
    tree = ET.parse(path)
    tree.declared_ns = declared
    return tree


def write(tree: ET.ElementTree, path: str) -> None:
    """Write XML without losing namespace declarations.

    ElementTree drops declarations it considers unused, but mc:Ignorable names
    prefixes in its value. Excel refuses a file whose Ignorable prefixes are
    not declared, so the original declarations are put back on the root.
    """
    text = ET.tostring(tree.getroot(), encoding="unicode")
    m = re.match(r"<[^>]*>", text)
    head = m.group(0)
    extra = ""
    for prefix, uri in getattr(tree, "declared_ns", {}).items():
        attr = f"xmlns:{prefix}" if prefix else "xmlns"
        if not re.search(rf"\s{re.escape(attr)}=", head):
            if not prefix:
                continue  # never change the default namespace
            extra += f' {attr}="{uri}"'
    if extra:
        cut = -2 if head.endswith("/>") else -1
        text = head[:cut].rstrip() + extra + head[cut:] + text[m.end():]
    with open(path, "w", encoding="utf-8") as fh:
        fh.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + text + "\n")


def resolve_target(target: str, base: str = "xl") -> str:
    """Package path of a relationship Target, which may be absolute or relative."""
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(base, target))


def list_sheets(work_dir: str) -> list[tuple[str, str]]:
    """[(sheet name, file path)] in workbook order; chart sheets included."""
    rels = {}
    for rel in ET.parse(os.path.join(work_dir, "xl", "_rels", "workbook.xml.rels")).getroot():
        rels[rel.get("Id")] = resolve_target(rel.get("Target", ""))
    out = []
    for s in ET.parse(os.path.join(work_dir, "xl", "workbook.xml")).getroot().iter(_tag("sheet")):
        part = rels.get(s.get(f"{{{NS_REL}}}id"))
        if part:
            out.append((s.get("name", ""), os.path.join(work_dir, *part.split("/"))))
    return out


def find_sheet(work_dir: str, name: str | None) -> tuple[str, str]:
    sheets = list_sheets(work_dir)
    for sheet, path in sheets:
        if name is None or sheet == name:
            return sheet, path
    raise SystemExit(f"ERROR: Sheet not found: {name}. Sheets: {[s for s, _ in sheets]}")


def _ensure_shared_strings(work_dir: str) -> str:
    """Path of the shared string table; creates and registers it if absent."""
    rels_path = os.path.join(work_dir, "xl", "_rels", "workbook.xml.rels")
    rels = parse(rels_path)
    for rel in rels.getroot():
        if rel.get("Type", "").endswith("/sharedStrings"):
            return os.path.join(work_dir, *resolve_target(rel.get("Target", "")).split("/"))

    path = os.path.join(work_dir, "xl", "sharedStrings.xml")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(f'<sst xmlns="{NS_SS}" count="0" uniqueCount="0"/>\n')

    ids = {rel.get("Id") for rel in rels.getroot()}
    n = 1
    while f"rId{n}" in ids:
        n += 1
    ET.SubElement(rels.getroot(), f"{{{NS_PKG_REL}}}Relationship",
                  {"Id": f"rId{n}", "Type": _SST_REL, "Target": "sharedStrings.xml"})
    write(rels, rels_path)

    ct_path = os.path.join(work_dir, "[Content_Types].xml")
    ct = parse(ct_path)
    if not any(o.get("PartName") == "/xl/sharedStrings.xml" for o in ct.getroot()):
        ET.SubElement(ct.getroot(), f"{{{NS_CT}}}Override",
                      {"PartName": "/xl/sharedStrings.xml", "ContentType": _SST_CT})
        write(ct, ct_path)
    return path


def add_shared_string(work_dir: str, text: str) -> int:
    """Index of `text` in the shared string table, adding it if needed."""
    path = _ensure_shared_strings(work_dir)
    tree = parse(path)
    root = tree.getroot()
    items = root.findall(_tag("si"))
    root.set("count", str(int(root.get("count", len(items))) + 1))
    for idx, si in enumerate(items):
        t = si.find(_tag("t"))
        if t is not None and t.text == text:
            write(tree, path)
            return idx
    t = ET.SubElement(ET.SubElement(root, _tag("si")), _tag("t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    root.set("uniqueCount", str(len(items) + 1))
    write(tree, path)
    return len(items)


def drop_calc_chain(work_dir: str) -> None:
    """Remove calcChain.xml, which lists formula cells by address.

    A stale list makes Excel offer to repair the file; Excel rebuilds it on open.
    """
    path = os.path.join(work_dir, "xl", "calcChain.xml")
    if not os.path.isfile(path):
        return
    os.remove(path)
    for part, attr in (("xl/_rels/workbook.xml.rels", "Target"), ("[Content_Types].xml", "PartName")):
        full = os.path.join(work_dir, *part.split("/"))
        tree = parse(full)
        for el in list(tree.getroot()):
            if el.get(attr, "").endswith("calcChain.xml"):
                tree.getroot().remove(el)
        write(tree, full)


def force_recalc(work_dir: str) -> None:
    """Drop saved formula results and make Excel recalculate on open.

    After an edit the saved results are out of date, and most programs show
    them as they are.
    """
    drop_calc_chain(work_dir)
    for _, path in list_sheets(work_dir):
        tree = parse(path)
        changed = False
        for cell in tree.getroot().iter(_tag("c")):
            value = cell.find(_tag("v"))
            if value is not None and cell.find(_tag("f")) is not None:
                cell.remove(value)
                cell.attrib.pop("t", None)
                changed = True
        if changed:
            write(tree, path)

    path = os.path.join(work_dir, "xl", "workbook.xml")
    tree = parse(path)
    root = tree.getroot()
    calc = root.find(_tag("calcPr"))
    if calc is None:
        calc = ET.Element(_tag("calcPr"))
        before = {_tag(t) for t in ("definedNames", "externalReferences", "functionGroups", "sheets")}
        pos = max(i for i, el in enumerate(root) if el.tag in before) + 1
        root.insert(pos, calc)
    calc.set("fullCalcOnLoad", "1")
    write(tree, path)
