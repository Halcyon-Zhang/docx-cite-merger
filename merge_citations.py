#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import re
import shutil
import zipfile
from pathlib import Path
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def wtag(local):
    return f"{{{W}}}{local}"


def collect_fields_in_para(para):
    fields = []
    depth = 0
    current = None

    for child in para:
        tag = child.tag

        if tag == wtag("r"):
            fldChars = child.findall(wtag("fldChar"))
            instrTexts = child.findall(wtag("instrText"))
            ts = child.findall(wtag("t"))

            if fldChars:
                ftype = fldChars[0].get(wtag("fldCharType"))
                if ftype == "begin":
                    depth += 1
                    if depth == 1:
                        current = {"runs": [child], "instr": "", "display_runs": [], "phase": "instr"}
                    else:
                        if current:
                            current["runs"].append(child)
                elif ftype == "separate":
                    if depth == 1 and current:
                        current["phase"] = "display"
                        current["runs"].append(child)
                    elif depth > 1 and current:
                        current["runs"].append(child)
                elif ftype == "end":
                    if depth == 1 and current:
                        current["runs"].append(child)
                        _finalize_field(current)
                        fields.append(current)
                        current = None
                    elif depth > 1 and current:
                        current["runs"].append(child)
                    depth = max(0, depth - 1)
            elif current is not None:
                current["runs"].append(child)
                if instrTexts and current["phase"] == "instr":
                    for it in instrTexts:
                        current["instr"] += it.text or ""
                if ts and current.get("phase") == "display":
                    current["display_runs"].append(child)

    return fields


def _finalize_field(f):
    instr = f["instr"].strip()
    m = re.search(r"REF\s+(_Ref\S+)", instr)
    f["is_ref"] = bool(m)
    f["ref_id"] = m.group(1) if m else None

    display_text = "".join(
        t.text or ""
        for run in f["display_runs"]
        for t in run.findall(wtag("t"))
    )
    nm = re.search(r"\[(\d+)\]", display_text)
    f["display_num"] = int(nm.group(1)) if nm else None


def group_consecutive(nums):
    if not nums:
        return []
    groups = []
    start = nums[0]
    end = nums[0]
    for n in nums[1:]:
        if n == end + 1:
            end = n
        else:
            groups.append((start, end))
            start = end = n
    groups.append((start, end))
    return groups


def format_merged(nums):
    groups = group_consecutive(nums)
    parts = []
    for s, e in groups:
        if e - s >= 2:
            parts.append(f"{s}-{e}")
        elif e - s == 1:
            parts.append(f"{s},{e}")
        else:
            parts.append(str(s))
    return "[" + ",".join(parts) + "]"


def process_paragraph(para):
    fields = collect_fields_in_para(para)
    ref_fields = [f for f in fields if f["is_ref"] and f["display_num"] is not None]

    if len(ref_fields) < 2:
        return 0

    children = list(para)

    def first_run_index(f):
        run = f["runs"][0]
        try:
            return children.index(run)
        except ValueError:
            return -1

    ref_fields.sort(key=first_run_index)

    def adjacent(f1, f2):
        i1 = children.index(f1["runs"][-1])
        i2 = children.index(f2["runs"][0])
        between = children[i1 + 1 : i2]
        for el in between:
            if el.tag != wtag("r"):
                return False
            ts = el.findall(wtag("t"))
            text = "".join(t.text or "" for t in ts).strip()
            if text:
                return False
        return True

    groups = []
    current_group = [ref_fields[0]]
    for f in ref_fields[1:]:
        if adjacent(current_group[-1], f):
            current_group.append(f)
        else:
            groups.append(current_group)
            current_group = [f]
    groups.append(current_group)

    modified = 0
    for group in groups:
        if len(group) < 2:
            continue

        nums = [f["display_num"] for f in group]
        nums_sorted = sorted(set(nums))
        merged_text = format_merged(nums_sorted)

        first = True
        for f in group:
            for run in f["display_runs"]:
                for t in run.findall(wtag("t")):
                    if first:
                        t.text = merged_text
                        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        first = False
                    else:
                        t.text = ""

        modified += 1
        nums_str = "".join(f"[{n}]" for n in nums)
        print(f"  merged: {nums_str} -> {merged_text}")

    return modified


def process_docx(src: Path, dst: Path, backup: bool = True):
    if backup:
        bak = src.with_stem(src.stem + "_backup")
        shutil.copy2(src, bak)
        print(f"Backup saved -> {bak}")

    shutil.copy2(src, dst)

    with zipfile.ZipFile(dst, "r") as zin:
        names = zin.namelist()
        contents = {name: zin.read(name) for name in names}

    xml_bytes = contents["word/document.xml"]
    tree = etree.fromstring(xml_bytes)

    body = tree.find(f"{{{W}}}body")
    paragraphs = body.findall(f".//{{{W}}}p")

    total_groups = 0
    total_paras = 0
    for para in paragraphs:
        n = process_paragraph(para)
        if n:
            total_groups += n
            total_paras += 1

    print(f"\n{total_paras} paragraph(s) modified, {total_groups} citation group(s) merged in total.")

    new_xml = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
    contents["word/document.xml"] = new_xml

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in contents.items():
            zout.writestr(name, data)

    print(f"Output -> {dst}")


def main():
    parser = argparse.ArgumentParser(
        description="Merge consecutive/non-consecutive Word cross-reference citations (e.g. [3][4][5] -> [3-5])."
    )
    parser.add_argument("input", help="Path to the input .docx file")
    parser.add_argument(
        "-o", "--output",
        help="Path to the output .docx file (default: <input>_merged.docx)",
        default=None,
    )
    parser.add_argument(
        "--no-backup",
        action="store_true",
        help="Skip creating a backup of the original file",
    )
    args = parser.parse_args()

    src = Path(args.input).resolve()
    if not src.exists():
        print(f"Error: file not found: {src}")
        return

    dst = Path(args.output).resolve() if args.output else src.with_stem(src.stem + "_merged")

    process_docx(src, dst, backup=not args.no_backup)


if __name__ == "__main__":
    main()
