"""Extract both floating images (_images) and WPS/Excel DISPIMG cell images from an xlsx file."""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import posixpath
import sys
import xml.etree.ElementTree as ET
import zipfile

import openpyxl


def normalize_zip_target(target: str) -> str:
    t = target.strip().replace("\\", "/")
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    if t.startswith("xl/"):
        return posixpath.normpath(t)
    return posixpath.normpath(posixpath.join("xl", t))


def extract_dispimg_map(xlsx_path: str) -> dict[str, tuple[str, bytes]]:
    id_to_bytes: dict[str, tuple[str, bytes]] = {}
    with zipfile.ZipFile(xlsx_path) as z:
        names = set(z.namelist())
        if "xl/cellimages.xml" not in names or "xl/_rels/cellimages.xml.rels" not in names:
            return id_to_bytes
        rels_root = ET.fromstring(z.read("xl/_rels/cellimages.xml.rels"))
        rid_to_target: dict[str, str] = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rid and target:
                rid_to_target[rid] = normalize_zip_target(target)
        ci_root = ET.fromstring(z.read("xl/cellimages.xml"))
        for cell_img in ci_root:
            name = None
            embed_rid = None
            for elem in cell_img.iter():
                if elem.tag.endswith("cNvPr") and "name" in elem.attrib:
                    name = elem.attrib["name"]
                if elem.tag.endswith("blip"):
                    for k, v in elem.attrib.items():
                        if k.endswith("embed"):
                            embed_rid = v
            if name and embed_rid and embed_rid in rid_to_target:
                media_path = rid_to_target[embed_rid]
                if media_path in names:
                    ext = os.path.splitext(media_path)[1].lower() or ".png"
                    id_to_bytes[name] = (ext, z.read(media_path))
    return id_to_bytes


def has_floating_drawings(xlsx_path: str) -> bool:
    with zipfile.ZipFile(xlsx_path) as z:
        return any(n.startswith("xl/drawings/") and n.endswith(".xml") for n in z.namelist())


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract floating and DISPIMG images from Excel by row.")
    parser.add_argument("--excel", required=True, help="Path to .xlsx file")
    parser.add_argument("--sheet", default=None, help="Sheet name (default: active sheet)")
    parser.add_argument("--out-dir", required=True, help="Output directory for extracted images")
    args = parser.parse_args()

    if has_floating_drawings(args.excel) and importlib.util.find_spec("PIL") is None:
        print(
            "ERROR: Workbook contains floating drawings (xl/drawings/*.xml) but Pillow (PIL) is not installed "
            "in this Python environment. Re-run with system python that has Pillow installed.",
            file=sys.stderr,
        )
        return 1

    os.makedirs(args.out_dir, exist_ok=True)
    wb = openpyxl.load_workbook(args.excel, data_only=False)
    ws = wb[args.sheet] if args.sheet else wb.active

    float_by_row: dict[int, list[tuple[int, str, bytes]]] = {}
    for img in getattr(ws, "_images", []):
        anc = getattr(img, "anchor", None)
        frm = getattr(anc, "_from", None)
        if frm is not None and frm.row is not None:
            ext = "." + (getattr(img, "format", None) or "png").lower()
            float_by_row.setdefault(int(frm.row), []).append((int(frm.col or 0), ext, img._data()))

    dispimg_bytes = extract_dispimg_map(args.excel)
    rows = list(ws.iter_rows(values_only=True))

    manifest: dict[int, list[str]] = {}
    for r_idx, row in enumerate(rows):
        excel_row = r_idx + 1
        saved: list[str] = []

        if r_idx in float_by_row:
            for idx_img, (_, ext, data) in enumerate(sorted(float_by_row[r_idx], key=lambda x: x[0]), start=1):
                out_p = os.path.join(args.out_dir, f"row_{excel_row}_float_{idx_img}{ext}")
                with open(out_p, "wb") as f:
                    f.write(data)
                saved.append(out_p)

        for c_idx, val in enumerate(row, start=1):
            if isinstance(val, str) and "DISPIMG(" in val:
                parts = val.split('"')
                if len(parts) >= 2 and parts[1] in dispimg_bytes:
                    img_id = parts[1]
                    ext, data = dispimg_bytes[img_id]
                    out_p = os.path.join(args.out_dir, f"row_{excel_row}_col{c_idx}_{img_id}{ext}")
                    with open(out_p, "wb") as f:
                        f.write(data)
                    saved.append(out_p)

        if saved:
            manifest[excel_row] = saved

    print(json.dumps({"excel": args.excel, "sheet": ws.title, "rows_with_images": manifest}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
