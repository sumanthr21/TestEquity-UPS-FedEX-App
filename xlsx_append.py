"""Append rows to one sheet of an .xlsx by editing the sheet XML directly.

Why not openpyxl? Saving with openpyxl drops charts, threaded comments and data-validation extensions,
and it is very slow on 40 MB sheets. Here every other part of the file is copied untouched, and the new
rows copy the cell styles of the sheet's current last row, so formatting stays identical.
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import date, datetime
from xml.sax.saxutils import escape

EXCEL_EPOCH = date(1899, 12, 30)
_BAD_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _sheet_part(z: zipfile.ZipFile, sheet_name: str) -> str:
    wb = z.read("xl/workbook.xml").decode("utf8")
    want = escape(sheet_name, {"'": "&apos;", '"': "&quot;"})
    rid = None
    for tag in re.findall(r"<sheet [^>]*>", wb):
        nm = re.search(r'name="([^"]*)"', tag).group(1)
        if nm in (want, sheet_name, sheet_name.replace("'", "&apos;")):
            rid = re.search(r'r:id="([^"]+)"', tag).group(1)
            break
    if rid is None:
        raise ValueError(f"Sheet {sheet_name!r} not found in master")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    for tag in re.findall(r"<Relationship [^>]*>", rels):
        if f'Id="{rid}"' in tag:
            target = re.search(r'Target="([^"]+)"', tag).group(1).lstrip("/")
            return target if target.startswith("xl/") else "xl/" + target
    raise ValueError("Sheet relationship not found")


def _cell(col: str, n: int, style: str | None, value, date_style: str | None) -> str | None:
    ref = f"{col}{n}"
    s = f' s="{style}"' if style else ""
    if value is None or value == "":
        return f"<c r=\"{ref}\"{s}/>" if style else None
    if isinstance(value, (datetime, date)):
        d = value.date() if isinstance(value, datetime) else value
        if date_style:
            s = f' s="{date_style}"'
        return f'<c r="{ref}"{s}><v>{(d - EXCEL_EPOCH).days}</v></c>'
    if isinstance(value, bool):
        return f'<c r="{ref}"{s} t="b"><v>{int(value)}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    text = escape(_BAD_XML.sub("", str(value)))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def append_rows(master_bytes: bytes, sheet_name: str, rows: list[dict], columns: str,
                style_alias: dict | None = None, date_style_from: dict | None = None,
                merge_cols: tuple[str, str] | None = None) -> bytes:
    """rows: list of {column_letter: value}.  columns: letters to write, in order (e.g. 'ABCDEF').
    style_alias: {'N': 'M'} -> column N copies the style of M when the last row has none.
    date_style_from: {'O': 'L'} -> dates written to O use the style of L (a real date format).
    merge_cols: ('M','Q') -> merge those columns on every new row."""
    if not rows:
        return master_bytes
    style_alias = style_alias or {}
    date_style_from = date_style_from or {}

    zin = zipfile.ZipFile(io.BytesIO(master_bytes))
    part = _sheet_part(zin, sheet_name)
    xml = zin.read(part).decode("utf8")

    i = xml.rfind('<row r="')
    last_no = int(re.match(r'<row r="(\d+)"', xml[i:i + 30]).group(1))
    last_row = xml[i: xml.find("</row>", i)]
    styles = {c: s for c, s in re.findall(r'<c r="([A-Z]+)\d+" s="(\d+)"', last_row)}

    def style_of(col):
        return styles.get(col) or styles.get(style_alias.get(col, ""))

    out = []
    for k, row in enumerate(rows, start=1):
        n = last_no + k
        cells = []
        for col in columns:
            ds = styles.get(date_style_from.get(col, "")) if col in date_style_from else None
            c = _cell(col, n, style_of(col), row.get(col), ds)
            if c:
                cells.append(c)
        out.append(f'<row r="{n}">' + "".join(cells) + "</row>")
    xml = xml[: xml.rfind("</sheetData>")] + "".join(out) + xml[xml.rfind("</sheetData>"):]
    last_new = last_no + len(rows)

    if merge_cols:
        merges = "".join(f'<mergeCell ref="{merge_cols[0]}{last_no + k}:{merge_cols[1]}{last_no + k}"/>'
                         for k in range(1, len(rows) + 1))
        m = re.search(r'<mergeCells count="(\d+)">', xml)
        if m:
            xml = xml.replace(m.group(0), f'<mergeCells count="{int(m.group(1)) + len(rows)}">' + merges, 1)

    xml = re.sub(r'<dimension ref="A1:([A-Z]+)\d+"/>', lambda d: f'<dimension ref="A1:{d.group(1)}{last_new}"/>',
                 xml, count=1)

    # make Excel recalculate every summary tab when the file is opened
    wb_xml = zin.read("xl/workbook.xml").decode("utf8")
    if "fullCalcOnLoad" not in wb_xml:
        wb_xml = re.sub(r"<calcPr([^>]*)/>", r'<calcPr\1 fullCalcOnLoad="1"/>', wb_xml, count=1)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = xml.encode("utf8")
            elif item.filename == "xl/workbook.xml":
                data = wb_xml.encode("utf8")
            zout.writestr(item, data)
    return buf.getvalue()
