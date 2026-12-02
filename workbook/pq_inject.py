"""Embed a refreshable Power Query into an .xlsx written by openpyxl.

openpyxl can write an Excel table but not a Power Query. This adds the parts
Excel needs so that table becomes a query table fed by a Power Query (M) script:
    customXml/item1.xml (+itemProps1.xml, rels)  the DataMashup (M code, base64)
    xl/connections.xml                           the workbook connection
    xl/queryTables/queryTable1.xml               binds the connection to the table
    table XML  -> tableType="queryTable" + queryTableFieldId per column
    workbook.xml definedName ExternalData_1, rels, content types

The binary DataMashup layout ([MS-QDEFF]) and the constant parts below mirror
what Microsoft's own @microsoft/connected-workbooks library writes.

Usage (from build_workbook.py):
    inject(xlsx_path, table_name, query_name, m_code)              one query
    inject_many(xlsx_path, [(table_name, query_name, m_code), ...])  several queries
"""

import base64
import io
import re
import struct
import uuid
import zipfile
from datetime import datetime, timezone
from xml.sax.saxutils import escape

_CONST = {
    "content_types": "77u/PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0idXRmLTgiPz48VHlwZXMgeG1sbnM9Imh0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9wYWNrYWdlLzIwMDYvY29udGVudC10eXBlcyI+PERlZmF1bHQgRXh0ZW5zaW9uPSJ4bWwiIENvbnRlbnRUeXBlPSJ0ZXh0L3htbCIgLz48RGVmYXVsdCBFeHRlbnNpb249Im0iIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi94LW1zLW0iIC8+PC9UeXBlcz4=",
    "package_xml": "77u/PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0idXRmLTgiPz48UGFja2FnZSB4bWxuczp4c2Q9Imh0dHA6Ly93d3cudzMub3JnLzIwMDEvWE1MU2NoZW1hIiB4bWxuczp4c2k9Imh0dHA6Ly93d3cudzMub3JnLzIwMDEvWE1MU2NoZW1hLWluc3RhbmNlIj48VmVyc2lvbj4yLjk5LjIwMi4wPC9WZXJzaW9uPjxNaW5WZXJzaW9uPjIuMjEuMC4wPC9NaW5WZXJzaW9uPjxDdWx0dXJlPmVuLVVTPC9DdWx0dXJlPjwvUGFja2FnZT4=",
    "permissions": "77u/PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0idXRmLTgiPz48UGVybWlzc2lvbkxpc3QgeG1sbnM6eHNkPSJodHRwOi8vd3d3LnczLm9yZy8yMDAxL1hNTFNjaGVtYSIgeG1sbnM6eHNpPSJodHRwOi8vd3d3LnczLm9yZy8yMDAxL1hNTFNjaGVtYS1pbnN0YW5jZSI+PENhbkV2YWx1YXRlRnV0dXJlUGFja2FnZXM+ZmFsc2U8L0NhbkV2YWx1YXRlRnV0dXJlUGFja2FnZXM+PEZpcmV3YWxsRW5hYmxlZD50cnVlPC9GaXJld2FsbEVuYWJsZWQ+PC9QZXJtaXNzaW9uTGlzdD4=",
    "bindings": "AQAAANCMnd8BFdERjHoAwE/Cl+sBAAAAbOqSUq78gUaJQ0xHGPW6/gAAAAACAAAAAAADZgAAwAAAABAAAADNgAaq5FB1iyI7rZsE/GksAAAAAASAAACgAAAAEAAAAAfvuKZNnN/J5fgfAkNcUPJQAAAAg04IFU13XHotXQOEKUthDN4/cw8bi0Tsz3BflZQ90zh7nHVIpZ31RohYEY+qA6YWrRE8HMIJD/sVweE4sW2Lw6fdMp+2oxRW1QR+NbMSvhMUAAAA51MD4/KGQznLGggJWdgpaPFUDJs=",
}
_EMPTY_ZIP = b"PK\x05\x06" + b"\x00" * 18

NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _guid():
    return "{" + str(uuid.uuid4()).upper() + "}"


def _package(queries):
    """queries: [(query_name, m_code), ...] -> Formulas/Section1.m zip package."""
    body = "\r\n\r\n".join(f'shared #"{q}" = \r\n{code};' for q, code in queries)
    section = "section Section1;\r\n\r\n" + body
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as z:
        z.writestr("Config/Package.xml", base64.b64decode(_CONST["package_xml"]))
        z.writestr("[Content_Types].xml", base64.b64decode(_CONST["content_types"]))
        z.writestr("Formulas/Section1.m", section.encode("utf-8"))
        z.writestr(zipfile.ZipInfo("Formulas/"), b"")
    return buf.getvalue()


def _formula_items(query_name, table_name, columns, now):
    names = "[" + ",".join(f'"{c}"' for c in columns) + "]"
    idents = ",".join(f'"Section1/{query_name}/AutoRemovedColumns1.{{{c},{i}}}"' for i, c in enumerate(columns))
    rel = ('{"columnCount":%d,"keyColumnNames":[],"queryRelationships":[],"columnIdentities":[%s],'
           '"ColumnCount":%d,"KeyColumnNames":[],"ColumnIdentities":[%s],"RelationshipInfo":[]}'
           % (len(columns), idents, len(columns), idents))
    col_types = base64.b64encode(bytes([6] * len(columns))).decode()
    entries = [
        ("IsPrivate", "l0"), ("FillEnabled", "l1"), ("FillObjectType", "sTable"),
        ("FillToDataModelEnabled", "l0"), ("BufferNextRefresh", "l1"), ("ResultType", "sTable"),
        ("NameUpdatedAfterFill", "l0"), ("NavigationStepName", "sNavigation"),
        ("FillTarget", "s" + table_name), ("FilledCompleteResultToWorksheet", "l1"),
        ("AddedToDataModel", "l0"), ("FillCount", "l1"), ("FillErrorCode", "sUnknown"),
        ("FillErrorCount", "l0"), ("FillLastUpdated", "d" + now), ("FillColumnTypes", "s" + col_types),
        ("FillColumnNames", "s" + names), ("FillStatus", "sComplete"), ("RelationshipInfoContainer", "s" + rel),
    ]
    stable = "".join(f'<Entry Type="{t}" Value="{escape(v, {chr(34): "&quot;"})}"/>' for t, v in entries)
    return (f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{query_name}</ItemPath></ItemLocation>'
            f'<StableEntries>{stable}</StableEntries></Item>'
            f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{query_name}/Source</ItemPath></ItemLocation>'
            '<StableEntries/></Item>')


def _metadata(queries):
    """queries: [(query_name, table_name, columns), ...]"""
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.0000000Z")
    items = "".join(_formula_items(q, t, cols, now) for q, t, cols in queries)
    xml = ('<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" '
           'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Items>'
           '<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath/></ItemLocation><StableEntries/></Item>'
           + items + '</Items></LocalPackageMetadataFile>').encode("utf-8")
    return struct.pack("<i", 0) + struct.pack("<i", len(xml)) + xml + struct.pack("<i", len(_EMPTY_ZIP)) + _EMPTY_ZIP


def _datamashup(specs):
    """specs: [(query_name, table_name, columns, m_code), ...]"""
    pkg = _package([(q, code) for q, _, _, code in specs])
    perm = base64.b64decode(_CONST["permissions"])
    meta = _metadata([(q, t, cols) for q, t, cols, _ in specs])
    bind = base64.b64decode(_CONST["bindings"])
    blob = (struct.pack("<i", 0) + struct.pack("<i", len(pkg)) + pkg + struct.pack("<i", len(perm)) + perm
            + struct.pack("<i", len(meta)) + meta + struct.pack("<i", len(bind)) + bind)
    xml = ('<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">'
           + base64.b64encode(blob).decode() + "</DataMashup>")
    return xml.encode("utf-16")  # little-endian with BOM, as Excel writes it


def inject(xlsx_path, table_name, query_name, m_code, refresh_on_open=False):
    """One query (kept for callers of the original API)."""
    return inject_many(xlsx_path, [(table_name, query_name, m_code)], refresh_on_open)[0]


def _sheet_of_table(parts, table_name):
    table_part = None
    for n, data in parts.items():
        if n.startswith("xl/tables/table") and n.endswith(".xml") and f'name="{table_name}"' in data.decode("utf-8"):
            table_part = n
    if not table_part:
        raise ValueError(f"table {table_name} not found")
    table_file = table_part.rsplit("/", 1)[1]
    sheet_part = None
    for n, data in parts.items():
        if n.startswith("xl/worksheets/_rels/") and re.search(rb'Target="[^"]*/' + re.escape(table_file.encode()) + rb'"', data):
            sheet_part = "xl/worksheets/" + n.rsplit("/", 1)[1][:-5]
    if not sheet_part:
        raise ValueError("sheet owning the table not found")
    return table_part, table_file, sheet_part


def inject_many(xlsx_path, queries, refresh_on_open=False):
    """queries: [(table_name, query_name, m_code), ...]. Each table becomes a query table fed by
    its own Power Query; all queries share one DataMashup part, as Excel writes them."""
    with zipfile.ZipFile(xlsx_path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rol = "1" if refresh_on_open else "0"
    specs, connections, results = [], [], []
    wb = parts["xl/workbook.xml"].decode("utf-8")
    wb_rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    sheets = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)
    ct_add = ""
    names_add = ""

    for i, (table_name, query_name, m_code) in enumerate(queries, start=1):
        table_part, table_file, sheet_part = _sheet_of_table(parts, table_name)

        # --- table: mark as query table, give each column a query field id
        t = parts[table_part].decode("utf-8")
        columns = re.findall(r'<tableColumn [^>]*name="([^"]+)"', t)
        ref = re.search(r'<table [^>]*ref="([^"]+)"', t).group(1)
        t = re.sub(r"<table ", '<table tableType="queryTable" ', t, count=1)
        counter = iter(range(1, len(columns) + 1))

        def _col(m):
            k = next(counter)
            attrs = re.sub(r'\s(uniqueName|queryTableFieldId)="[^"]*"', "", m.group(1))
            return f'<tableColumn{attrs} uniqueName="{k}" queryTableFieldId="{k}"'
        t = re.sub(r"<tableColumn(\s[^>]*?)(?=\s*/?>)", _col, t)
        parts[table_part] = t.encode("utf-8")
        parts["xl/tables/_rels/" + table_file + ".rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" '
            f'Target="../queryTables/queryTable{i}.xml"/></Relationships>').encode("utf-8")

        # --- query table bound to connection i
        fields = "".join(f'<queryTableField id="{k}" name="{escape(c)}" tableColumnId="{k}"/>'
                         for k, c in enumerate(columns, start=1))
        parts[f"xl/queryTables/queryTable{i}.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr16" '
            'xmlns:xr16="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" '
            f'name="ExternalData_{i}" connectionId="{i}" xr16:uid="{_guid()}" autoFormatId="16" applyNumberFormats="0" '
            'applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
            f'applyWidthHeightFormats="0" refreshOnLoad="{rol}"><queryTableRefresh nextId="{len(columns) + 1}">'
            f'<queryTableFields count="{len(columns)}">{fields}</queryTableFields></queryTableRefresh></queryTable>'
        ).encode("utf-8")
        ct_add += (f'<Override PartName="/xl/queryTables/queryTable{i}.xml" '
                   'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>')
        connections.append(
            f'<connection id="{i}" xr16:uid="{_guid()}" keepAlive="1" name="Query - {escape(query_name)}" '
            f'description="Connection to the \'{escape(query_name)}\' query in the workbook." type="5" '
            'refreshedVersion="7" background="1" saveData="1">'
            f'<dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=&quot;{escape(query_name)}&quot;;" '
            f'command="SELECT * FROM [{escape(query_name)}]" refreshOnLoad="{rol}"/></connection>')
        specs.append((query_name, table_name, columns, m_code))

        # --- defined name ExternalData_i (local to the table's sheet)
        sheet_target = sheet_part.replace("xl/", "", 1)
        rid = re.search(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="/?(?:xl/)?' + re.escape(sheet_target) + '"', wb_rels)
        if not rid:
            rid = re.search(r'<Relationship[^>]*Target="/?(?:xl/)?' + re.escape(sheet_target) + r'"[^>]*Id="([^"]+)"', wb_rels)
        idx = [k for k, (_, r) in enumerate(sheets) if r == rid.group(1)][0]
        sheet_name = sheets[idx][0]
        a1, a2 = ref.split(":")
        absref = "$" + re.sub(r"(\d+)", r"$\1", a1) + ":$" + re.sub(r"(\d+)", r"$\1", a2)
        q = f"'{sheet_name}'" if re.search(r"[^A-Za-z0-9_]", sheet_name) else sheet_name
        names_add += f'<definedName name="ExternalData_{i}" localSheetId="{idx}" hidden="1">{escape(q)}!{absref}</definedName>'
        results.append({"table": table_part, "sheet": sheet_name, "columns": len(columns), "ref": ref, "query": query_name})

    parts["xl/connections.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr16" '
        'xmlns:xr16="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16">'
        + "".join(connections) + '</connections>').encode("utf-8")

    # --- DataMashup custom XML part (all queries)
    parts["customXml/item1.xml"] = _datamashup(specs)
    parts["customXml/itemProps1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="no"?>'
        f'<ds:datastoreItem ds:itemID="{_guid()}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        '<ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>'
    ).encode("utf-8")
    parts["customXml/_rels/item1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" '
        'Target="itemProps1.xml"/></Relationships>').encode("utf-8")

    # --- workbook rels
    add = (f'<Relationship Id="rIdPQconn" Type="{NS_REL}/connections" Target="connections.xml"/>'
           f'<Relationship Id="rIdPQmashup" Type="{NS_REL}/customXml" Target="../customXml/item1.xml"/>')
    parts["xl/_rels/workbook.xml.rels"] = wb_rels.replace("</Relationships>", add + "</Relationships>").encode("utf-8")

    # --- content types
    ct = parts["[Content_Types].xml"].decode("utf-8")
    ct_add = ('<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>'
              + ct_add +
              '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>')
    parts["[Content_Types].xml"] = ct.replace("</Types>", ct_add + "</Types>").encode("utf-8")

    # --- defined names
    if "<definedNames>" in wb:
        wb = wb.replace("<definedNames>", "<definedNames>" + names_add, 1)
    elif "<definedNames/>" in wb:
        wb = wb.replace("<definedNames/>", f"<definedNames>{names_add}</definedNames>", 1)
    else:
        wb = re.sub(r"(</sheets>)", r"\1<definedNames>" + names_add.replace("\\", "\\\\") + "</definedNames>", wb, count=1)
    parts["xl/workbook.xml"] = wb.encode("utf-8")

    # --- write back ([Content_Types].xml first)
    order = ["[Content_Types].xml"] + [n for n in parts if n != "[Content_Types].xml"]
    tmp = str(xlsx_path) + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in order:
            z.writestr(n, parts[n])
    import os
    os.replace(tmp, xlsx_path)
    return results
