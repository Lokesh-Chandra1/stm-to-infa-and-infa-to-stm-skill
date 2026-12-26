#!/usr/bin/env python3
"""
Convert an Informatica PowerCenter 10.x XML export (powrmart.dtd) into a
structured, styled multi-tab Excel STM workbook (.xlsx), plus optional
companion stm.yaml, STM.md, and field_mapping.csv files compatible with the
`stm-to-infa-xml` skill.

Usage:
    python xml_to_stm_xlsx.py --input path/to/export.xml --outdir path/to/out
    python xml_to_stm_xlsx.py --input path/to/export.xml --outdir path/to/out --emit-companion
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
import xml.etree.ElementTree as ET
from collections import defaultdict, deque
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import yaml


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
ALT_ROW_FILL = PatternFill("solid", fgColor="F5F8FC")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="1F2937")
BODY_FONT = Font(name="Calibri", size=10, color="1F2937")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
THIN_BORDER = Border(
    left=Side(style="thin", color="D1D5DB"),
    right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),
    bottom=Side(style="thin", color="D1D5DB"),
)


def strip_dtd(xml_text: str) -> str:
    """Remove DOCTYPE declarations so ElementTree parses without external DTD files."""
    return re.sub(r"<!DOCTYPE[^>]*>", "", xml_text, flags=re.IGNORECASE | re.DOTALL)


def safe_int(value: str | None, default: int = 0) -> int:
    try:
        return int(value) if value not in (None, "") else default
    except ValueError:
        return default


def parse_powrmart(xml_path: Path) -> dict:
    raw = xml_path.read_text(encoding="utf-8", errors="replace")
    root = ET.fromstring(strip_dtd(raw))
    repo_el = root.find("REPOSITORY")
    if repo_el is None:
        raise ValueError(f"No <REPOSITORY> element found in {xml_path}")

    repo = {
        "name": repo_el.get("NAME", ""),
        "database_type": repo_el.get("DATABASETYPE", ""),
        "codepage": repo_el.get("CODEPAGE", ""),
        "version": repo_el.get("VERSION", ""),
        "repository_version": root.get("REPOSITORY_VERSION", ""),
    }

    folders = []
    for folder_el in repo_el.findall("FOLDER"):
        folder_name = folder_el.get("NAME", "")
        sources = {}
        for s_el in folder_el.findall("SOURCE"):
            ff_el = s_el.find("FLATFILE")
            attrs = {a.get("NAME", ""): a.get("VALUE", "") for a in s_el.findall("TABLEATTRIBUTE")}
            fields = [
                {
                    "field_number": safe_int(f.get("FIELDNUMBER")),
                    "name": f.get("NAME", ""),
                    "datatype": f.get("DATATYPE", ""),
                    "precision": safe_int(f.get("PRECISION")),
                    "scale": safe_int(f.get("SCALE")),
                    "length": safe_int(f.get("LENGTH")),
                    "offset": safe_int(f.get("OFFSET")),
                    "nullable": f.get("NULLABLE", "") != "NOTNULL",
                    "key_type": f.get("KEYTYPE", ""),
                }
                for f in s_el.findall("SOURCEFIELD")
            ]
            sources[s_el.get("NAME", "")] = {
                "name": s_el.get("NAME", ""),
                "dbd_name": s_el.get("DBDNAME", ""),
                "database_type": s_el.get("DATABASETYPE", ""),
                "description": s_el.get("DESCRIPTION", ""),
                "flatfile": dict(ff_el.attrib) if ff_el is not None else {},
                "table_attributes": attrs,
                "fields": fields,
            }

        targets = {}
        for t_el in folder_el.findall("TARGET"):
            ff_el = t_el.find("FLATFILE")
            attrs = {a.get("NAME", ""): a.get("VALUE", "") for a in t_el.findall("TABLEATTRIBUTE")}
            fields = [
                {
                    "field_number": safe_int(f.get("FIELDNUMBER")),
                    "name": f.get("NAME", ""),
                    "datatype": f.get("DATATYPE", ""),
                    "precision": safe_int(f.get("PRECISION")),
                    "scale": safe_int(f.get("SCALE")),
                    "nullable": f.get("NULLABLE", "") != "NOTNULL",
                    "key_type": f.get("KEYTYPE", ""),
                }
                for f in t_el.findall("TARGETFIELD")
            ]
            targets[t_el.get("NAME", "")] = {
                "name": t_el.get("NAME", ""),
                "database_type": t_el.get("DATABASETYPE", ""),
                "description": t_el.get("DESCRIPTION", ""),
                "flatfile": dict(ff_el.attrib) if ff_el is not None else {},
                "table_attributes": attrs,
                "fields": fields,
            }

        workflows = []
        sessions_by_mapping: dict[str, dict] = {}
        for wf_el in folder_el.findall("WORKFLOW"):
            wf_attrs = {a.get("NAME", ""): a.get("VALUE", "") for a in wf_el.findall("ATTRIBUTE")}
            tasks = [
                {
                    "name": ti.get("NAME", ""),
                    "task_name": ti.get("TASKNAME", ""),
                    "type": ti.get("TASKTYPE", ""),
                    "enabled": ti.get("ISENABLED", "YES") == "YES",
                    "reusable": ti.get("REUSABLE", "NO") == "YES",
                }
                for ti in wf_el.findall("TASKINSTANCE")
            ]
            links = [
                {
                    "from": lk.get("FROMTASK", ""),
                    "to": lk.get("TOTASK", ""),
                    "condition": lk.get("CONDITION", ""),
                }
                for lk in wf_el.findall("WORKFLOWLINK")
            ]
            wf_sessions = []
            for sess_el in wf_el.findall("SESSION"):
                sess = parse_session(sess_el)
                wf_sessions.append(sess)
                sessions_by_mapping[sess["mapping_name"]] = {**sess, "workflow_name": wf_el.get("NAME", "")}
            workflows.append(
                {
                    "name": wf_el.get("NAME", ""),
                    "description": wf_el.get("DESCRIPTION", ""),
                    "server_name": wf_el.get("SERVERNAME", ""),
                    "domain_name": wf_el.get("SERVER_DOMAINNAME", ""),
                    "attributes": wf_attrs,
                    "tasks": tasks,
                    "links": links,
                    "sessions": wf_sessions,
                }
            )

        for sess_el in folder_el.findall("SESSION"):
            sess = parse_session(sess_el)
            sessions_by_mapping.setdefault(sess["mapping_name"], {**sess, "workflow_name": ""})

        mappings = []
        for m_el in folder_el.findall("MAPPING"):
            transforms = {}
            for tr_el in m_el.findall("TRANSFORMATION"):
                ports = {}
                for pf in tr_el.findall("TRANSFORMFIELD"):
                    ports[pf.get("NAME", "")] = {
                        "name": pf.get("NAME", ""),
                        "datatype": pf.get("DATATYPE", ""),
                        "precision": safe_int(pf.get("PRECISION")),
                        "scale": safe_int(pf.get("SCALE")),
                        "port_type": pf.get("PORTTYPE", ""),
                        "expression": pf.get("EXPRESSION", ""),
                        "default_value": pf.get("DEFAULTVALUE", ""),
                        "description": pf.get("DESCRIPTION", ""),
                    }
                attrs = {a.get("NAME", ""): a.get("VALUE", "") for a in tr_el.findall("TABLEATTRIBUTE")}
                transforms[tr_el.get("NAME", "")] = {
                    "name": tr_el.get("NAME", ""),
                    "type": tr_el.get("TYPE", ""),
                    "reusable": tr_el.get("REUSABLE", "NO") == "YES",
                    "description": tr_el.get("DESCRIPTION", ""),
                    "ports": ports,
                    "attributes": attrs,
                }

            instances = []
            inst_map = {}
            for i_el in m_el.findall("INSTANCE"):
                assoc = i_el.find("ASSOCIATED_SOURCE_INSTANCE")
                inst = {
                    "instance_id": safe_int(i_el.get("INSTANCEID")),
                    "name": i_el.get("NAME", ""),
                    "transformation_name": i_el.get("TRANSFORMATION_NAME", ""),
                    "transformation_type": i_el.get("TRANSFORMATION_TYPE", ""),
                    "type": i_el.get("TYPE", ""),
                    "dbd_name": i_el.get("DBDNAME", ""),
                    "associated_source_instance": assoc.get("NAME", "") if assoc is not None else "",
                }
                instances.append(inst)
                inst_map[inst["name"]] = inst

            connectors = [
                {
                    "from_instance": c.get("FROMINSTANCE", ""),
                    "from_instance_type": c.get("FROMINSTANCETYPE", ""),
                    "from_field": c.get("FROMFIELD", ""),
                    "to_instance": c.get("TOINSTANCE", ""),
                    "to_instance_type": c.get("TOINSTANCETYPE", ""),
                    "to_field": c.get("TOFIELD", ""),
                }
                for c in m_el.findall("CONNECTOR")
            ]

            tlo = [
                {
                    "order": safe_int(t.get("ORDER")),
                    "target_instance": t.get("TARGETINSTANCE", ""),
                }
                for t in m_el.findall("TARGETLOADORDER")
            ]

            mappings.append(
                {
                    "name": m_el.get("NAME", ""),
                    "description": m_el.get("DESCRIPTION", ""),
                    "is_valid": m_el.get("ISVALID", "") == "YES",
                    "transformations": transforms,
                    "instances": instances,
                    "instance_map": inst_map,
                    "connectors": connectors,
                    "target_load_order": tlo,
                    "session": sessions_by_mapping.get(m_el.get("NAME", ""), {}),
                }
            )

        folders.append(
            {
                "name": folder_name,
                "owner": folder_el.get("OWNER", ""),
                "shared": folder_el.get("SHARED", ""),
                "description": folder_el.get("DESCRIPTION", ""),
                "sources": sources,
                "targets": targets,
                "mappings": mappings,
                "workflows": workflows,
            }
        )

    return {"repository": repo, "folders": folders, "source_xml": str(xml_path)}


def parse_session(sess_el: ET.Element) -> dict:
    attrs = {a.get("NAME", ""): a.get("VALUE", "") for a in sess_el.findall("ATTRIBUTE")}
    extensions = []
    for ext in sess_el.findall("SESSIONEXTENSION"):
        ext_attrs = {a.get("NAME", ""): a.get("VALUE", "") for a in ext.findall("ATTRIBUTE")}
        cnx = ext.find("CONNECTIONREFERENCE")
        extensions.append(
            {
                "name": ext.get("NAME", ""),
                "type": ext.get("TYPE", ""),
                "subtype": ext.get("SUBTYPE", ""),
                "instance": ext.get("SINSTANCENAME", ""),
                "transformation_type": ext.get("TRANSFORMATIONTYPE", ""),
                "connection": cnx.get("CONNECTIONNAME", "") if cnx is not None else "",
                "attributes": ext_attrs,
            }
        )
    return {
        "name": sess_el.get("NAME", ""),
        "mapping_name": sess_el.get("MAPPINGNAME", ""),
        "reusable": sess_el.get("REUSABLE", "NO") == "YES",
        "attributes": attrs,
        "extensions": extensions,
    }


def trace_lineage(mapping: dict, folder: dict) -> list[dict]:
    """Trace every Target field backwards across connectors to its Source field(s)."""
    incoming: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for c in mapping["connectors"]:
        incoming[(c["to_instance"], c["to_field"])].append(c)

    inst_map = mapping["instance_map"]
    transforms = mapping["transformations"]
    rows: list[dict] = []
    rule_idx = 1

    target_instances = [i for i in mapping["instances"] if i["type"] == "TARGET"]
    for t_inst in target_instances:
        t_def = folder["targets"].get(t_inst["transformation_name"], {})
        for tf in t_def.get("fields", []):
            t_field = tf["name"]
            visited = set()
            queue = deque([(t_inst["name"], t_field, [])])
            src_hits = []
            exprs = []
            tr_chain_set = []
            intermediate = None

            while queue:
                cur_inst, cur_field, path = queue.popleft()
                key = (cur_inst, cur_field)
                if key in visited:
                    continue
                visited.add(key)
                preds = incoming.get(key, [])
                if not preds:
                    cur_meta = inst_map.get(cur_inst, {})
                    cur_tr = transforms.get(cur_meta.get("transformation_name", cur_inst), {})
                    cur_port = cur_tr.get("ports", {}).get(cur_field, {}) if cur_tr else {}
                    expr_txt = cur_port.get("expression", "")
                    internal_hops = []
                    if cur_tr and expr_txt:
                        for pname, pinfo in cur_tr.get("ports", {}).items():
                            if pname != cur_field and ("INPUT" in pinfo.get("port_type", "") or "LOCAL" in pinfo.get("port_type", "")):
                                if re.search(rf"\b{re.escape(pname)}\b", expr_txt):
                                    internal_hops.append(pname)
                    if internal_hops:
                        for hop in internal_hops:
                            queue.append((cur_inst, hop, [f"{cur_inst}.{hop}"] + path))
                        continue
                    if cur_inst != t_inst["name"] and cur_meta.get("type") == "SOURCE":
                        src_hits.append((cur_inst, cur_field, path))
                    continue
                for p in preds:
                    pi = p["from_instance"]
                    pf = p["from_field"]
                    p_meta = inst_map.get(pi, {})
                    p_type = p_meta.get("type", "")
                    tr_type = p_meta.get("transformation_type", p["from_instance_type"])
                    if p_type == "SOURCE":
                        src_hits.append((pi, pf, [f"{pi}.{pf}"] + path))
                    else:
                        tr_def = transforms.get(p_meta.get("transformation_name", pi), {})
                        port_def = tr_def.get("ports", {}).get(pf, {})
                        if intermediate is None and p_type == "TRANSFORMATION":
                            intermediate = {
                                "object": pi,
                                "port": pf,
                                "datatype": port_def.get("datatype", ""),
                                "precision": port_def.get("precision", 0),
                                "scale": port_def.get("scale", 0),
                            }
                        if port_def.get("expression"):
                            exprs.append(f"{pi}.{pf} = {port_def['expression']}")
                        label = f"{pi} ({tr_type})"
                        if label not in tr_chain_set:
                            tr_chain_set.append(label)
                        queue.append((pi, pf, [f"{pi}.{pf}"] + path))

            if not src_hits:
                src_hits = [("", "", [])]

            # Aggregate multiple source columns feeding one derived target port (e.g. NAME + DEPT -> FULL_LABEL)
            if len(src_hits) > 1 and len({s[0] for s in src_hits}) == 1:
                s_inst = src_hits[0][0]
                s_fields = ", ".join(dict.fromkeys(s[1] for s in src_hits))
                s_meta = inst_map.get(s_inst, {})
                s_def = folder["sources"].get(s_meta.get("transformation_name", s_inst), {})
                sf_def = next((f for f in s_def.get("fields", []) if f["name"] == src_hits[0][1]), {})
                src_hits = [(s_inst, s_fields, src_hits[0][2], sf_def, s_def)]
            else:
                enriched = []
                for s_inst, s_field, path in src_hits:
                    s_meta = inst_map.get(s_inst, {})
                    s_def = folder["sources"].get(s_meta.get("transformation_name", s_inst), {})
                    sf_def = next((f for f in s_def.get("fields", []) if f["name"] == s_field), {})
                    enriched.append((s_inst, s_field, path, sf_def, s_def))
                src_hits = enriched

            for s_inst, s_field, path, sf_def, s_def in src_hits:
                tr_types_only = {tr.split("(")[-1].rstrip(")") for tr in tr_chain_set}
                has_expr = bool(exprs) or any(t not in ("Source Qualifier", "") for t in tr_types_only)
                rule_type = "EXPRESSION" if exprs else ("TRANSFORM" if has_expr else ("DIRECT_MOVE" if s_field else "UNMAPPED"))
                expression = "; ".join(exprs) if exprs else (s_field if s_field else "")
                lineage_path = " -> ".join(path + [f"{t_inst['name']}.{t_field}"]) if path else f"{t_inst['name']}.{t_field}"

                rows.append(
                    {
                        "rule_id": f"FM-{rule_idx:03d}",
                        "source_object": s_inst,
                        "source_type": s_def.get("database_type", ""),
                        "source_field": s_field,
                        "source_datatype": sf_def.get("datatype", ""),
                        "source_precision": sf_def.get("precision", 0),
                        "source_scale": sf_def.get("scale", 0),
                        "source_nullable": "YES" if sf_def.get("nullable", True) else "NO",
                        "intermediate_object": intermediate["object"] if intermediate else "",
                        "intermediate_port": intermediate["port"] if intermediate else "",
                        "intermediate_datatype": intermediate["datatype"] if intermediate else "",
                        "intermediate_precision": intermediate["precision"] if intermediate else 0,
                        "intermediate_scale": intermediate["scale"] if intermediate else 0,
                        "transformation_chain": " -> ".join(reversed(tr_chain_set)),
                        "target_object": t_inst["name"],
                        "target_type": t_def.get("database_type", ""),
                        "target_field": t_field,
                        "target_datatype": tf.get("datatype", ""),
                        "target_precision": tf.get("precision", 0),
                        "target_scale": tf.get("scale", 0),
                        "target_nullable": "YES" if tf.get("nullable", True) else "NO",
                        "transformation_type": rule_type,
                        "expression": expression,
                        "lineage_path": lineage_path,
                        "business_rule": f"Reverse-engineered {rule_type.lower()} mapping from {s_inst}.{s_field} to {t_inst['name']}.{t_field}."
                        if s_field
                        else f"Unmapped or derived target field {t_inst['name']}.{t_field}.",
                    }
                )
                rule_idx += 1

    return rows


def style_sheet_table(ws, headers: list[str], data_rows: list[list], freeze: str = "A2") -> None:
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(data_rows, start=2):
        ws.append(row)
        fill = ALT_ROW_FILL if r_idx % 2 == 1 else None
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = BODY_FONT
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cell.border = THIN_BORDER
            if fill is not None:
                cell.fill = fill

    ws.freeze_panes = freeze
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(len(data_rows) + 1, 1)}"

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for row in data_rows[:200]:
            val = "" if row[col_idx - 1] is None else str(row[col_idx - 1])
            longest_line = max((len(line) for line in val.splitlines()), default=0)
            if longest_line > max_len:
                max_len = longest_line
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 12), 48)


def write_xlsx(parsed: dict, folder: dict, mapping: dict, fm_rows: list[dict], out_path: Path) -> None:
    wb = Workbook()
    repo = parsed["repository"]
    sess = mapping.get("session", {})
    wf_name = sess.get("workflow_name", "")

    # 1. Overview
    ws_ov = wb.active
    ws_ov.title = "Overview"
    ws_ov.merge_cells("A1:B1")
    title = ws_ov["A1"]
    title.value = f"Source-to-Target Mapping (STM) — {mapping['name']}"
    title.font = TITLE_FONT
    title.alignment = Alignment(vertical="center")
    ws_ov.row_dimensions[1].height = 28

    ov_items = [
        ("Generated At", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Source XML", parsed["source_xml"]),
        ("Repository", f"{repo['name']} (v{repo['repository_version']}, {repo['database_type']}, {repo['codepage']})"),
        ("Folder", folder["name"]),
        ("Mapping", mapping["name"]),
        ("Mapping Valid Flag", "YES" if mapping["is_valid"] else "NO"),
        ("Description", mapping["description"]),
        ("Session", sess.get("name", "")),
        ("Workflow", wf_name),
        ("Source Count", len(folder["sources"])),
        ("Target Count", len(folder["targets"])),
        ("Transformation Count", len(mapping["transformations"])),
        ("Connector Count", len(mapping["connectors"])),
        ("Field Mapping Rules", len(fm_rows)),
        ("Sources", ", ".join(folder["sources"].keys())),
        ("Targets", ", ".join(folder["targets"].keys())),
    ]
    for r_idx, (k, v) in enumerate(ov_items, start=3):
        ck = ws_ov.cell(row=r_idx, column=1, value=k)
        cv = ws_ov.cell(row=r_idx, column=2, value=v)
        ck.font = BOLD_FONT
        ck.fill = SUBHEADER_FILL
        ck.border = THIN_BORDER
        cv.font = BODY_FONT
        cv.border = THIN_BORDER
        cv.alignment = Alignment(wrap_text=True, vertical="top")
    ws_ov.column_dimensions["A"].width = 26
    ws_ov.column_dimensions["B"].width = 76

    # 2. Field Mapping
    ws_fm = wb.create_sheet("Field Mapping")
    fm_headers = [
        "Rule ID", "Source Object", "Source Type", "Source Field", "Source Datatype",
        "Source Precision", "Source Scale", "Source Nullable",
        "Transformation Chain", "Intermediate Port", "Transformation Type",
        "Expression", "Target Object", "Target Type", "Target Field",
        "Target Datatype", "Target Precision", "Target Scale", "Target Nullable",
        "Full Lineage Path", "Business Rule",
    ]
    fm_data = [
        [
            r["rule_id"], r["source_object"], r["source_type"], r["source_field"], r["source_datatype"],
            r["source_precision"], r["source_scale"], r["source_nullable"],
            r["transformation_chain"], r["intermediate_port"], r["transformation_type"],
            r["expression"], r["target_object"], r["target_type"], r["target_field"],
            r["target_datatype"], r["target_precision"], r["target_scale"], r["target_nullable"],
            r["lineage_path"], r["business_rule"],
        ]
        for r in fm_rows
    ]
    style_sheet_table(ws_fm, fm_headers, fm_data)

    # 3. Sources
    ws_src = wb.create_sheet("Sources")
    src_headers = ["Source Name", "Database Type", "DBD", "Field #", "Field Name", "Datatype", "Precision", "Scale", "Length", "Offset", "Nullable", "Key Type", "File/Table Options"]
    src_data = []
    for s in folder["sources"].values():
        opts = "; ".join(f"{k}={v}" for k, v in s["flatfile"].items() if v != "")
        for f in s["fields"]:
            src_data.append([
                s["name"], s["database_type"], s["dbd_name"], f["field_number"], f["name"],
                f["datatype"], f["precision"], f["scale"], f["length"], f["offset"],
                "YES" if f["nullable"] else "NO", f["key_type"], opts,
            ])
    style_sheet_table(ws_src, src_headers, src_data)

    # 4. Targets
    ws_tgt = wb.create_sheet("Targets")
    tgt_headers = ["Target Name", "Database Type", "Field #", "Field Name", "Datatype", "Precision", "Scale", "Nullable", "Key Type", "File/Table Options"]
    tgt_data = []
    for t in folder["targets"].values():
        opts = "; ".join(f"{k}={v}" for k, v in t["flatfile"].items() if v != "")
        for f in t["fields"]:
            tgt_data.append([
                t["name"], t["database_type"], f["field_number"], f["name"],
                f["datatype"], f["precision"], f["scale"],
                "YES" if f["nullable"] else "NO", f["key_type"], opts,
            ])
    style_sheet_table(ws_tgt, tgt_headers, tgt_data)

    # 5. Transformations
    ws_tr = wb.create_sheet("Transformations")
    tr_headers = ["Transformation", "Type", "Reusable", "Port Name", "Port Type", "Datatype", "Precision", "Scale", "Expression", "Default Value", "Key Attributes"]
    tr_data = []
    for tr in mapping["transformations"].values():
        key_attrs = "; ".join(f"{k}={v}" for k, v in tr["attributes"].items() if v not in ("", "NO", "0"))
        for p in tr["ports"].values():
            tr_data.append([
                tr["name"], tr["type"], "YES" if tr["reusable"] else "NO", p["name"], p["port_type"],
                p["datatype"], p["precision"], p["scale"], p["expression"], p["default_value"], key_attrs,
            ])
    style_sheet_table(ws_tr, tr_headers, tr_data)

    # 6. Connectors (lossless graph for AI round-trip)
    ws_cx = wb.create_sheet("Connectors")
    cx_headers = ["From Instance", "From Type", "From Field", "To Instance", "To Type", "To Field"]
    cx_data = [
        [c["from_instance"], c["from_instance_type"], c["from_field"], c["to_instance"], c["to_instance_type"], c["to_field"]]
        for c in mapping["connectors"]
    ]
    style_sheet_table(ws_cx, cx_headers, cx_data)

    # 7. Workflow & Session
    ws_wf = wb.create_sheet("Workflow & Session")
    wf_headers = ["Scope", "Object", "Category", "Key / From", "Value / To"]
    wf_data = []
    for wf in folder["workflows"]:
        wf_data.append(["Workflow", wf["name"], "Service", "Integration Service", wf["server_name"]])
        wf_data.append(["Workflow", wf["name"], "Domain", "Server Domain", wf["domain_name"]])
        for t in wf["tasks"]:
            wf_data.append(["Workflow", wf["name"], "Task", t["name"], f"{t['type']} (enabled={t['enabled']})"])
        for lk in wf["links"]:
            wf_data.append(["Workflow", wf["name"], "Link", lk["from"], f"-> {lk['to']} {lk['condition']}".strip()])
        for s in wf["sessions"]:
            for ext in s["extensions"]:
                ext_summary = "; ".join(f"{k}={v}" for k, v in ext["attributes"].items() if v != "")
                wf_data.append(["Session", s["name"], f"Extension:{ext['type']}", ext["instance"], f"{ext['name']} | cnx={ext['connection']} | {ext_summary}"])
    style_sheet_table(ws_wf, wf_headers, wf_data)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def write_companions(parsed: dict, folder: dict, mapping: dict, fm_rows: list[dict], outdir: Path) -> None:
    repo = parsed["repository"]
    sess = mapping.get("session", {})
    wf = next((w for w in folder["workflows"] if any(s["mapping_name"] == mapping["name"] for s in w["sessions"])), None)

    stm_doc = {
        "schema_version": "1.0.0",
        "metadata": {
            "stm_id": f"STM-{folder['name']}-{mapping['name']}",
            "title": mapping["name"],
            "status": "draft",
            "version": "1.0.0",
            "owner": folder.get("owner", ""),
            "description": mapping["description"] or f"Reverse-engineered from {parsed['source_xml']}",
            "created_date": dt.date.today().isoformat(),
            "tags": ["reverse-engineered", "powercenter-xml"],
        },
        "environment": {
            "platform": "Informatica PowerCenter",
            "version": "10.4.1",
            "domain": wf["domain_name"] if wf else "",
            "folder": folder["name"],
            "repository": repo,
            "integration_service": {"name": wf["server_name"] if wf else ""},
        },
        "sources": list(folder["sources"].values()),
        "targets": list(folder["targets"].values()),
        "mapping": {
            "name": mapping["name"],
            "pattern": "reverse_engineered",
            "transformations": list(mapping["transformations"].values()),
            "instances": mapping["instances"],
            "connectors": mapping["connectors"],
            "target_load_order": mapping["target_load_order"],
        },
        "field_mappings": [
            {
                "rule_id": r["rule_id"],
                "source": {
                    "object": r["source_object"],
                    "field": r["source_field"],
                    "datatype": r["source_datatype"],
                    "precision": r["source_precision"],
                    "scale": r["source_scale"],
                    "nullable": r["source_nullable"] == "YES",
                },
                "intermediate": {
                    "object": r["intermediate_object"],
                    "port": r["intermediate_port"],
                    "datatype": r["intermediate_datatype"],
                    "precision": r["intermediate_precision"],
                    "scale": r["intermediate_scale"],
                },
                "target": {
                    "object": r["target_object"],
                    "field": r["target_field"],
                    "datatype": r["target_datatype"],
                    "precision": r["target_precision"],
                    "scale": r["target_scale"],
                    "nullable": r["target_nullable"] == "YES",
                },
                "transformation_type": r["transformation_type"],
                "expression": r["expression"],
                "business_rule": r["business_rule"],
            }
            for r in fm_rows
        ],
        "session": {"name": sess.get("name", ""), "mapping_name": mapping["name"]},
        "workflow": {
            "name": wf["name"] if wf else "",
            "tasks": wf["tasks"] if wf else [],
            "links": wf["links"] if wf else [],
        },
        "verification": {
            "sample_input": "",
            "expected_output": "",
            "commands": {
                "export": f"pmrep objectexport -n {wf['name'] if wf else mapping['name']} -o {'workflow' if wf else 'mapping'} -f {folder['name']} -m -s -b -r -u export.xml"
            },
        },
    }
    (outdir / "stm.yaml").write_text(yaml.safe_dump(stm_doc, sort_keys=False, width=120), encoding="utf-8")

    # field_mapping.csv
    csv_cols = [
        "rule_id", "folder", "mapping", "source_object", "source_field", "source_datatype",
        "source_precision", "source_scale", "source_nullable", "transformation_chain",
        "target_object", "target_field", "target_datatype", "target_precision", "target_scale",
        "target_nullable", "transformation_type", "expression", "lineage_path", "business_rule",
    ]
    with (outdir / "field_mapping.csv").open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=csv_cols)
        w.writeheader()
        for r in fm_rows:
            w.writerow({**{k: r.get(k, "") for k in csv_cols}, "folder": folder["name"], "mapping": mapping["name"]})

    # STM.md with Mermaid lineage diagram
    edges = sorted({(c["from_instance"], c["to_instance"]) for c in mapping["connectors"]})
    mermaid_lines = ["```mermaid", "flowchart LR"]
    for a, b in edges:
        mermaid_lines.append(f'    {re.sub(r"[^A-Za-z0-9_]", "_", a)}["{a}"] --> {re.sub(r"[^A-Za-z0-9_]", "_", b)}["{b}"]')
    mermaid_lines.append("```")

    md = [
        f"# Source-to-Target Mapping: `{mapping['name']}`",
        "",
        f"> **Folder:** `{folder['name']}` · **Repository:** `{repo['name']}` · **Generated from:** `{Path(parsed['source_xml']).name}`  ",
        f"> **Excel STM:** `STM_{mapping['name']}.xlsx` · **Machine spec:** `stm.yaml` · **CSV matrix:** `field_mapping.csv`",
        "",
        "## Lineage Diagram",
        "",
        *mermaid_lines,
        "",
        "## Field-Level Mapping",
        "",
        "| Rule ID | Source | Type | Transformation Chain | Target | Type | Rule | Expression |",
        "| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |",
    ]
    for r in fm_rows:
        md.append(
            f"| `{r['rule_id']}` | `{r['source_object']}.{r['source_field']}` | `{r['source_datatype']}({r['source_precision']},{r['source_scale']})` "
            f"| `{r['transformation_chain']}` | `{r['target_object']}.{r['target_field']}` | `{r['target_datatype']}({r['target_precision']},{r['target_scale']})` "
            f"| `{r['transformation_type']}` | `{r['expression']}` |"
        )
    (outdir / "STM.md").write_text("\n".join(md) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Convert Informatica PowerCenter XML to STM Excel (.xlsx).")
    parser.add_argument("--input", "-i", required=True, help="Path to PowerCenter XML export file.")
    parser.add_argument("--outdir", "-o", required=True, help="Output directory for STM workbook (and companions).")
    parser.add_argument("--emit-companion", action="store_true", help="Also emit stm.yaml, STM.md, and field_mapping.csv.")
    args = parser.parse_args()

    xml_path = Path(args.input).resolve()
    outdir = Path(args.outdir).resolve()
    if not xml_path.exists():
        print(f"ERROR: Input XML not found: {xml_path}", file=sys.stderr)
        return 1

    parsed = parse_powrmart(xml_path)
    generated = []
    for folder in parsed["folders"]:
        for mapping in folder["mappings"]:
            fm_rows = trace_lineage(mapping, folder)
            xlsx_path = outdir / f"STM_{mapping['name']}.xlsx"
            write_xlsx(parsed, folder, mapping, fm_rows, xlsx_path)
            generated.append(xlsx_path)
            if args.emit_companion:
                write_companions(parsed, folder, mapping, fm_rows, outdir)
                generated.extend([outdir / "stm.yaml", outdir / "STM.md", outdir / "field_mapping.csv"])

    if not generated:
        print("WARNING: No <MAPPING> elements found in input XML.", file=sys.stderr)
        return 2

    print("Generated:")
    for p in generated:
        print(f"  - {p}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
