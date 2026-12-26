#!/usr/bin/env python3
"""
Generate Informatica PowerCenter 10.4.1 DTD-compliant XML (<mapping>.xml and
import_control.xml) from a canonical stm.yaml file.

Supports:
  - Multiple Sources and Targets (Flat File / relational metadata)
  - Multiple Source Qualifiers (with ASSOCIATED_SOURCE_INSTANCE)
  - Expression
  - Filter (Filter Condition)
  - Joiner (Join Type, Join Condition)
  - Lookup Procedure (Lookup table name, Lookup condition)
  - Generic fallback for any other transformation type
  - Auto-generated <INSTANCE> elements with sequential INSTANCEIDs
  - Connector referential integrity validation (fail fast before writing XML)

Usage:
    python stm_to_xml.py --dir path/to/mapping_dir
    python stm_to_xml.py --dir path/to/mapping_dir --out-dir path/to/artifacts
"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import yaml

# Environment overrides (all optional). Resolution order for DTD paths:
# INFA_POWRMART_DTD / INFA_IMPCNTL_DTD > stm.yaml environment.dtd_paths >
# $INFA_HOME/server/bin/<file> > legacy author-lab default below.
# INFA_DOMAIN / INFA_REPO / INFA_IS, when set, override stm.yaml for
# domain, repository service, and Integration Service names.
LEGACY_INFA_HOME = "D:/Informatica/10.4.0"  # author's lab install (10.4.1)


def _default_dtd(env_var: str, filename: str) -> str:
    explicit = os.environ.get(env_var, "").strip()
    if explicit:
        return explicit
    infa_home = os.environ.get("INFA_HOME", "").strip().replace("\\", "/").rstrip("/")
    base = infa_home or LEGACY_INFA_HOME
    return f"{base}/server/bin/{filename}"


def _env_or(env_var: str, fallback: str) -> str:
    return os.environ.get(env_var, "").strip() or fallback


def _yes_no(val: Any, default: bool = False) -> str:
    if val is None or val == "":
        return "YES" if default else "NO"
    if isinstance(val, bool):
        return "YES" if val else "NO"
    return "YES" if str(val).strip().upper() in ("YES", "TRUE", "1", "Y") else "NO"


def _nullable_str(val: Any) -> str:
    return "NULL" if _yes_no(val, default=True) == "YES" else "NOTNULL"


def _add_table_attr(parent: ET.Element, name: str, value: Any) -> None:
    ET.SubElement(parent, "TABLEATTRIBUTE", {"NAME": name, "VALUE": str(value if value is not None else "")})


def _flatfile_attribs(opts: dict[str, Any], default_skip_rows: int = 0) -> dict[str, str]:
    return {
        "CODEPAGE": str(opts.get("codepage", "MS1252")),
        "CONSECDELIMITERSASONE": _yes_no(opts.get("consecutive_delimiters_as_one"), False),
        "DELIMITED": _yes_no(opts.get("delimited"), True),
        "DELIMITERS": str(opts.get("delimiter", ",")),
        "ESCAPE_CHARACTER": str(opts.get("escape_character", "")),
        "KEEPESCAPECHAR": "NO",
        "LINESEQUENTIAL": "NO",
        "MULTIDELIMITERSASAND": "NO",
        "NULLCHARTYPE": str(opts.get("null_char_type", "ASCII")),
        "NULL_CHARACTER": str(opts.get("null_character", "*")),
        "PADBYTES": str(opts.get("pad_bytes", 1)),
        "QUOTE_CHARACTER": str(opts.get("quote_character", "NONE")),
        "REPEATABLE": "NO",
        "ROWDELIMITER": str(opts.get("row_delimiter", "0")),
        "SKIPROWS": str(opts.get("skip_rows", default_skip_rows)),
        "STRIPTRAILINGBLANKS": _yes_no(opts.get("strip_trailing_blanks"), False),
    }


def _build_instances(stm: dict[str, Any]) -> list[dict[str, Any]]:
    existing_assoc = {
        i.get("name"): i.get("associated_source_instance")
        for i in stm.get("mapping", {}).get("instances", [])
        if i.get("name") and i.get("associated_source_instance")
    }
    instances: list[dict[str, Any]] = []
    next_id = 1

    for tgt in stm.get("targets", []):
        name = tgt.get("name", "")
        if not name:
            continue
        instances.append(
            {
                "instance_id": next_id,
                "name": name,
                "type": "TARGET",
                "transformation_type": "Target Definition",
            }
        )
        next_id += 1

    for src in stm.get("sources", []):
        name = src.get("name", "")
        if not name:
            continue
        dbd = src.get("dbd_name") or ("FlatFile" if src.get("database_type", "Flat File") == "Flat File" else src.get("database_type", ""))
        instances.append(
            {
                "instance_id": next_id,
                "name": name,
                "type": "SOURCE",
                "transformation_type": "Source Definition",
                "dbd_name": dbd,
            }
        )
        next_id += 1

    for tr in stm.get("mapping", {}).get("transformations", []):
        name = tr.get("name", "")
        if not name:
            continue
        inst: dict[str, Any] = {
            "instance_id": next_id,
            "name": name,
            "type": "TRANSFORMATION",
            "transformation_type": tr.get("type", ""),
        }
        assoc = tr.get("associated_source_instance") or existing_assoc.get(name)
        if assoc:
            inst["associated_source_instance"] = assoc
        instances.append(inst)
        next_id += 1

    return instances


def validate_connectors(stm: dict[str, Any], instances: list[dict[str, Any]]) -> list[str]:
    """Validate that every connector endpoint references a defined instance and field/port."""
    errors: list[str] = []
    inst_types = {i["name"]: i["transformation_type"] for i in instances}

    fields_by_inst: dict[str, set[str]] = {}
    for src in stm.get("sources", []):
        fields_by_inst[src["name"]] = {f["name"] for f in src.get("fields", []) if f.get("name")}
    for tgt in stm.get("targets", []):
        fields_by_inst[tgt["name"]] = {f["name"] for f in tgt.get("fields", []) if f.get("name")}
    for tr in stm.get("mapping", {}).get("transformations", []):
        ports = tr.get("ports", [])
        port_iter = ports.values() if isinstance(ports, dict) else ports
        fields_by_inst[tr["name"]] = {p["name"] for p in port_iter if p.get("name")}

    for idx, c in enumerate(stm.get("mapping", {}).get("connectors", []), start=1):
        fi = c.get("from_instance", "")
        ff = c.get("from_field", "")
        ti = c.get("to_instance", "")
        tf = c.get("to_field", "")
        if fi not in inst_types:
            errors.append(f"Connector #{idx}: unknown from_instance '{fi}'")
        elif ff and ff not in fields_by_inst.get(fi, set()):
            errors.append(f"Connector #{idx}: field/port '{ff}' not found on '{fi}'")
        if ti not in inst_types:
            errors.append(f"Connector #{idx}: unknown to_instance '{ti}'")
        elif tf and tf not in fields_by_inst.get(ti, set()):
            errors.append(f"Connector #{idx}: field/port '{tf}' not found on '{ti}'")
    return errors


def _emit_transformation_attrs(tr_el: ET.Element, tr: dict[str, Any]) -> None:
    tr_type = tr.get("type", "")
    attrs = dict(tr.get("attributes") or {})
    tracing = attrs.pop("tracing_level", "Normal")

    if tr_type == "Source Qualifier":
        _add_table_attr(tr_el, "Sql Query", attrs.pop("sql_query", ""))
        _add_table_attr(tr_el, "User Defined Join", attrs.pop("user_defined_join", ""))
        _add_table_attr(tr_el, "Source Filter", attrs.pop("source_filter", ""))
        _add_table_attr(tr_el, "Number Of Sorted Ports", attrs.pop("number_of_sorted_ports", 0))
        _add_table_attr(tr_el, "Tracing Level", tracing)
        _add_table_attr(tr_el, "Select Distinct", _yes_no(attrs.pop("select_distinct", False)))
        _add_table_attr(tr_el, "Is Partitionable", _yes_no(attrs.pop("is_partitionable", False)))
        _add_table_attr(tr_el, "Pre SQL", attrs.pop("pre_sql", ""))
        _add_table_attr(tr_el, "Post SQL", attrs.pop("post_sql", ""))
        _add_table_attr(tr_el, "Output is deterministic", _yes_no(attrs.pop("output_is_deterministic", False)))
        _add_table_attr(tr_el, "Output is repeatable", attrs.pop("output_is_repeatable", "Never"))
    elif tr_type == "Expression":
        _add_table_attr(tr_el, "Tracing Level", tracing)
    elif tr_type == "Filter":
        _add_table_attr(tr_el, "Filter Condition", attrs.pop("filter_condition", "TRUE"))
        _add_table_attr(tr_el, "Tracing Level", tracing)
    elif tr_type == "Joiner":
        _add_table_attr(tr_el, "Case Sensitive String Comparison", _yes_no(attrs.pop("case_sensitive_string_comparison", True), True))
        _add_table_attr(tr_el, "Cache Directory", attrs.pop("cache_directory", "$PMCacheDir"))
        _add_table_attr(tr_el, "Join Condition", attrs.pop("join_condition", ""))
        _add_table_attr(tr_el, "Join Type", attrs.pop("join_type", "Normal Join"))
        _add_table_attr(tr_el, "Null ordering in master", attrs.pop("null_ordering_in_master", "Null Is Highest Value"))
        _add_table_attr(tr_el, "Null ordering in detail", attrs.pop("null_ordering_in_detail", "Null Is Highest Value"))
        _add_table_attr(tr_el, "Tracing Level", tracing)
        _add_table_attr(tr_el, "Joiner Data Cache Size", attrs.pop("joiner_data_cache_size", "Auto"))
        _add_table_attr(tr_el, "Joiner Index Cache Size", attrs.pop("joiner_index_cache_size", "Auto"))
        _add_table_attr(tr_el, "Sorted Input", _yes_no(attrs.pop("sorted_input", False)))
        _add_table_attr(tr_el, "Master Sort Order", attrs.pop("master_sort_order", "Auto"))
    elif tr_type == "Lookup Procedure":
        _add_table_attr(tr_el, "Lookup Sql Override", attrs.pop("lookup_sql_override", ""))
        _add_table_attr(tr_el, "Lookup table name", attrs.pop("lookup_table_name", attrs.pop("lookup_table", "")))
        _add_table_attr(tr_el, "Lookup Source Filter", attrs.pop("lookup_source_filter", ""))
        _add_table_attr(tr_el, "Lookup caching enabled", _yes_no(attrs.pop("lookup_caching_enabled", True), True))
        _add_table_attr(tr_el, "Lookup policy on multiple match", attrs.pop("lookup_policy_on_multiple_match", "Use Any Value"))
        _add_table_attr(tr_el, "Lookup condition", attrs.pop("lookup_condition", ""))
        _add_table_attr(tr_el, "Connection Information", attrs.pop("connection_information", ""))
        _add_table_attr(tr_el, "Source Type", attrs.pop("source_type", "Database"))
        _add_table_attr(tr_el, "Recache if stale", _yes_no(attrs.pop("recache_if_stale", False)))
        _add_table_attr(tr_el, "Tracing Level", tracing)
        _add_table_attr(tr_el, "Lookup cache directory name", attrs.pop("lookup_cache_directory_name", "$PMCacheDir"))
        _add_table_attr(tr_el, "Lookup cache initialize", _yes_no(attrs.pop("lookup_cache_initialize", False)))
        _add_table_attr(tr_el, "Lookup cache persistent", _yes_no(attrs.pop("lookup_cache_persistent", False)))
        _add_table_attr(tr_el, "Lookup Data Cache Size", attrs.pop("lookup_data_cache_size", "Auto"))
        _add_table_attr(tr_el, "Lookup Index Cache Size", attrs.pop("lookup_index_cache_size", "Auto"))
        _add_table_attr(tr_el, "Dynamic Lookup Cache", _yes_no(attrs.pop("dynamic_lookup_cache", False)))
        _add_table_attr(tr_el, "Synchronize Dynamic Cache", _yes_no(attrs.pop("synchronize_dynamic_cache", False)))
        _add_table_attr(tr_el, "Output Old Value On Update", _yes_no(attrs.pop("output_old_value_on_update", False)))
        _add_table_attr(tr_el, "Update Dynamic Cache Condition", attrs.pop("update_dynamic_cache_condition", "TRUE"))
        _add_table_attr(tr_el, "Cache File Name Prefix", attrs.pop("cache_file_name_prefix", ""))
        _add_table_attr(tr_el, "Re-cache from lookup source", _yes_no(attrs.pop("re_cache_from_lookup_source", False)))
        _add_table_attr(tr_el, "Insert Else Update", _yes_no(attrs.pop("insert_else_update", False)))
        _add_table_attr(tr_el, "Update Else Insert", _yes_no(attrs.pop("update_else_insert", False)))
        _add_table_attr(tr_el, "Datetime Format", attrs.pop("datetime_format", ""))
        _add_table_attr(tr_el, "Thousand Separator", attrs.pop("thousand_separator", "None"))
        _add_table_attr(tr_el, "Decimal Separator", attrs.pop("decimal_separator", "."))
        _add_table_attr(tr_el, "Case Sensitive String Comparison", _yes_no(attrs.pop("case_sensitive_string_comparison", False)))
        _add_table_attr(tr_el, "Null ordering", attrs.pop("null_ordering", "Null Is Highest Value"))
        _add_table_attr(tr_el, "Sorted Input", _yes_no(attrs.pop("sorted_input", False)))
        _add_table_attr(tr_el, "Lookup source is static", _yes_no(attrs.pop("lookup_source_is_static", False)))
        _add_table_attr(tr_el, "Pre-build lookup cache", attrs.pop("pre_build_lookup_cache", "Auto"))
        _add_table_attr(tr_el, "Subsecond Precision", attrs.pop("subsecond_precision", 6))
    else:
        _add_table_attr(tr_el, "Tracing Level", tracing)

    # Emit any remaining custom attributes dynamically
    for k, v in attrs.items():
        if k == "associated_source_instance":
            continue
        pretty = " ".join(w.capitalize() for w in str(k).split("_"))
        _add_table_attr(tr_el, pretty, v)


def _indent_and_serialize(root: ET.Element, doctype_line: str) -> str:
    ET.indent(root, space="    ")
    body = ET.tostring(root, encoding="unicode")
    return f'<?xml version="1.0" encoding="UTF-8"?>\n{doctype_line}\n{body}\n'


def generate_powercenter_xml(stm: dict[str, Any]) -> tuple[str, str]:
    env = stm.get("environment", {})
    repo = env.get("repository", {})
    dtd_paths = env.get("dtd_paths", {})
    powrmart_dtd = os.environ.get("INFA_POWRMART_DTD", "").strip() or dtd_paths.get("powrmart") or _default_dtd("INFA_POWRMART_DTD", "powrmart.dtd")
    impcntl_dtd = os.environ.get("INFA_IMPCNTL_DTD", "").strip() or dtd_paths.get("impcntl") or _default_dtd("INFA_IMPCNTL_DTD", "impcntl.dtd")

    repo_name = _env_or("INFA_REPO", repo.get("name") or "PCRS")
    repo_ver = str(repo.get("repository_version", "188.97"))
    ver = str(repo.get("version", "188"))
    codepage = repo.get("codepage", "UTF-8")
    dbtype = repo.get("database_type", "Oracle")
    folder_name = env.get("folder", "TEST_FOLDER")
    domain_name = _env_or("INFA_DOMAIN", env.get("domain") or "Domain_INFA")
    _is_cfg = env.get("integration_service")
    _is_from_yaml = _is_cfg.get("name") if isinstance(_is_cfg, dict) else _is_cfg
    is_name = _env_or("INFA_IS", _is_from_yaml or "IS")
    owner = stm.get("metadata", {}).get("owner", "Administrator")

    instances = _build_instances(stm)
    conn_errors = validate_connectors(stm, instances)
    if conn_errors:
        raise ValueError("Connector validation failed:\n  - " + "\n  - ".join(conn_errors))

    creation_date = dt.datetime.now().strftime("%m/%d/%Y %H:%M:%S")
    pm = ET.Element("POWERMART", {"CREATION_DATE": creation_date, "REPOSITORY_VERSION": repo_ver})
    repo_el = ET.SubElement(pm, "REPOSITORY", {"NAME": repo_name, "VERSION": ver, "CODEPAGE": codepage, "DATABASETYPE": dbtype})
    folder_el = ET.SubElement(
        repo_el,
        "FOLDER",
        {
            "NAME": folder_name,
            "GROUP": "",
            "OWNER": owner,
            "SHARED": "NOTSHARED",
            "DESCRIPTION": stm.get("metadata", {}).get("title", ""),
            "PERMISSIONS": "rwx---r--",
            "UUID": "",
        },
    )

    # 1. Sources
    for src in stm.get("sources", []):
        s_dbtype = src.get("database_type", "Flat File")
        s_dbd = src.get("dbd_name") or ("FlatFile" if s_dbtype == "Flat File" else s_dbtype)
        src_el = ET.SubElement(
            folder_el,
            "SOURCE",
            {
                "BUSINESSNAME": "",
                "DATABASETYPE": s_dbtype,
                "DBDNAME": s_dbd,
                "DESCRIPTION": src.get("description", ""),
                "NAME": src["name"],
                "OBJECTVERSION": "1",
                "OWNERNAME": "",
                "VERSIONNUMBER": "1",
            },
        )
        if s_dbtype == "Flat File":
            ET.SubElement(src_el, "FLATFILE", _flatfile_attribs(src.get("file_options") or {}, default_skip_rows=1))
        t_attrs = src.get("table_attributes") or {}
        _add_table_attr(src_el, "Base Table Name", "")
        _add_table_attr(src_el, "Search Specification", "")
        _add_table_attr(src_el, "Sort Specification", "")
        _add_table_attr(src_el, "Datetime Format", t_attrs.get("datetime_format", "A  19 mm/dd/yyyy hh24:mi:ss"))
        _add_table_attr(src_el, "Thousand Separator", t_attrs.get("thousand_separator", "None"))
        _add_table_attr(src_el, "Decimal Separator", t_attrs.get("decimal_separator", "."))
        _add_table_attr(src_el, "Add Currently Processed Flat File Name Port", _yes_no(t_attrs.get("add_currently_processed_filename_port", False)))
        _add_table_attr(src_el, "Source TimeStamp", "")

        offset = 0
        for idx, f in enumerate(src.get("fields", []), start=1):
            prec = int(f.get("precision", 0))
            length = int(f.get("length", prec))
            f_off = int(f.get("offset", offset))
            offset = f_off + length
            ET.SubElement(
                src_el,
                "SOURCEFIELD",
                {
                    "BUSINESSNAME": "",
                    "DATATYPE": str(f.get("datatype", "string")),
                    "DESCRIPTION": "",
                    "FIELDNUMBER": str(f.get("field_number", idx)),
                    "FIELDPROPERTY": "0",
                    "FIELDTYPE": "ELEMITEM",
                    "HIDDEN": "NO",
                    "KEYTYPE": str(f.get("key_type", "NOT A KEY")),
                    "LENGTH": str(length),
                    "LEVEL": "0",
                    "NAME": f["name"],
                    "NULLABLE": _nullable_str(f.get("nullable", True)),
                    "OCCURS": "0",
                    "OFFSET": str(f_off),
                    "PHYSICALLENGTH": str(length),
                    "PHYSICALOFFSET": str(f_off),
                    "PICTURETEXT": "",
                    "PRECISION": str(prec),
                    "SCALE": str(f.get("scale", 0)),
                    "USAGE_FLAGS": "",
                },
            )

    # 2. Targets (STRICT DTD ORDER: FLATFILE -> TARGETFIELD* -> TABLEATTRIBUTE*)
    for tgt in stm.get("targets", []):
        t_dbtype = tgt.get("database_type", "Flat File")
        tgt_el = ET.SubElement(
            folder_el,
            "TARGET",
            {
                "BUSINESSNAME": "",
                "CONSTRAINT": "",
                "DATABASETYPE": t_dbtype,
                "DESCRIPTION": tgt.get("description", ""),
                "NAME": tgt["name"],
                "OBJECTVERSION": "1",
                "TABLEOPTIONS": "",
                "VERSIONNUMBER": "1",
            },
        )
        if t_dbtype == "Flat File":
            ET.SubElement(tgt_el, "FLATFILE", _flatfile_attribs(tgt.get("file_options") or {}, default_skip_rows=0))
        for idx, f in enumerate(tgt.get("fields", []), start=1):
            ET.SubElement(
                tgt_el,
                "TARGETFIELD",
                {
                    "BUSINESSNAME": "",
                    "DATATYPE": str(f.get("datatype", "string")),
                    "DESCRIPTION": "",
                    "FIELDNUMBER": str(f.get("field_number", idx)),
                    "KEYTYPE": str(f.get("key_type", "NOT A KEY")),
                    "NAME": f["name"],
                    "NULLABLE": _nullable_str(f.get("nullable", True)),
                    "PICTURETEXT": "",
                    "PRECISION": str(f.get("precision", 0)),
                    "SCALE": str(f.get("scale", 0)),
                },
            )
        t_attrs = tgt.get("table_attributes") or {}
        _add_table_attr(tgt_el, "Datetime Format", t_attrs.get("datetime_format", "A  19 mm/dd/yyyy hh24:mi:ss"))
        _add_table_attr(tgt_el, "Thousand Separator", t_attrs.get("thousand_separator", "None"))
        _add_table_attr(tgt_el, "Decimal Separator", t_attrs.get("decimal_separator", "."))
        _add_table_attr(tgt_el, "Line Endings", t_attrs.get("line_endings", "System default"))

    # 3. Mapping
    mapping = stm.get("mapping", {})
    mapping_name = mapping.get("name", "m_generated")
    map_el = ET.SubElement(
        folder_el,
        "MAPPING",
        {
            "DESCRIPTION": mapping.get("description", ""),
            "ISVALID": "YES",
            "NAME": mapping_name,
            "OBJECTVERSION": "1",
            "VERSIONNUMBER": "1",
        },
    )

    for tr in mapping.get("transformations", []):
        tr_el = ET.SubElement(
            map_el,
            "TRANSFORMATION",
            {
                "DESCRIPTION": tr.get("description", ""),
                "NAME": tr["name"],
                "OBJECTVERSION": "1",
                "REUSABLE": _yes_no(tr.get("reusable", False)),
                "TYPE": tr.get("type", ""),
                "VERSIONNUMBER": "1",
            },
        )
        ports = tr.get("ports", [])
        port_iter = ports.values() if isinstance(ports, dict) else ports
        for p in port_iter:
            pf_attrs = {
                "DATATYPE": str(p.get("datatype", "string")),
                "DEFAULTVALUE": str(p.get("default_value", "")),
                "DESCRIPTION": str(p.get("description", "")),
                "NAME": p["name"],
                "PICTURETEXT": "",
                "PORTTYPE": str(p.get("port_type", "INPUT/OUTPUT")),
                "PRECISION": str(p.get("precision", 0)),
                "SCALE": str(p.get("scale", 0)),
            }
            expr = p.get("expression")
            if expr not in (None, ""):
                pf_attrs["EXPRESSION"] = str(expr)
                pf_attrs["EXPRESSIONTYPE"] = "GENERAL"
            ET.SubElement(tr_el, "TRANSFORMFIELD", pf_attrs)
        _emit_transformation_attrs(tr_el, tr)

    inst_type_map = {i["name"]: i["transformation_type"] for i in instances}
    for inst in instances:
        i_attrs: dict[str, str] = {
            "DESCRIPTION": "",
            "INSTANCEID": str(inst["instance_id"]),
            "NAME": inst["name"],
            "TRANSFORMATION_NAME": inst["name"],
            "TRANSFORMATION_TYPE": inst["transformation_type"],
            "TYPE": inst["type"],
        }
        if inst["type"] == "SOURCE" and inst.get("dbd_name"):
            i_attrs["DBDNAME"] = inst["dbd_name"]
        if inst["type"] == "TRANSFORMATION":
            i_attrs["REUSABLE"] = "NO"
        inst_el = ET.SubElement(map_el, "INSTANCE", i_attrs)
        if inst.get("associated_source_instance"):
            ET.SubElement(inst_el, "ASSOCIATED_SOURCE_INSTANCE", {"NAME": inst["associated_source_instance"]})

    for conn in mapping.get("connectors", []):
        fi = conn["from_instance"]
        ti = conn["to_instance"]
        ET.SubElement(
            map_el,
            "CONNECTOR",
            {
                "FROMFIELD": conn.get("from_field", ""),
                "FROMINSTANCE": fi,
                "FROMINSTANCETYPE": inst_type_map[fi],
                "TOFIELD": conn.get("to_field", ""),
                "TOINSTANCE": ti,
                "TOINSTANCETYPE": inst_type_map[ti],
            },
        )

    tlo = mapping.get("target_load_order") or [
        {"order": idx, "target_instance": tgt["name"]} for idx, tgt in enumerate(stm.get("targets", []), start=1)
    ]
    for entry in tlo:
        ET.SubElement(
            map_el,
            "TARGETLOADORDER",
            {"ORDER": str(entry.get("order", 1)), "TARGETINSTANCE": entry["target_instance"]},
        )

    # 4. Workflow & Session (strict valid TASKINSTANCE attributes only)
    wf = stm.get("workflow", {})
    sess = stm.get("session", {})
    wf_name = wf.get("name", f"wf_{mapping_name}")
    sess_name = sess.get("name", f"s_{mapping_name}")
    wf_el = ET.SubElement(
        folder_el,
        "WORKFLOW",
        {
            "DESCRIPTION": wf.get("description", f"Run {mapping_name}"),
            "ISENABLED": "YES",
            "ISRUNNABLESERVICE": "NO",
            "ISSERVICE": "NO",
            "ISVALID": "YES",
            "NAME": wf_name,
            "REUSABLE_SCHEDULER": "NO",
            "SCHEDULERNAME": wf.get("scheduler", {}).get("name", "Scheduler"),
            "SERVERNAME": is_name,
            "SERVER_DOMAINNAME": domain_name,
            "SUSPEND_ON_ERROR": "NO",
            "TASKS_MUST_RUN_ON_SERVER": "NO",
            "VERSIONNUMBER": "1",
        },
    )
    sched_el = ET.SubElement(wf_el, "SCHEDULER", {"DESCRIPTION": "", "NAME": "Scheduler", "REUSABLE": "NO", "VERSIONNUMBER": "1"})
    ET.SubElement(sched_el, "SCHEDULEINFO", {"SCHEDULETYPE": "ONDEMAND"})
    ET.SubElement(wf_el, "TASK", {"DESCRIPTION": "", "NAME": "Start", "REUSABLE": "NO", "TYPE": "Start", "VERSIONNUMBER": "1"})
    sess_el = ET.SubElement(
        wf_el,
        "SESSION",
        {
            "DESCRIPTION": "",
            "ISVALID": "YES",
            "MAPPINGNAME": mapping_name,
            "NAME": sess_name,
            "REUSABLE": "NO",
            "SORTORDER": sess.get("sort_order", "Binary"),
            "VERSIONNUMBER": "1",
        },
    )

    # Emit SESSTRANSFORMATIONINST for targets, sources, and transformations
    src_by_name = {s["name"]: s for s in stm.get("sources", [])}
    tgt_by_name = {t["name"]: t for t in stm.get("targets", [])}
    sq_by_src = {
        i["associated_source_instance"]: i["name"]
        for i in instances
        if i.get("transformation_type") == "Source Qualifier" and i.get("associated_source_instance")
    }

    lookups_cfg = sess.get("lookups") or []
    lookup_map = {lk["instance"]: lk for lk in lookups_cfg if isinstance(lk, dict) and lk.get("instance")}
    for inst in instances:
        i_type = inst["type"]
        t_type = inst["transformation_type"]
        if i_type == "TARGET":
            sti = ET.SubElement(
                sess_el,
                "SESSTRANSFORMATIONINST",
                {
                    "ISREPARTITIONPOINT": "YES",
                    "PARTITIONTYPE": "PASS THROUGH",
                    "PIPELINE": "1",
                    "SINSTANCENAME": inst["name"],
                    "STAGE": "1",
                    "TRANSFORMATIONNAME": inst["name"],
                    "TRANSFORMATIONTYPE": t_type,
                },
            )
            tgt_def = tgt_by_name.get(inst["name"], {})
            if tgt_def.get("database_type", "Flat File") == "Flat File":
                ET.SubElement(sti, "FLATFILE", _flatfile_attribs(tgt_def.get("file_options") or {}, default_skip_rows=0))
        elif i_type == "SOURCE":
            sti = ET.SubElement(
                sess_el,
                "SESSTRANSFORMATIONINST",
                {
                    "ISREPARTITIONPOINT": "NO",
                    "PIPELINE": "0",
                    "SINSTANCENAME": inst["name"],
                    "STAGE": "0",
                    "TRANSFORMATIONNAME": inst["name"],
                    "TRANSFORMATIONTYPE": t_type,
                },
            )
            src_def = src_by_name.get(inst["name"], {})
            if src_def.get("database_type", "Flat File") == "Flat File":
                ET.SubElement(sti, "FLATFILE", _flatfile_attribs(src_def.get("file_options") or {}, default_skip_rows=1))
        else:
            is_rp = "YES" if t_type in ("Source Qualifier", "Joiner") else "NO"
            attrs_sti = {
                "ISREPARTITIONPOINT": is_rp,
                "PIPELINE": "1",
                "SINSTANCENAME": inst["name"],
                "STAGE": "2",
                "TRANSFORMATIONNAME": inst["name"],
                "TRANSFORMATIONTYPE": t_type,
            }
            if is_rp == "YES":
                attrs_sti["PARTITIONTYPE"] = "HASH AUTO KEYS" if t_type == "Joiner" else "PASS THROUGH"
            sti = ET.SubElement(sess_el, "SESSTRANSFORMATIONINST", attrs_sti)
            if t_type == "Lookup Procedure" and inst["name"] in lookup_map:
                lk = lookup_map[inst["name"]]
                ET.SubElement(sti, "FLATFILE", _flatfile_attribs({"skip_rows": lk.get("skip_rows", 1)}, default_skip_rows=1))

    # Emit SESSIONEXTENSION for Writers (supports single `writer` or list `writers`)
    writers = sess.get("writers") or ([sess["writer"]] if sess.get("writer") else [])
    writer_map = {w["instance"]: w for w in writers if isinstance(w, dict) and w.get("instance")}
    for tgt in stm.get("targets", []):
        tname = tgt["name"]
        if tgt.get("database_type", "Flat File") == "Flat File":
            w = writer_map.get(tname, {})
            se = ET.SubElement(
                sess_el,
                "SESSIONEXTENSION",
                {
                    "NAME": "File Writer",
                    "SINSTANCENAME": tname,
                    "SUBTYPE": "File Writer",
                    "TRANSFORMATIONTYPE": "Target Definition",
                    "TYPE": "WRITER",
                },
            )
            ET.SubElement(se, "CONNECTIONREFERENCE", {"CNXREFNAME": "Connection", "CONNECTIONNAME": "", "CONNECTIONNUMBER": "1", "CONNECTIONSUBTYPE": "", "CONNECTIONTYPE": "", "VARIABLE": ""})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Merge Type", "VALUE": "No Merge"})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Merge File Directory", "VALUE": str(w.get("output_file_directory", "$PMTargetFileDir\\"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Merge File Name", "VALUE": f"{tname.lower()}.out"})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Append if Exists", "VALUE": _yes_no(w.get("append_if_exists", False))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Create Target Directory", "VALUE": "NO"})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Header Options", "VALUE": str(w.get("header_options", "Output Field Names"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Header Command", "VALUE": ""})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Footer Command", "VALUE": ""})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Output Type", "VALUE": str(w.get("output_type", "File"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Merge Command", "VALUE": ""})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Output file directory", "VALUE": str(w.get("output_file_directory", "$PMTargetFileDir\\"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Output filename", "VALUE": str(w.get("output_filename", f"{tname.lower()}.csv"))})

    # Emit SESSIONEXTENSION for Readers (supports single `reader` or list `readers`)
    readers = sess.get("readers") or ([sess["reader"]] if sess.get("reader") else [])
    reader_map = {r["instance"]: r for r in readers if isinstance(r, dict) and r.get("instance")}
    for src in stm.get("sources", []):
        sname = src["name"]
        if src.get("database_type", "Flat File") == "Flat File":
            r = reader_map.get(sname, {})
            sq_name = sq_by_src.get(sname, "")
            se_attrs = {
                "NAME": "File Reader",
                "SINSTANCENAME": sname,
                "SUBTYPE": "File Reader",
                "TRANSFORMATIONTYPE": "Source Definition",
                "TYPE": "READER",
            }
            if sq_name:
                se_attrs["DSQINSTNAME"] = sq_name
                se_attrs["DSQINSTTYPE"] = "Source Qualifier"
            se = ET.SubElement(sess_el, "SESSIONEXTENSION", se_attrs)
            ET.SubElement(se, "CONNECTIONREFERENCE", {"CNXREFNAME": "Connection", "CONNECTIONNAME": "", "CONNECTIONNUMBER": "1", "CONNECTIONSUBTYPE": "", "CONNECTIONTYPE": "", "VARIABLE": ""})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Input Type", "VALUE": str(r.get("input_type", "File"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Concurrent read partitioning", "VALUE": "Optimize throughput"})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Command Type", "VALUE": "Command generating data"})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Source file directory", "VALUE": str(r.get("source_file_directory", "$PMSourceFileDir\\"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Source filename", "VALUE": str(r.get("source_filename", f"{sname.lower()}.csv"))})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Command", "VALUE": ""})
            ET.SubElement(se, "ATTRIBUTE", {"NAME": "Source filetype", "VALUE": str(r.get("source_filetype", "Direct"))})
            if sq_name:
                ET.SubElement(
                    sess_el,
                    "SESSIONEXTENSION",
                    {
                        "NAME": "File Reader",
                        "SINSTANCENAME": sq_name,
                        "SUBTYPE": "File Reader",
                        "TRANSFORMATIONTYPE": "Source Qualifier",
                        "TYPE": "READER",
                    },
                )

    # Emit SESSIONEXTENSION for Flat File Lookups
    for lk in lookups_cfg:
        if isinstance(lk, dict) and lk.get("instance"):
            se_lk = ET.SubElement(
                sess_el,
                "SESSIONEXTENSION",
                {
                    "NAME": "Flat File Lookup",
                    "SINSTANCENAME": lk["instance"],
                    "SUBTYPE": "Flat File Lookup",
                    "TRANSFORMATIONTYPE": "Lookup Procedure",
                    "TYPE": "LOOKUPEXTENSION",
                },
            )
            ET.SubElement(se_lk, "ATTRIBUTE", {"NAME": "Lookup source file directory", "VALUE": str(lk.get("source_file_directory", "$PMSourceFileDir\\"))})
            ET.SubElement(se_lk, "ATTRIBUTE", {"NAME": "Lookup source filename", "VALUE": str(lk.get("source_filename", ""))})
            ET.SubElement(se_lk, "ATTRIBUTE", {"NAME": "Lookup source filetype", "VALUE": str(lk.get("source_filetype", "Direct"))})

    # Standard SESSION attributes
    for aname, aval in [
        ("General Options", ""),
        ("Write Backward Compatible Session Log File", "NO"),
        ("Session Log File Name", sess.get("log_file_name", f"{sess_name}.log")),
        ("Session Log File directory", sess.get("log_file_dir", "$PMSessionLogDir\\")),
        ("Parameter Filename", ""),
        ("Enable Test Load", "NO"),
        ("$Source connection value", ""),
        ("$Target connection value", ""),
        ("Treat source rows as", sess.get("treat_source_rows_as", "Insert")),
        ("Commit Type", sess.get("commit_type", "Target")),
        ("Commit Interval", str(sess.get("commit_interval", 10000))),
        ("Commit On End Of File", _yes_no(sess.get("commit_on_eof", True), True)),
        ("Rollback Transactions on Errors", "NO"),
        ("Recovery Strategy", "Fail task and continue workflow"),
        ("Collect performance data", "NO"),
        ("Enable cross schema pushdown", "NO"),
        ("Stop on errors", "0"),
        ("Override tracing", "Normal"),
        ("On Stored Procedure Error", "Stop"),
        ("On Pre-session command task", "OK"),
        ("On Post-session command task", "OK"),
        ("Save session log by", "Session runs"),
        ("Save session log for these runs", "0"),
        ("Save session log for these hours", "0"),
    ]:
        ET.SubElement(sess_el, "ATTRIBUTE", {"NAME": aname, "VALUE": str(aval)})

    for task in wf.get("tasks") or [
        {"name": "Start", "type": "Start", "enabled": True},
        {"name": sess_name, "type": "Session", "enabled": True},
    ]:
        t_name = task["name"]
        t_type = task["type"]
        ET.SubElement(
            wf_el,
            "TASKINSTANCE",
            {
                "DESCRIPTION": "",
                "ISENABLED": _yes_no(task.get("enabled", True), True),
                "NAME": t_name,
                "REUSABLE": "NO",
                "TASKNAME": t_name,
                "TASKTYPE": t_type,
                "TREAT_INPUTLINK_AS_AND": "NO",
            },
        )
    for link in wf.get("links") or [{"from": "Start", "to": sess_name, "condition": ""}]:
        ET.SubElement(
            wf_el,
            "WORKFLOWLINK",
            {"CONDITION": link.get("condition", ""), "FROMTASK": link["from"], "TOTASK": link["to"]},
        )

    # Standard WORKFLOW attributes
    for aname, aval in [
        ("Parameter Filename", ""),
        ("Write Backward Compatible Workflow Log File", "NO"),
        ("Workflow Log File Name", wf.get("log_file_name", f"{wf_name}.log")),
        ("Workflow Log File directory", wf.get("log_file_dir", "$PMWorkflowLogDir\\")),
        ("Save Workflow log by", "By run"),
        ("Save workflow log for these runs", "0"),
        ("Save workflow log for these hours", "0"),
        ("Save workflow log for these days", "0"),
        ("Service Name", is_name),
        ("Enable HA recovery", "NO"),
        ("Enable SOA recovery", "NO"),
        ("Allow Concurrent Run", "NO"),
    ]:
        ET.SubElement(wf_el, "ATTRIBUTE", {"NAME": aname, "VALUE": str(aval)})

    mapping_xml = _indent_and_serialize(pm, f'<!DOCTYPE POWERMART SYSTEM "{powrmart_dtd}">')

    # import_control.xml
    ic = ET.Element("IMPORTPARAMS", {"CHECKIN_AFTER_IMPORT": "NO"})
    ET.SubElement(
        ic,
        "FOLDERMAP",
        {
            "SOURCEFOLDERNAME": folder_name,
            "SOURCEREPOSITORYNAME": repo_name,
            "TARGETFOLDERNAME": folder_name,
            "TARGETREPOSITORYNAME": repo_name,
        },
    )
    rc = ET.SubElement(ic, "RESOLVECONFLICT")
    ET.SubElement(rc, "TYPEOBJECT", {"OBJECTTYPENAME": "ALL", "RESOLUTION": "REPLACE"})
    import_xml = _indent_and_serialize(ic, f'<!DOCTYPE IMPORTPARAMS SYSTEM "{impcntl_dtd}">')

    return mapping_xml, import_xml


def main() -> int:
    ap = argparse.ArgumentParser(description="Generate PowerCenter 10.4.1 XML artifacts from stm.yaml.")
    ap.add_argument("--dir", "-d", required=True, help="Mapping STM directory containing stm.yaml")
    ap.add_argument("--out-dir", "-o", default="", help="Optional output directory (defaults to <dir>/artifacts)")
    args = ap.parse_args()

    mapping_dir = Path(args.dir).resolve()
    stm_path = mapping_dir / "stm.yaml"
    if not stm_path.exists():
        print(f"ERROR: stm.yaml not found in {mapping_dir}", file=sys.stderr)
        return 1

    try:
        stm = yaml.safe_load(stm_path.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        print(f"ERROR: Invalid YAML in {stm_path.name}: {exc}", file=sys.stderr)
        return 1
    if not isinstance(stm, dict) or not stm:
        print(f"ERROR: {stm_path.name} is empty or root element is not a mapping object.", file=sys.stderr)
        return 1

    out_dir = Path(args.out_dir).resolve() if args.out_dir else (mapping_dir / "artifacts")
    out_dir.mkdir(parents=True, exist_ok=True)

    mapping_name = stm.get("mapping", {}).get("name", mapping_dir.name)
    xml_filename = Path(stm.get("artifacts", {}).get("powercenter_xml", f"{mapping_name}.xml")).name
    ic_filename = Path(stm.get("artifacts", {}).get("import_control_xml", "import_control.xml")).name

    try:
        mapping_xml, import_xml = generate_powercenter_xml(stm)
    except ValueError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    xml_path = out_dir / xml_filename
    ic_path = out_dir / ic_filename
    xml_path.write_text(mapping_xml, encoding="utf-8")
    ic_path.write_text(import_xml, encoding="utf-8")
    print(f"Generated: {xml_path}")
    print(f"Generated: {ic_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
