#!/usr/bin/env python3
"""
Detect and sync human edits made in STM_<mapping>.xlsx or field_mapping.csv
back into stm.yaml (and keep field_mapping.csv synced from .xlsx).

Supports dynamic full-replace syncing across Excel sheets when present:
  - Field Mapping
  - Sources
  - Targets
  - Transformations (including new transformations, new ports, and Key Attributes)
  - Connectors
And automatically rebuilds mapping.instances whenever topology changes.

Usage:
    python sync_stm_edits.py --dir path/to/mapping_dir
    python sync_stm_edits.py --dir path/to/mapping_dir --source xlsx --dry-run
    python sync_stm_edits.py --dir path/to/mapping_dir --source csv
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import yaml

_ATTR_KEY_ALIASES = {
    "associated_source": "associated_source_instance",
    "associated_source_instance": "associated_source_instance",
}


def safe_int(val, default: int = 0, min_value: int | None = 0) -> int:
    try:
        if val in (None, ""):
            return default
        parsed = int(val)
    except (TypeError, ValueError):
        return default
    if min_value is not None and parsed < min_value:
        print(f"WARNING: Negative integer {parsed} rejected; using default {default}.", file=sys.stderr)
        return default
    return parsed


def safe_int_optional(val, min_value: int | None = 0) -> int | None:
    if val in (None, ""):
        return None
    return safe_int(val, default=0, min_value=min_value)


def as_bool_yes(val, default: bool = True) -> bool:
    if val in (None, ""):
        return default
    if isinstance(val, bool):
        return val
    return str(val).strip().upper() in ("YES", "TRUE", "1", "Y")


def _to_snake_key(raw: str) -> str:
    key = re.sub(r"[^a-zA-Z0-9]+", "_", raw.strip()).strip("_").lower()
    return _ATTR_KEY_ALIASES.get(key, key)


def parse_key_attributes(raw: Any) -> dict[str, str]:
    """Parse semicolon-separated 'Key=Value' pairs into snake_case dict entries."""
    text = str(raw or "").strip()
    if not text:
        return {}
    attrs: dict[str, str] = {}
    for segment in text.split(";"):
        segment = segment.strip()
        if not segment or "=" not in segment:
            continue
        k, v = segment.split("=", 1)
        sk = _to_snake_key(k)
        if sk:
            attrs[sk] = v.strip()
    return attrs


def _default_flat_file_options(skip_rows: int = 0) -> dict[str, Any]:
    return {
        "codepage": "MS1252",
        "delimited": True,
        "delimiter": ",",
        "consecutive_delimiters_as_one": False,
        "quote_character": "NONE",
        "escape_character": "",
        "skip_rows": skip_rows,
        "strip_trailing_blanks": False,
        "null_char_type": "ASCII",
        "null_character": "*",
        "pad_bytes": 1,
        "row_delimiter": "0",
    }


def _default_source_table_attrs() -> dict[str, Any]:
    return {
        "datetime_format": "A  19 mm/dd/yyyy hh24:mi:ss",
        "thousand_separator": "None",
        "decimal_separator": ".",
        "add_currently_processed_filename_port": False,
    }


def _default_target_table_attrs() -> dict[str, Any]:
    return {
        "datetime_format": "A  19 mm/dd/yyyy hh24:mi:ss",
        "thousand_separator": "None",
        "decimal_separator": ".",
        "line_endings": "System default",
    }


def find_xlsx(mapping_dir: Path, mapping_name: str) -> Path | None:
    preferred = mapping_dir / f"STM_{mapping_name}.xlsx"
    if preferred.exists():
        return preferred
    matches = sorted(mapping_dir.glob("STM_*.xlsx"))
    return matches[0] if matches else None


def detect_source(mapping_dir: Path, stm_path: Path, xlsx_path: Path | None, csv_path: Path) -> str:
    candidates: list[tuple[float, str]] = []
    stm_mtime = stm_path.stat().st_mtime if stm_path.exists() else 0.0
    if xlsx_path and xlsx_path.exists() and xlsx_path.stat().st_mtime > stm_mtime:
        candidates.append((xlsx_path.stat().st_mtime, "xlsx"))
    if csv_path.exists() and csv_path.stat().st_mtime > stm_mtime:
        candidates.append((csv_path.stat().st_mtime, "csv"))
    if not candidates:
        return "none"
    candidates.sort(reverse=True)
    return candidates[0][1]


def read_csv_rows(csv_path: Path) -> list[dict]:
    rows = []
    with csv_path.open("r", encoding="utf-8-sig", newline="") as fh:
        for r in csv.DictReader(fh):
            rows.append(
                {
                    "rule_id": (r.get("rule_id") or "").strip(),
                    "source_object": (r.get("source_object") or "").strip(),
                    "source_field": (r.get("source_field") or "").strip(),
                    "source_datatype": (r.get("source_datatype") or "").strip(),
                    "source_precision": safe_int(r.get("source_precision")),
                    "source_scale": safe_int(r.get("source_scale")),
                    "source_nullable": as_bool_yes(r.get("source_nullable"), True),
                    "intermediate_object": (r.get("intermediate_object") or "").strip(),
                    "intermediate_port": (r.get("intermediate_port") or "").strip(),
                    "intermediate_datatype": (r.get("intermediate_datatype") or "").strip(),
                    "intermediate_precision": safe_int_optional(r.get("intermediate_precision")),
                    "intermediate_scale": safe_int_optional(r.get("intermediate_scale")),
                    "target_object": (r.get("target_object") or "").strip(),
                    "target_field": (r.get("target_field") or "").strip(),
                    "target_datatype": (r.get("target_datatype") or "").strip(),
                    "target_precision": safe_int(r.get("target_precision")),
                    "target_scale": safe_int(r.get("target_scale")),
                    "target_nullable": as_bool_yes(r.get("target_nullable"), True),
                    "transformation_type": (r.get("transformation_type") or "").strip(),
                    "expression": (r.get("expression") or "").strip(),
                    "business_rule": (r.get("business_rule") or "").strip(),
                }
            )
    return [r for r in rows if r["rule_id"] or r["target_field"]]


def _make_cell_getter(headers: list[str]):
    idx = {h: i for i, h in enumerate(headers)}

    def cell(row, *names, default=""):
        for n in names:
            if n in idx and idx[n] < len(row):
                return row[idx[n]]
        return default

    return idx, cell


def read_xlsx_data(xlsx_path: Path) -> dict:
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    except (zipfile.BadZipFile, OSError, ValueError) as exc:
        raise ValueError(f"Cannot read Excel workbook '{xlsx_path.name}': {exc}") from exc

    result: dict[str, Any] = {
        "field_mappings": [],
        "sources": {},
        "targets": {},
        "transformations": {},
        "connectors": [],
        "present_sheets": set(wb.sheetnames),
    }

    if "Field Mapping" in wb.sheetnames:
        ws = wb["Field Mapping"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            _, cell = _make_cell_getter(headers)

            for row in raw_rows[1:]:
                if not any(row):
                    continue
                result["field_mappings"].append(
                    {
                        "rule_id": str(cell(row, "rule id", "rule_id") or "").strip(),
                        "source_object": str(cell(row, "source object", "source_object") or "").strip(),
                        "source_field": str(cell(row, "source field", "source_field") or "").strip(),
                        "source_datatype": str(cell(row, "source datatype", "source_datatype") or "").strip(),
                        "source_precision": safe_int(cell(row, "source precision", "source_precision")),
                        "source_scale": safe_int(cell(row, "source scale", "source_scale")),
                        "source_nullable": as_bool_yes(cell(row, "source nullable", "source_nullable"), True),
                        "intermediate_port": str(cell(row, "intermediate port", "intermediate_port") or "").strip(),
                        "transformation_chain": str(cell(row, "transformation chain", "transformation_chain") or "").strip(),
                        "transformation_type": str(cell(row, "transformation type", "transformation_type") or "").strip(),
                        "expression": str(cell(row, "expression") or "").strip(),
                        "target_object": str(cell(row, "target object", "target_object") or "").strip(),
                        "target_field": str(cell(row, "target field", "target_field") or "").strip(),
                        "target_datatype": str(cell(row, "target datatype", "target_datatype") or "").strip(),
                        "target_precision": safe_int(cell(row, "target precision", "target_precision")),
                        "target_scale": safe_int(cell(row, "target scale", "target_scale")),
                        "target_nullable": as_bool_yes(cell(row, "target nullable", "target_nullable"), True),
                        "business_rule": str(cell(row, "business rule", "business_rule") or "").strip(),
                    }
                )

    if "Sources" in wb.sheetnames:
        ws = wb["Sources"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            idx, cell = _make_cell_getter(headers)
            has_src = ("source name" in idx) or ("source_name" in idx)
            has_fld = ("field name" in idx) or ("field_name" in idx)
            if not (has_src and has_fld):
                raise ValueError("Sources sheet missing required headers ('Source Name' and 'Field Name').")
            for row in raw_rows[1:]:
                if not any(row):
                    continue
                s_name = str(cell(row, "source name", "source_name") or "").strip()
                f_name = str(cell(row, "field name", "field_name") or "").strip()
                if s_name and f_name:
                    s_entry = result["sources"].setdefault(
                        s_name,
                        {
                            "name": s_name,
                            "database_type": str(cell(row, "database type", "database_type") or "Flat File").strip() or "Flat File",
                            "fields": [],
                        },
                    )
                    prec = safe_int(cell(row, "precision"))
                    s_entry["fields"].append(
                        {
                            "field_number": safe_int(cell(row, "field #", "field_number", default=0), len(s_entry["fields"]) + 1),
                            "name": f_name,
                            "datatype": str(cell(row, "datatype") or "").strip(),
                            "precision": prec,
                            "scale": safe_int(cell(row, "scale")),
                            "nullable": as_bool_yes(cell(row, "nullable"), True),
                            "key_type": str(cell(row, "key type", "key_type") or "NOT A KEY").strip(),
                        }
                    )

    if "Targets" in wb.sheetnames:
        ws = wb["Targets"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            idx, cell = _make_cell_getter(headers)
            has_tgt = ("target name" in idx) or ("target_name" in idx)
            has_fld = ("field name" in idx) or ("field_name" in idx)
            if not (has_tgt and has_fld):
                raise ValueError("Targets sheet missing required headers ('Target Name' and 'Field Name').")
            for row in raw_rows[1:]:
                if not any(row):
                    continue
                t_name = str(cell(row, "target name", "target_name") or "").strip()
                f_name = str(cell(row, "field name", "field_name") or "").strip()
                if t_name and f_name:
                    t_entry = result["targets"].setdefault(
                        t_name,
                        {
                            "name": t_name,
                            "database_type": str(cell(row, "database type", "database_type") or "Flat File").strip() or "Flat File",
                            "fields": {},
                        },
                    )
                    t_entry["fields"][f_name] = {
                        "field_number": safe_int(cell(row, "field #", "field_number", default=0), len(t_entry["fields"]) + 1),
                        "name": f_name,
                        "datatype": str(cell(row, "datatype") or "").strip(),
                        "precision": safe_int(cell(row, "precision")),
                        "scale": safe_int(cell(row, "scale")),
                        "nullable": as_bool_yes(cell(row, "nullable"), True),
                        "key_type": str(cell(row, "key type", "key_type") or "NOT A KEY").strip(),
                    }

    if "Transformations" in wb.sheetnames:
        ws = wb["Transformations"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            idx, cell = _make_cell_getter(headers)
            has_tr = "transformation" in idx
            has_port = ("port name" in idx) or ("port_name" in idx)
            if not (has_tr and has_port):
                raise ValueError("Transformations sheet missing required headers ('Transformation' and 'Port Name').")
            for row in raw_rows[1:]:
                if not any(row):
                    continue
                tr_name = str(cell(row, "transformation") or "").strip()
                p_name = str(cell(row, "port name", "port_name") or "").strip()
                if tr_name and p_name:
                    tr_entry = result["transformations"].setdefault(
                        tr_name,
                        {
                            "name": tr_name,
                            "type": str(cell(row, "type") or "").strip(),
                            "reusable": as_bool_yes(cell(row, "reusable"), False),
                            "attributes": {},
                            "ports": {},
                        },
                    )
                    if not tr_entry["type"]:
                        tr_entry["type"] = str(cell(row, "type") or "").strip()
                    tr_entry["attributes"].update(parse_key_attributes(cell(row, "key attributes", "key_attributes")))
                    tr_entry["ports"][p_name] = {
                        "name": p_name,
                        "port_type": str(cell(row, "port type", "port_type") or "").strip(),
                        "datatype": str(cell(row, "datatype") or "").strip(),
                        "precision": safe_int(cell(row, "precision")),
                        "scale": safe_int(cell(row, "scale")),
                        "expression": str(cell(row, "expression") or "").strip(),
                        "default_value": str(cell(row, "default value", "default_value") or "").strip(),
                    }

    if "Connectors" in wb.sheetnames:
        ws = wb["Connectors"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            idx, cell = _make_cell_getter(headers)
            has_from = ("from instance" in idx) or ("from_instance" in idx)
            has_to = ("to instance" in idx) or ("to_instance" in idx)
            if not (has_from and has_to):
                raise ValueError("Connectors sheet missing required headers ('From Instance' and 'To Instance').")
            for row in raw_rows[1:]:
                if not any(row):
                    continue
                fi = str(cell(row, "from instance", "from_instance") or "").strip()
                ff = str(cell(row, "from field", "from_field") or "").strip()
                ti = str(cell(row, "to instance", "to_instance") or "").strip()
                tf = str(cell(row, "to field", "to_field") or "").strip()
                if fi and ti:
                    result["connectors"].append(
                        {"from_instance": fi, "from_field": ff, "to_instance": ti, "to_field": tf}
                    )

    return result


def rebuild_instances(stm: dict[str, Any]) -> list[dict[str, Any]]:
    """Deterministically build mapping.instances from targets, sources, and transformations."""
    existing_by_name = {i.get("name"): i for i in stm.get("mapping", {}).get("instances", []) if i.get("name")}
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
        assoc = tr.get("associated_source_instance") or existing_by_name.get(name, {}).get("associated_source_instance")
        if assoc:
            inst["associated_source_instance"] = assoc
        instances.append(inst)
        next_id += 1

    return instances


def diff_and_apply(
    stm: dict,
    edited_rows: list[dict],
    xlsx_extra: dict | None = None,
    allow_empty: bool = False,
) -> list[str]:
    changes: list[str] = []
    present_sheets = xlsx_extra.get("present_sheets", set()) if xlsx_extra else set()
    topology_changed = False

    # 1. Field Mapping diff & replace
    old_by_id = {r.get("rule_id"): r for r in stm.get("field_mappings", [])}
    seen_ids: set[str] = set()
    new_fms: list[dict] = []

    for r in edited_rows:
        rid = r["rule_id"] or f"FM-{len(new_fms) + 1:03d}"
        if rid in seen_ids:
            raise ValueError(f"Duplicate rule_id detected: '{rid}'. Each row must have a unique rule_id.")
        seen_ids.add(rid)
        old = old_by_id.get(rid)
        inter_obj = r.get("intermediate_object") or (old.get("intermediate", {}).get("object", "") if old else "")
        inter_port = r.get("intermediate_port") or (old.get("intermediate", {}).get("port", "") if old else "")
        inter_dt = r.get("intermediate_datatype") or (old.get("intermediate", {}).get("datatype", "") if old else "")
        raw_inter_prec = r.get("intermediate_precision")
        inter_prec = raw_inter_prec if raw_inter_prec is not None else (old.get("intermediate", {}).get("precision", 0) if old else 0)
        raw_inter_scale = r.get("intermediate_scale")
        inter_scale = raw_inter_scale if raw_inter_scale is not None else (old.get("intermediate", {}).get("scale", 0) if old else 0)

        new_fm = {
            "rule_id": rid,
            "source": {
                "object": r["source_object"],
                "field": r["source_field"],
                "datatype": r["source_datatype"],
                "precision": r["source_precision"],
                "scale": r["source_scale"],
                "nullable": r["source_nullable"],
            },
            "intermediate": {
                "object": inter_obj,
                "port": inter_port,
                "datatype": inter_dt,
                "precision": inter_prec,
                "scale": inter_scale,
            },
            "target": {
                "object": r["target_object"],
                "field": r["target_field"],
                "datatype": r["target_datatype"],
                "precision": r["target_precision"],
                "scale": r["target_scale"],
                "nullable": r["target_nullable"],
            },
            "transformation_type": r["transformation_type"],
            "expression": r["expression"],
            "business_rule": r["business_rule"],
        }

        if old is None:
            changes.append(f"[ADDED] {rid}: {r['source_object']}.{r['source_field']} -> {r['target_object']}.{r['target_field']} ({r['transformation_type']}: {r['expression']})")
        else:
            old_src = old.get("source", {})
            old_inter = old.get("intermediate", {})
            old_tgt = old.get("target", {})
            for label, ov, nv in [
                ("source_field", f"{old_src.get('object')}.{old_src.get('field')}", f"{r['source_object']}.{r['source_field']}"),
                ("source_type", f"{old_src.get('datatype')}({old_src.get('precision')},{old_src.get('scale')})", f"{r['source_datatype']}({r['source_precision']},{r['source_scale']})"),
                ("source_nullable", old_src.get("nullable"), r["source_nullable"]),
                ("intermediate", f"{old_inter.get('object')}.{old_inter.get('port')} {old_inter.get('datatype')}({old_inter.get('precision')},{old_inter.get('scale')})", f"{inter_obj}.{inter_port} {inter_dt}({inter_prec},{inter_scale})"),
                ("target_field", f"{old_tgt.get('object')}.{old_tgt.get('field')}", f"{r['target_object']}.{r['target_field']}"),
                ("target_type", f"{old_tgt.get('datatype')}({old_tgt.get('precision')},{old_tgt.get('scale')})", f"{r['target_datatype']}({r['target_precision']},{r['target_scale']})"),
                ("target_nullable", old_tgt.get("nullable"), r["target_nullable"]),
                ("transformation_type", old.get("transformation_type"), r["transformation_type"]),
                ("expression", old.get("expression"), r["expression"]),
                ("business_rule", old.get("business_rule"), r["business_rule"]),
            ]:
                if str(ov if ov is not None else "") != str(nv if nv is not None else ""):
                    changes.append(f"[MODIFIED] {rid} ({label}): {ov!r} -> {nv!r}")
        new_fms.append(new_fm)

    new_ids = {f["rule_id"] for f in new_fms}
    for old_id, old_r in old_by_id.items():
        if old_id not in new_ids:
            changes.append(f"[REMOVED] {old_id}: {old_r['target'].get('object')}.{old_r['target'].get('field')}")

    stm["field_mappings"] = new_fms

    # 2. Sources full replace (when Sources tab is present and non-empty or allow_empty)
    if xlsx_extra and "Sources" in present_sheets and (xlsx_extra["sources"] or allow_empty):
        old_sources = {s.get("name", ""): s for s in stm.get("sources", [])}
        new_sources: list[dict[str, Any]] = []
        for idx_s, (sname, sdata) in enumerate(xlsx_extra["sources"].items(), start=1):
            old_s = old_sources.get(sname)
            if old_s is None:
                changes.append(f"[SOURCE ADDED] {sname} ({len(sdata['fields'])} fields)")
                topology_changed = True
                src_obj: dict[str, Any] = {
                    "id": f"SRC_{idx_s}",
                    "name": sname,
                    "dbd_name": "FlatFile" if sdata["database_type"] == "Flat File" else sdata["database_type"],
                    "database_type": sdata["database_type"],
                    "description": "",
                    "file_options": _default_flat_file_options(skip_rows=1),
                    "table_attributes": _default_source_table_attrs(),
                    "fields": [],
                }
            else:
                src_obj = dict(old_s)
                if src_obj.get("database_type") != sdata["database_type"]:
                    changes.append(f"[SOURCE MODIFIED] {sname} (database_type): {src_obj.get('database_type')!r} -> {sdata['database_type']!r}")
                    src_obj["database_type"] = sdata["database_type"]

            offset = 0
            old_s_fields = {f.get("name"): f for f in (old_s.get("fields", []) if old_s else [])}
            built_fields: list[dict[str, Any]] = []
            for f in sdata["fields"]:
                of = old_s_fields.get(f["name"])
                field_dict = {
                    "field_number": f["field_number"],
                    "name": f["name"],
                    "datatype": f["datatype"],
                    "precision": f["precision"],
                    "scale": f["scale"],
                    "length": of.get("length", f["precision"]) if of else f["precision"],
                    "offset": of.get("offset", offset) if of else offset,
                    "nullable": f["nullable"],
                    "key_type": f["key_type"],
                }
                offset += field_dict["length"]
                if old_s is not None:
                    if of is None:
                        changes.append(f"[SOURCE FIELD ADDED] {sname}.{f['name']}")
                    else:
                        for attr in ("datatype", "precision", "scale", "nullable", "key_type"):
                            if str(of.get(attr)) != str(field_dict.get(attr)):
                                changes.append(f"[SOURCE MODIFIED] {sname}.{f['name']} ({attr}): {of.get(attr)!r} -> {field_dict.get(attr)!r}")
                built_fields.append(field_dict)
            if old_s is not None:
                new_sf_names = {f["name"] for f in built_fields}
                for old_fn in old_s_fields:
                    if old_fn not in new_sf_names:
                        changes.append(f"[SOURCE FIELD REMOVED] {sname}.{old_fn}")
            src_obj["fields"] = built_fields
            new_sources.append(src_obj)

        for old_sname in old_sources:
            if old_sname not in xlsx_extra["sources"]:
                changes.append(f"[SOURCE REMOVED] {old_sname}")
                topology_changed = True
        stm["sources"] = new_sources

    # 3. Targets full replace (when Targets tab is present) or derive from field_mappings
    old_targets = {t.get("name", ""): t for t in stm.get("targets", [])}
    if xlsx_extra and "Targets" in present_sheets and (xlsx_extra["targets"] or allow_empty):
        new_targets: list[dict[str, Any]] = []
        for idx_t, (tname, tdata) in enumerate(xlsx_extra["targets"].items(), start=1):
            old_t = old_targets.get(tname)
            if old_t is None:
                changes.append(f"[TARGET ADDED] {tname} ({len(tdata['fields'])} fields)")
                topology_changed = True
                tgt_obj: dict[str, Any] = {
                    "id": f"TGT_{idx_t}",
                    "name": tname,
                    "database_type": tdata["database_type"],
                    "description": "",
                    "file_options": _default_flat_file_options(skip_rows=0),
                    "table_attributes": _default_target_table_attrs(),
                    "fields": [],
                }
            else:
                tgt_obj = dict(old_t)
            old_t_fields = {f.get("name"): f for f in (old_t.get("fields", []) if old_t else [])}
            built_tf: list[dict[str, Any]] = []
            for fname, xt in tdata["fields"].items():
                old_f = old_t_fields.get(fname)
                f_dict = {
                    "field_number": xt["field_number"],
                    "name": fname,
                    "datatype": xt["datatype"],
                    "precision": xt["precision"],
                    "scale": xt["scale"],
                    "nullable": xt["nullable"],
                    "key_type": xt["key_type"] or (old_f.get("key_type", "NOT A KEY") if old_f else "NOT A KEY"),
                }
                if old_t is not None:
                    if old_f is None:
                        changes.append(f"[TARGET FIELD ADDED] {tname}.{fname}")
                    else:
                        for attr in ("datatype", "precision", "scale", "nullable", "key_type"):
                            if str(old_f.get(attr) if old_f.get(attr) is not None else "") != str(f_dict.get(attr) if f_dict.get(attr) is not None else ""):
                                changes.append(f"[TARGET] {tname}.{fname} ({attr}): {old_f.get(attr)!r} -> {f_dict.get(attr)!r}")
                built_tf.append(f_dict)
            if old_t is not None:
                for old_fn in old_t_fields:
                    if old_fn not in tdata["fields"]:
                        changes.append(f"[TARGET FIELD REMOVED] {tname}.{old_fn}")
            tgt_obj["fields"] = built_tf
            new_targets.append(tgt_obj)
        for old_tname in old_targets:
            if old_tname not in xlsx_extra["targets"]:
                changes.append(f"[TARGET REMOVED] {old_tname}")
                topology_changed = True
        stm["targets"] = new_targets
    else:
        # Fallback when syncing from CSV or XLSX without Targets tab
        tgt_fields_by_obj: dict[str, list[dict]] = {}
        for fm in new_fms:
            t = fm["target"]
            if t["object"] and t["field"]:
                lst = tgt_fields_by_obj.setdefault(t["object"], [])
                if not any(x["name"] == t["field"] for x in lst):
                    lst.append(
                        {
                            "field_number": len(lst) + 1,
                            "name": t["field"],
                            "datatype": t["datatype"],
                            "precision": t["precision"],
                            "scale": t["scale"],
                            "nullable": t["nullable"],
                            "key_type": "NOT A KEY",
                        }
                    )
        for tgt_def in stm.get("targets", []):
            tname = tgt_def.get("name", "")
            if tname in tgt_fields_by_obj:
                old_fields_map = {f["name"]: f for f in tgt_def.get("fields", [])}
                for f in tgt_fields_by_obj[tname]:
                    old_f = old_fields_map.get(f["name"])
                    if old_f:
                        f["key_type"] = old_f.get("key_type", "NOT A KEY")
                tgt_def["fields"] = tgt_fields_by_obj[tname]

    # 4. Transformations full replace (when Transformations tab is present)
    if xlsx_extra and "Transformations" in present_sheets and (xlsx_extra["transformations"] or allow_empty):
        mapping_node = stm.setdefault("mapping", {})
        old_trs = {t.get("name", ""): t for t in mapping_node.get("transformations", [])}
        new_trs: list[dict[str, Any]] = []

        for tr_name, tr_data in xlsx_extra["transformations"].items():
            old_tr = old_trs.get(tr_name)
            if old_tr is None:
                changes.append(f"[TRANSFORM ADDED] {tr_name} ({tr_data['type'] or 'Transformation'}, {len(tr_data['ports'])} ports)")
                topology_changed = True
                merged_attrs: dict[str, Any] = {}
                new_tr: dict[str, Any] = {
                    "name": tr_name,
                    "type": tr_data["type"],
                    "reusable": tr_data["reusable"],
                    "attributes": merged_attrs,
                    "ports": [],
                }
            else:
                new_tr = dict(old_tr)
                if tr_data["type"] and new_tr.get("type") != tr_data["type"]:
                    changes.append(f"[TRANSFORM] {tr_name} (type): {new_tr.get('type')!r} -> {tr_data['type']!r}")
                    new_tr["type"] = tr_data["type"]
                merged_attrs = dict(old_tr.get("attributes") or {})
                new_tr["attributes"] = merged_attrs

            # Merge parsed Key Attributes (preserve existing attributes not overwritten in Excel)
            for ak, av in tr_data["attributes"].items():
                if ak == "associated_source_instance":
                    old_assoc = new_tr.get("associated_source_instance", "")
                    if str(old_assoc) != str(av):
                        if old_tr is not None:
                            changes.append(f"[TRANSFORM ATTR] {tr_name}.associated_source_instance: {old_assoc!r} -> {av!r}")
                        new_tr["associated_source_instance"] = av
                        topology_changed = True
                else:
                    old_av = merged_attrs.get(ak)
                    if str(old_av if old_av is not None else "") != str(av):
                        if old_tr is not None:
                            changes.append(f"[TRANSFORM ATTR] {tr_name}.{ak}: {old_av!r} -> {av!r}")
                        merged_attrs[ak] = av

            # Replace ports list for this transformation
            old_ports_raw = old_tr.get("ports", []) if old_tr else []
            old_ports_iter = old_ports_raw.values() if isinstance(old_ports_raw, dict) else old_ports_raw
            old_ports_map = {p.get("name"): p for p in old_ports_iter if p.get("name")}
            new_ports: list[dict[str, Any]] = []
            for p_name, pe in tr_data["ports"].items():
                old_p = old_ports_map.get(p_name)
                if old_tr is not None:
                    if old_p is None:
                        changes.append(f"[PORT ADDED] {tr_name}.{p_name} ({pe['port_type']} {pe['datatype']}({pe['precision']},{pe['scale']}))")
                    else:
                        for k in ("port_type", "datatype", "precision", "scale", "expression", "default_value"):
                            if str(old_p.get(k, "") or "") != str(pe.get(k, "") or ""):
                                changes.append(f"[TRANSFORM] {tr_name}.{p_name} ({k}): {old_p.get(k, '')!r} -> {pe.get(k, '')!r}")
                port_entry: dict[str, Any] = {
                    "name": p_name,
                    "datatype": pe["datatype"],
                    "precision": pe["precision"],
                    "scale": pe["scale"],
                    "port_type": pe["port_type"],
                }
                if pe["expression"] or (old_p and "expression" in old_p):
                    port_entry["expression"] = pe["expression"]
                if pe["default_value"] or (old_p and "default_value" in old_p):
                    port_entry["default_value"] = pe["default_value"]
                new_ports.append(port_entry)

            if old_tr is not None:
                for old_pn in old_ports_map:
                    if old_pn not in tr_data["ports"]:
                        changes.append(f"[PORT REMOVED] {tr_name}.{old_pn}")

            new_tr["ports"] = new_ports
            new_trs.append(new_tr)

        for old_tname in old_trs:
            if old_tname not in xlsx_extra["transformations"]:
                changes.append(f"[TRANSFORM REMOVED] {old_tname}")
                topology_changed = True

        mapping_node["transformations"] = new_trs

    # 5. Connectors full replace (when Connectors tab is present)
    if xlsx_extra and "Connectors" in present_sheets and (xlsx_extra["connectors"] or allow_empty):
        mapping_node = stm.setdefault("mapping", {})
        old_conns = mapping_node.get("connectors", [])
        old_conn_set = {(c.get("from_instance", ""), c.get("from_field", ""), c.get("to_instance", ""), c.get("to_field", "")) for c in old_conns}
        new_conn_set = {(c["from_instance"], c["from_field"], c["to_instance"], c["to_field"]) for c in xlsx_extra["connectors"]}
        for added in sorted(new_conn_set - old_conn_set):
            changes.append(f"[CONNECTOR ADDED] {added[0]}.{added[1]} -> {added[2]}.{added[3]}")
        for removed in sorted(old_conn_set - new_conn_set):
            changes.append(f"[CONNECTOR REMOVED] {removed[0]}.{removed[1]} -> {removed[2]}.{removed[3]}")
        mapping_node["connectors"] = xlsx_extra["connectors"]

    # 6. Auto-rebuild mapping.instances whenever topology changes
    if topology_changed:
        stm.setdefault("mapping", {})["instances"] = rebuild_instances(stm)

    if changes:
        stm.setdefault("metadata", {})["last_synced_from_human_edit"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return changes


def sync_csv_from_stm(stm: dict, csv_path: Path) -> None:
    folder = stm.get("environment", {}).get("folder", "")
    mapping_name = stm.get("mapping", {}).get("name", "")
    sess_name = stm.get("session", {}).get("name", "")
    wf_name = stm.get("workflow", {}).get("name", "")
    stm_id = stm.get("metadata", {}).get("stm_id", "")
    cols = [
        "rule_id", "stm_id", "folder", "mapping", "session", "workflow",
        "source_object", "source_type", "source_field", "source_datatype", "source_precision", "source_scale", "source_nullable",
        "intermediate_object", "intermediate_port", "intermediate_datatype", "intermediate_precision", "intermediate_scale",
        "target_object", "target_type", "target_field", "target_datatype", "target_precision", "target_scale", "target_nullable",
        "transformation_type", "expression", "business_rule",
    ]
    src_types = {s.get("name", ""): s.get("database_type", "") for s in stm.get("sources", [])}
    tgt_types = {t.get("name", ""): t.get("database_type", "") for t in stm.get("targets", [])}
    with csv_path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=cols)
        w.writeheader()
        for fm in stm.get("field_mappings", []):
            s, i, t = fm.get("source", {}), fm.get("intermediate", {}), fm.get("target", {})
            w.writerow(
                {
                    "rule_id": fm.get("rule_id", ""),
                    "stm_id": stm_id,
                    "folder": folder,
                    "mapping": mapping_name,
                    "session": sess_name,
                    "workflow": wf_name,
                    "source_object": s.get("object", ""),
                    "source_type": src_types.get(s.get("object", ""), ""),
                    "source_field": s.get("field", ""),
                    "source_datatype": s.get("datatype", ""),
                    "source_precision": s.get("precision", 0),
                    "source_scale": s.get("scale", 0),
                    "source_nullable": "YES" if s.get("nullable", True) else "NO",
                    "intermediate_object": i.get("object", ""),
                    "intermediate_port": i.get("port", ""),
                    "intermediate_datatype": i.get("datatype", ""),
                    "intermediate_precision": i.get("precision", 0),
                    "intermediate_scale": i.get("scale", 0),
                    "target_object": t.get("object", ""),
                    "target_type": tgt_types.get(t.get("object", ""), ""),
                    "target_field": t.get("field", ""),
                    "target_datatype": t.get("datatype", ""),
                    "target_precision": t.get("precision", 0),
                    "target_scale": t.get("scale", 0),
                    "target_nullable": "YES" if t.get("nullable", True) else "NO",
                    "transformation_type": fm.get("transformation_type", ""),
                    "expression": fm.get("expression", ""),
                    "business_rule": fm.get("business_rule", ""),
                }
            )


def main() -> int:
    ap = argparse.ArgumentParser(description="Detect and sync Excel (.xlsx) or CSV STM edits into stm.yaml.")
    ap.add_argument("--dir", "-d", required=True, help="Mapping STM directory containing stm.yaml")
    ap.add_argument("--source", "-s", choices=["auto", "xlsx", "csv"], default="auto")
    ap.add_argument("--dry-run", action="store_true", help="Print detected diff without writing files")
    ap.add_argument("--allow-empty", action="store_true", help="Allow syncing 0 rows (clears existing sections)")
    args = ap.parse_args()

    mapping_dir = Path(args.dir).resolve()
    stm_path = mapping_dir / "stm.yaml"
    csv_path = mapping_dir / "field_mapping.csv"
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
    mapping_name = stm.get("mapping", {}).get("name", mapping_dir.name)
    xlsx_path = find_xlsx(mapping_dir, mapping_name)

    src_mode = args.source if args.source != "auto" else detect_source(mapping_dir, stm_path, xlsx_path, csv_path)
    if src_mode == "none":
        print("NO_CHANGES: stm.yaml is newer than or equal to .xlsx and .csv.")
        return 0

    xlsx_extra = None
    try:
        if src_mode == "xlsx":
            if not xlsx_path or not xlsx_path.exists():
                print("ERROR: No STM_*.xlsx found to sync from.", file=sys.stderr)
                return 1
            xlsx_extra = read_xlsx_data(xlsx_path)
            edited_rows = xlsx_extra["field_mappings"]
            print(f"Sync source: {xlsx_path.name}")
        else:
            if not csv_path.exists():
                print("ERROR: field_mapping.csv not found.", file=sys.stderr)
                return 1
            edited_rows = read_csv_rows(csv_path)
            print(f"Sync source: {csv_path.name}")

        if not edited_rows and not args.allow_empty:
            print(
                "ERROR: Refusing to wipe all field_mappings (0 valid data rows found). Pass --allow-empty to override.",
                file=sys.stderr,
            )
            return 1

        changes = diff_and_apply(stm, edited_rows, xlsx_extra=xlsx_extra, allow_empty=args.allow_empty)
    except ValueError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    if not changes:
        print("NO_DIFF: Edited file matches stm.yaml content.")
        return 0

    print("Detected STM changes:")
    for ch in changes:
        print(f"  {ch}")

    if args.dry_run:
        print("(Dry-run: no files modified.)")
        return 0

    stm_path.write_text(yaml.safe_dump(stm, sort_keys=False, width=120), encoding="utf-8")
    if src_mode == "xlsx" and csv_path.exists():
        sync_csv_from_stm(stm, csv_path)
    print(f"Updated: {stm_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
