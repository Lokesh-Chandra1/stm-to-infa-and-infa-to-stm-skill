#!/usr/bin/env python3
"""
Detect and sync human edits made in STM_<mapping>.xlsx or field_mapping.csv
back into stm.yaml (and keep companion STM.md / .csv / .xlsx files synced).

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

import openpyxl
import yaml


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
    result: dict = {"field_mappings": [], "targets": {}, "sources": {}, "transformations": {}}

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
                    result["targets"].setdefault(t_name, {})[f_name] = {
                        "field_number": safe_int(cell(row, "field #", "field_number", default=0), 0),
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
                    result["transformations"].setdefault(tr_name, {})[p_name] = {
                        "port_type": str(cell(row, "port type", "port_type") or "").strip(),
                        "datatype": str(cell(row, "datatype") or "").strip(),
                        "precision": safe_int(cell(row, "precision")),
                        "scale": safe_int(cell(row, "scale")),
                        "expression": str(cell(row, "expression") or "").strip(),
                        "default_value": str(cell(row, "default value", "default_value") or "").strip(),
                    }

    return result


def diff_and_apply(stm: dict, edited_rows: list[dict], xlsx_extra: dict | None = None) -> list[str]:
    changes: list[str] = []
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

    # Sync target fields into stm["targets"]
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
                if xlsx_extra and tname in xlsx_extra.get("targets", {}) and f["name"] in xlsx_extra["targets"][tname]:
                    xt = xlsx_extra["targets"][tname][f["name"]]
                    if xt["datatype"]:
                        for attr in ("datatype", "precision", "scale", "nullable", "key_type"):
                            new_val = xt[attr] or f[attr] if attr == "key_type" else xt[attr]
                            old_val = old_f.get(attr) if old_f else f.get(attr)
                            if str(old_val if old_val is not None else "") != str(new_val if new_val is not None else ""):
                                changes.append(f"[TARGET] {tname}.{f['name']} ({attr}): {old_val!r} -> {new_val!r}")
                            f[attr] = new_val
            tgt_def["fields"] = tgt_fields_by_obj[tname]

    # Sync Expression / Transformation tab edits back into mapping.transformations
    if xlsx_extra and xlsx_extra.get("transformations"):
        for tr in stm.get("mapping", {}).get("transformations", []):
            tr_edits = xlsx_extra["transformations"].get(tr.get("name", ""))
            if not tr_edits:
                continue
            ports = tr.get("ports", [])
            port_iter = ports.values() if isinstance(ports, dict) else ports
            for p in port_iter:
                pe = tr_edits.get(p.get("name", ""))
                if not pe:
                    continue
                for k in ("port_type", "datatype", "precision", "scale", "expression", "default_value"):
                    if str(p.get(k, "") or "") != str(pe.get(k, "") or ""):
                        changes.append(f"[TRANSFORM] {tr['name']}.{p['name']} ({k}): {p.get(k, '')!r} -> {pe.get(k, '')!r}")
                        p[k] = pe[k]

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
    ap.add_argument("--allow-empty", action="store_true", help="Allow syncing 0 field mapping rows (clears field_mappings)")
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

        changes = diff_and_apply(stm, edited_rows, xlsx_extra=xlsx_extra)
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
