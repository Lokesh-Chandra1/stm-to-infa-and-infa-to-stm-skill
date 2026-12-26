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
from pathlib import Path

import openpyxl
import yaml


def safe_int(val, default: int = 0) -> int:
    try:
        return int(val) if val not in (None, "") else default
    except (TypeError, ValueError):
        return default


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
                    "intermediate_precision": safe_int(r.get("intermediate_precision")),
                    "intermediate_scale": safe_int(r.get("intermediate_scale")),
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


def read_xlsx_data(xlsx_path: Path) -> dict:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    result: dict = {"field_mappings": [], "targets": {}, "sources": {}, "transformations": {}}

    if "Field Mapping" in wb.sheetnames:
        ws = wb["Field Mapping"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            idx = {h: i for i, h in enumerate(headers)}

            def cell(row, *names):
                for n in names:
                    if n in idx and idx[n] < len(row):
                        return row[idx[n]]
                return ""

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
            idx = {h: i for i, h in enumerate(headers)}
            for row in raw_rows[1:]:
                if not any(row):
                    continue
                t_name = str(row[idx.get("target name", 0)] or "").strip()
                f_name = str(row[idx.get("field name", 3)] or "").strip()
                if t_name and f_name:
                    result["targets"].setdefault(t_name, {})[f_name] = {
                        "field_number": safe_int(row[idx.get("field #", 2)], 0),
                        "name": f_name,
                        "datatype": str(row[idx.get("datatype", 4)] or "").strip(),
                        "precision": safe_int(row[idx.get("precision", 5)]),
                        "scale": safe_int(row[idx.get("scale", 6)]),
                        "nullable": as_bool_yes(row[idx.get("nullable", 7)], True),
                        "key_type": str(row[idx.get("key type", 8)] or "NOT A KEY").strip(),
                    }

    if "Transformations" in wb.sheetnames:
        ws = wb["Transformations"]
        raw_rows = list(ws.iter_rows(values_only=True))
        if raw_rows:
            headers = [str(h or "").strip().lower() for h in raw_rows[0]]
            idx = {h: i for i, h in enumerate(headers)}
            for row in raw_rows[1:]:
                if not any(row):
                    continue
                tr_name = str(row[idx.get("transformation", 0)] or "").strip()
                p_name = str(row[idx.get("port name", 3)] or "").strip()
                if tr_name and p_name:
                    result["transformations"].setdefault(tr_name, {})[p_name] = {
                        "port_type": str(row[idx.get("port type", 4)] or "").strip(),
                        "datatype": str(row[idx.get("datatype", 5)] or "").strip(),
                        "precision": safe_int(row[idx.get("precision", 6)]),
                        "scale": safe_int(row[idx.get("scale", 7)]),
                        "expression": str(row[idx.get("expression", 8)] or "").strip(),
                        "default_value": str(row[idx.get("default value", 9)] or "").strip(),
                    }

    return result


def diff_and_apply(stm: dict, edited_rows: list[dict], xlsx_extra: dict | None = None) -> list[str]:
    changes: list[str] = []
    old_by_id = {r.get("rule_id"): r for r in stm.get("field_mappings", [])}
    new_fms: list[dict] = []

    for r in edited_rows:
        rid = r["rule_id"] or f"FM-{len(new_fms) + 1:03d}"
        old = old_by_id.get(rid)
        inter_obj = r.get("intermediate_object") or (old.get("intermediate", {}).get("object", "") if old else "")
        inter_port = r.get("intermediate_port") or (old.get("intermediate", {}).get("port", "") if old else "")
        inter_dt = r.get("intermediate_datatype") or (old.get("intermediate", {}).get("datatype", "") if old else "")
        inter_prec = r.get("intermediate_precision") or (old.get("intermediate", {}).get("precision", 0) if old else 0)
        inter_scale = r.get("intermediate_scale") if r.get("intermediate_scale") is not None else (old.get("intermediate", {}).get("scale", 0) if old else 0)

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
            for label, ov, nv in [
                ("source_field", f"{old['source'].get('object')}.{old['source'].get('field')}", f"{r['source_object']}.{r['source_field']}"),
                ("target_field", f"{old['target'].get('object')}.{old['target'].get('field')}", f"{r['target_object']}.{r['target_field']}"),
                ("target_type", f"{old['target'].get('datatype')}({old['target'].get('precision')},{old['target'].get('scale')})", f"{r['target_datatype']}({r['target_precision']},{r['target_scale']})"),
                ("transformation_type", old.get("transformation_type"), r["transformation_type"]),
                ("expression", old.get("expression"), r["expression"]),
                ("business_rule", old.get("business_rule"), r["business_rule"]),
            ]:
                if str(ov or "") != str(nv or ""):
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
            old_keys = {f["name"]: f.get("key_type", "NOT A KEY") for f in tgt_def.get("fields", [])}
            for f in tgt_fields_by_obj[tname]:
                if f["name"] in old_keys:
                    f["key_type"] = old_keys[f["name"]]
                if xlsx_extra and tname in xlsx_extra.get("targets", {}) and f["name"] in xlsx_extra["targets"][tname]:
                    xt = xlsx_extra["targets"][tname][f["name"]]
                    if xt["datatype"]:
                        f["datatype"] = xt["datatype"]
                        f["precision"] = xt["precision"]
                        f["scale"] = xt["scale"]
                        f["nullable"] = xt["nullable"]
                        f["key_type"] = xt["key_type"] or f["key_type"]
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
                for k in ("datatype", "precision", "scale", "expression", "default_value"):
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
    args = ap.parse_args()

    mapping_dir = Path(args.dir).resolve()
    stm_path = mapping_dir / "stm.yaml"
    csv_path = mapping_dir / "field_mapping.csv"
    if not stm_path.exists():
        print(f"ERROR: stm.yaml not found in {mapping_dir}", file=sys.stderr)
        return 1

    stm = yaml.safe_load(stm_path.read_text(encoding="utf-8"))
    mapping_name = stm.get("mapping", {}).get("name", mapping_dir.name)
    xlsx_path = find_xlsx(mapping_dir, mapping_name)

    src_mode = args.source if args.source != "auto" else detect_source(mapping_dir, stm_path, xlsx_path, csv_path)
    if src_mode == "none":
        print("NO_CHANGES: stm.yaml is newer than or equal to .xlsx and .csv.")
        return 0

    xlsx_extra = None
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

    changes = diff_and_apply(stm, edited_rows, xlsx_extra=xlsx_extra)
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
