---
name: infa-to-stm-xlsx
description: >-
  Reverse-engineer Informatica PowerCenter 10.x mappings/workflows (from an
  existing XML export or via `pmrep objectexport`) into a styled multi-tab
  Excel STM workbook (`STM_<mapping>.xlsx`), plus optional synced `stm.yaml`,
  `STM.md` (Mermaid lineage), and `field_mapping.csv` for round-trip reuse with
  `stm-to-infa-xml`.
---

# Informatica PowerCenter XML → STM Excel (`.xlsx`)

Reverse-engineering counterpart to `stm-to-infa-xml`. Parses any PowerCenter
XML export (`powrmart.dtd`) and traces multi-hop field lineage backwards from
every target column to its source column(s) and transformation expressions.

## Prerequisites
- Python 3 with `openpyxl` and `pyyaml` (`pip install -r requirements.txt` from the repo root).
- For live repository export: Informatica PowerCenter `pmrep` available on `PATH` and env vars `%INFA_USER%`, `%INFA_PASS%` set (never store plaintext passwords in files).

## Output Workbook Tabs (`STM_<mapping_name>.xlsx`)
1. **`Overview`** — Repository, folder, mapping, session, workflow, counts, source/target summary.
2. **`Field Mapping`** — Rule-ID'd (`FM-001`…) Source → Transformation Chain → Target table with datatypes, nullability, expressions, full lineage path, and business rule.
3. **`Sources`** — Every source definition, field metadata, and flat-file/table options.
4. **`Targets`** — Every target definition, field metadata, and flat-file/table options.
5. **`Transformations`** — Ports, expressions, defaults, and non-default transformation attributes.
6. **`Connectors`** — Complete raw port-to-port connector graph (lossless for AI round-trip).
7. **`Workflow & Session`** — Tasks, links, Integration Service, and reader/writer/connection extensions.

With `--emit-companion`, also generates:
- `stm.yaml` — Machine/AI spec ready to feed back into `stm-to-infa-xml`.
- `STM.md` — Human-readable doc with a Mermaid `flowchart LR` lineage diagram.
- `field_mapping.csv` — Flat CSV column matrix.

## Step-by-Step Workflow

### 1. Obtain the PowerCenter XML
- **If the user already has an `.xml` export:** use that path directly.
- **If pulling from a live repository (`%INFA_REPO%`, default `PCRS`):** export with full dependencies (`-m -s -b -r`):
  ```cmd
  pmrep connect -r %INFA_REPO% -d %INFA_DOMAIN% -n %INFA_USER% -x %INFA_PASS%
  pmrep objectexport -n <workflow_or_mapping> -o workflow -f <INFA_FOLDER> -m -s -b -r -u "<out_dir>\export.xml"
  ```
  *(Use `-o mapping` if no workflow exists. If `pmrep` hangs, verify Informatica is running; author's lab start script is `D:\InfaInstall\start_infa_fg.bat`.)*

### 2. Run the Converter Script
```cmd
python "<skill_dir>\scripts\xml_to_stm_xlsx.py" --input "<export.xml>" --outdir "<target_folder>" --emit-companion
```
Omit `--emit-companion` if you only want the `.xlsx` workbook.

*(Script lives in `scripts/xml_to_stm_xlsx.py` alongside this `SKILL.md`.)*

### 3. Review & Enrich
- Open `STM_<mapping>.xlsx` and confirm every target field has a traced source (flag any `UNMAPPED` rows for manual review, e.g., hardcoded constants, sequences, or dynamic SQL overrides).
- Refine `Business Rule` descriptions in `Field Mapping` (and `stm.yaml` / `STM.md` if generated) for stakeholder readability — the script extracts exact technical lineage, expressions, and connectors deterministically.
- Never commit credentials into generated artifacts.

## Typical Folder Destination
Place outputs under the mirrored repository layout:
```text
<repo-root>\mappings\<INFA_FOLDER>\<mapping_name>\
├── STM_<mapping_name>.xlsx
├── stm.yaml
├── STM.md
├── field_mapping.csv
└── artifacts\<export.xml>
```
