# STM to Informatica PowerCenter XML — Workspace

Standardized, Git-friendly, **AI-agent-parseable + human-readable** Source-to-Target Mapping (STM) repository for Informatica PowerCenter `10.4.1`.

## Folder Structure

```text
STM to INFA xml skill/
├── README.md                          # This guide & replication checklist
├── .agents/skills/
│   ├── stm-to-infa-xml/               # Forward skill: .xlsx/.csv/stm.yaml -> XML -> import/run
│   │   ├── SKILL.md
│   │   └── scripts/sync_stm_edits.py  # Syncs human .xlsx or .csv edits into stm.yaml
│   └── infa-to-stm-xlsx/              # Reverse skill: PowerCenter XML -> STM Excel (.xlsx)
│       ├── SKILL.md
│       └── scripts/xml_to_stm_xlsx.py
├── schemas/
│   └── stm.schema.json                # JSON Schema for validating any stm.yaml
└── mappings/
    └── <INFA_FOLDER>/                 # Mirrors Informatica Repository Folder 1:1
        └── <mapping_name>/            # One self-contained, shareable package per mapping
            ├── STM.md                 # Human-readable spec (diagram, lineage, rules, test plan)
            ├── stm.yaml               # Canonical machine/AI spec (source of truth for XML generation)
            ├── field_mapping.csv      # Spreadsheet-friendly column matrix (Excel / Google Sheets)
            ├── artifacts/
            │   ├── <mapping>.xml      # Generated PowerCenter XML (pmrep objectimport ready)
            │   └── import_control.xml # pmrep objectimport control file
            └── samples/
                ├── <source_file>      # Sample input payload
                └── expected_<target>  # Verified expected output
```

### Why This Format?
| File | Primary Audience | Purpose |
| :--- | :--- | :--- |
| `stm.yaml` | **AI agent / automation** | Strict, unambiguous, zero-boilerplate spec (exact datatypes, precisions, scales, connectors, file options, session & workflow config). |
| `STM.md` | **Humans / reviewers** | Visual Mermaid lineage diagram, transformation summary, field table, business rules, and verification steps. |
| `field_mapping.csv` | **BAs / Excel users** | Flat column-level mapping matrix easy to filter, comment, or share outside Git. |
| `artifacts/*.xml` | **PowerCenter (`pmrep`)** | Ready-to-import XML and control file. |
| `samples/*` | **QA / smoke testing** | Reproducible input & expected output files. |

> **Security rule:** Never hardcode credentials in `stm.yaml`, `STM.md`, or XML files. Reference environment variables (e.g., `$INFA_USER`, `$INFA_PASS`) when running `pmrep` / `pmcmd`.

## Verified Reference Example
- [`mappings/TEST_FOLDER/m_dummy_ff_to_ff/`](./mappings/TEST_FOLDER/m_dummy_ff_to_ff/STM.md) — Pass-through Flat File (`dummy_src.csv`) → Source Qualifier → Flat File (`dummy_tgt.csv`), verified on PowerCenter `10.4.1` (`PCRS` / `IS`).

## Replicate for a New Mapping
1. Copy `mappings/TEST_FOLDER/m_dummy_ff_to_ff/` → `mappings/<TARGET_FOLDER>/<new_mapping_name>/`.
2. Edit **`stm.yaml`** first (single source of truth).
3. Update **`field_mapping.csv`** and **`STM.md`** to match (or ask the AI agent to keep all three in sync).
4. Validate `stm.yaml` against `schemas/stm.schema.json`.
5. Ask the AI agent to generate `artifacts/<new_mapping_name>.xml` and `artifacts/import_control.xml` from `stm.yaml`.
6. Place sample input data in `$PMSourceFileDir\` and run:

```cmd
:: Import XML (set INFA_USER / INFA_PASS in your shell first)
pmrep connect -r PCRS -d Domain_INFA -n %INFA_USER% -x %INFA_PASS%
pmrep objectimport -i "artifacts\dummy_ff_to_ff.xml" -c "artifacts\import_control.xml"

:: Execute workflow and wait for completion
pmcmd startworkflow -sv IS -d Domain_INFA -u %INFA_USER% -p %INFA_PASS% -f TEST_FOLDER -wait wf_dummy_ff_to_ff

:: Check run status
pmcmd getworkflowdetails -sv IS -d Domain_INFA -u %INFA_USER% -p %INFA_PASS% -f TEST_FOLDER wf_dummy_ff_to_ff
```

## Notes for AI Agents Generating PowerCenter XML
- Always read `stm.yaml` as the authoritative spec; cross-check `samples/` and `STM.md`.
- Keep `SYSTEM` DTD paths valid for the target environment (`powrmart.dtd`, `impcntl.dtd`).
- Follow PowerCenter DTD element ordering (e.g., inside `<TARGET>`: `FLATFILE` → `TARGETFIELD` → `TABLEATTRIBUTE`).
- Avoid invalid `<TASKINSTANCE>` attributes (use `ISENABLED`, `NAME`, `REUSABLE`, `TASKNAME`, `TASKTYPE`, `TREAT_INPUTLINK_AS_AND`).
- Match `FLATFILE CODEPAGE` to the Integration Service codepage (`MS1252` on Windows ANSI codepage `2252`).
- After `pmrep objectimport`, confirm `0 Errors` and `Mapping <name> is VALID` before executing `pmcmd startworkflow`.
