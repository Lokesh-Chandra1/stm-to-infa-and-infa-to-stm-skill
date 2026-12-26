# STM to Informatica PowerCenter XML — Workspace

Standardized, Git-friendly, **AI-agent-parseable + human-readable** Source-to-Target Mapping (STM) repository for Informatica PowerCenter `10.4.1`.

## Folder Structure

```text
STM to INFA xml skill/
├── README.md                          # This guide & replication checklist
├── LICENSE                            # MIT
├── requirements.txt                   # Python deps: openpyxl, PyYAML
├── .agents/skills/
│   ├── stm-to-infa-xml/               # Forward skill: .xlsx/.csv/stm.yaml -> XML -> import/run
│   │   ├── SKILL.md
│   │   └── scripts/
│   │       ├── sync_stm_edits.py      # Syncs human .xlsx or .csv edits into stm.yaml
│   │       └── stm_to_xml.py          # Generates PowerCenter XML + import_control.xml
│   └── infa-to-stm-xlsx/              # Reverse skill: PowerCenter XML -> STM Excel (.xlsx)
│       ├── SKILL.md
│       └── scripts/xml_to_stm_xlsx.py
├── schemas/
│   └── stm.schema.json                # JSON Schema for validating any stm.yaml
├── reviews/                           # Sample reverse-skill output (existing mapping -> STM)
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

## Setup

```cmd
pip install -r requirements.txt
```

### Environment variables

Nothing machine-specific needs editing in code. Defaults are the author's
lab (PowerCenter `10.4.1` installed under `D:\Informatica\10.4.0`); override
any of them for your environment:

| Variable | Purpose | Default |
| :--- | :--- | :--- |
| `INFA_HOME` | Informatica install root; DTDs resolve to `%INFA_HOME%\server\bin\` | `D:/Informatica/10.4.0` |
| `INFA_POWRMART_DTD` | Explicit `powrmart.dtd` path (wins over `stm.yaml`) | derived from `INFA_HOME` |
| `INFA_IMPCNTL_DTD` | Explicit `impcntl.dtd` path (wins over `stm.yaml`) | derived from `INFA_HOME` |
| `INFA_DOMAIN` | Domain name for generated XML | `stm.yaml`, else `Domain_INFA` |
| `INFA_REPO` | Repository Service name | `stm.yaml`, else `PCRS` |
| `INFA_IS` | Integration Service name | `stm.yaml`, else `IS` |
| `INFA_USER` / `INFA_PASS` | `pmrep` / `pmcmd` credentials (never commit these) | — |

## Verified Reference Examples
- [`mappings/TEST_FOLDER/m_dummy_ff_to_ff/`](./mappings/TEST_FOLDER/m_dummy_ff_to_ff/STM.md) — Pass-through Flat File (`dummy_src.csv`) → Source Qualifier → Flat File (`dummy_tgt.csv`), verified on PowerCenter `10.4.1` (`PCRS` / `IS`).
- [`mappings/TEST_FOLDER/m_dummy_ff_to_ff_v2/`](./mappings/TEST_FOLDER/m_dummy_ff_to_ff_v2/STM.md) — Same flow with an Expression transformation (golden template for transform mappings).
- [`reviews/existing_stm/`](./reviews/existing_stm/STM.md) — Sample output of the reverse skill (`infa-to-stm-xlsx`) run against the pass-through mapping's XML.

> The example mappings under `mappings/` and `reviews/` keep the author's lab
> values (`Domain_INFA`, `PCRS`, `D:/Informatica/10.4.0/...`) because their
> artifacts are the verified ones. Set the environment variables above — or
> edit `environment:` in your copy's `stm.yaml` — before importing elsewhere.

## Replicate for a New Mapping
1. Copy `mappings/TEST_FOLDER/m_dummy_ff_to_ff/` → `mappings/<TARGET_FOLDER>/<new_mapping_name>/`.
2. Edit **`stm.yaml`** first (single source of truth).
3. Update **`field_mapping.csv`** and **`STM.md`** to match (or ask the AI agent to keep all three in sync).
4. Validate `stm.yaml` against `schemas/stm.schema.json`.
5. Generate `artifacts/<new_mapping_name>.xml` and `artifacts/import_control.xml` from `stm.yaml`:
   `python .agents\skills\stm-to-infa-xml\scripts\stm_to_xml.py --dir mappings\<TARGET_FOLDER>\<new_mapping_name>`
6. Place sample input data in `$PMSourceFileDir\` and run:

```cmd
:: Import XML (set INFA_USER / INFA_PASS in your shell first)
pmrep connect -r %INFA_REPO% -d %INFA_DOMAIN% -n %INFA_USER% -x %INFA_PASS%
pmrep objectimport -i "artifacts\dummy_ff_to_ff.xml" -c "artifacts\import_control.xml"

:: Execute workflow and wait for completion
pmcmd startworkflow -sv %INFA_IS% -d %INFA_DOMAIN% -u %INFA_USER% -p %INFA_PASS% -f TEST_FOLDER -wait wf_dummy_ff_to_ff

:: Check run status
pmcmd getworkflowdetails -sv %INFA_IS% -d %INFA_DOMAIN% -u %INFA_USER% -p %INFA_PASS% -f TEST_FOLDER wf_dummy_ff_to_ff
```

## Notes for AI Agents Generating PowerCenter XML
- Always read `stm.yaml` as the authoritative spec; cross-check `samples/` and `STM.md`.
- Keep `SYSTEM` DTD paths valid for the target environment (`powrmart.dtd`, `impcntl.dtd`).
- Follow PowerCenter DTD element ordering (e.g., inside `<TARGET>`: `FLATFILE` → `TARGETFIELD` → `TABLEATTRIBUTE`).
- Avoid invalid `<TASKINSTANCE>` attributes (use `ISENABLED`, `NAME`, `REUSABLE`, `TASKNAME`, `TASKTYPE`, `TREAT_INPUTLINK_AS_AND`).
- Match `FLATFILE CODEPAGE` to the Integration Service codepage (`MS1252` on Windows ANSI codepage `2252`).
- After `pmrep objectimport`, confirm `0 Errors` and `Mapping <name> is VALID` before executing `pmcmd startworkflow`.

## License

MIT — see [LICENSE](./LICENSE).
