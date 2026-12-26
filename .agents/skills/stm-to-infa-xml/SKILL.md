---
name: stm-to-infa-xml
description: >-
  Create, validate, replicate, and deploy Informatica PowerCenter 10.4.1 mappings
  from structured Source-to-Target Mapping (STM) specs (`STM_<mapping>.xlsx`,
  `field_mapping.csv`, `stm.yaml`, `STM.md`). Automatically detects human edits
  in Excel (`.xlsx`) or CSV (`.csv`), syncs `stm.yaml`, generates PowerCenter
  XML (`powrmart.dtd`), imports via `pmrep objectimport`, and executes/verifies
  workflows via `pmcmd startworkflow`.
---

# STM to Informatica PowerCenter XML (`10.4.1`)

Repeatable workflow for turning human-editable STM files (`STM_<mapping>.xlsx`,
`field_mapping.csv`, or `stm.yaml`) into a valid, imported, executed, and
verified Informatica PowerCenter `10.4.1` mapping.

## Repository Layout (Reference Root: `D:\STM to INFA xml skill\`)

```text
<project-root>/
├── README.md
├── .agents/skills/stm-to-infa-xml/
│   ├── SKILL.md
│   └── scripts/
│       ├── sync_stm_edits.py
│       └── stm_to_xml.py
├── schemas/stm.schema.json
└── mappings/
    └── <INFA_FOLDER>/
        └── <mapping_name>/
            ├── STM_<mapping_name>.xlsx  # Human-editable Excel STM (7 tabs)
            ├── field_mapping.csv        # Human-editable flat CSV matrix
            ├── stm.yaml                 # Canonical AI/machine spec (auto-synced)
            ├── STM.md                   # Human-readable spec (Mermaid diagram, tables, rules)
            ├── artifacts/
            │   ├── <mapping>.xml        # PowerCenter XML (pmrep objectimport ready)
            │   └── import_control.xml   # pmrep objectimport control file
            └── samples/
                ├── <source_file>
                └── expected_<target>
```

Golden reference templates:
- Pass-through: `mappings/TEST_FOLDER/m_dummy_ff_to_ff/`
- Expression transform: `mappings/TEST_FOLDER/m_dummy_ff_to_ff_v2/`

## Security Rules
- **Never** write plaintext passwords into `stm.yaml`, `STM.md`, `field_mapping.csv`, `.xlsx`, XML files, or committed scripts.
- Use environment variables (`%INFA_USER%`, `%INFA_PASS%` on Windows CMD or `$env:INFA_USER`, `$env:INFA_PASS` in PowerShell) when running `pmrep` / `pmcmd`.

## Step-by-Step Workflow

### 1. Detect & Sync Human Edits (`.xlsx` / `.csv` → `stm.yaml`)
Humans can edit **`STM_<mapping>.xlsx`** (`Field Mapping`, `Targets`, `Transformations` tabs) or **`field_mapping.csv`** directly — or edit **`stm.yaml`** directly.
Always run the sync check **first** before generating XML:
```cmd
python "<skill_dir>\scripts\sync_stm_edits.py" --dir "<mapping_dir>"
```
- `--source auto` (default) compares file modification timestamps (`mtime`) of `STM_*.xlsx`, `field_mapping.csv`, and `stm.yaml`, picks the newest human-edited file, prints `[ADDED]` / `[MODIFIED]` / `[REMOVED]` / `[SOURCE *]` / `[TARGET *]` / `[TRANSFORM *]` / `[PORT *]` / `[CONNECTOR *]` diffs, and updates `stm.yaml` (and `field_mapping.csv` if synced from `.xlsx`).
- For Excel syncs, every **present** sheet (`Sources`, `Targets`, `Field Mapping`, `Transformations`, `Connectors`) is applied using **full replace** semantics (items removed from Excel are removed from `stm.yaml`). Semicolon-separated `Key Attributes` (`Filter Condition=...; Join Type=...; Join Condition=...; Lookup Table=...; Lookup Condition=...; Associated Source=...`) are parsed dynamically into `snake_case` attributes, and `mapping.instances` is rebuilt automatically whenever topology changes.
- Empty sheets / 0-row CSVs are rejected/skipped by default unless `--allow-empty` is passed.
- Pass `--source xlsx` or `--source csv` to force syncing from a specific file, or `--dry-run` to preview the diff first.
- Update `STM.md` (including its Mermaid `flowchart LR` diagram) and `STM_<mapping>.xlsx` (if edits came from `.csv` or `stm.yaml`) so all views match.
- Validate `stm.yaml` against `schemas/stm.schema.json`.

### 2. Generate PowerCenter `10.4.1` XML (`artifacts/`)
Run the automated generator script:
```cmd
python "<skill_dir>\scripts\stm_to_xml.py" --dir "<mapping_dir>"
```
This emits `<mapping>.xml` and `import_control.xml` covering multiple `Source Qualifier`s, `Expression`, `Filter`, `Joiner`, `Lookup Procedure`, and generic transformation fallbacks, auto-generates sequential `<INSTANCE>` elements, validates connector referential integrity, and enforces these **verified PowerCenter `10.4.1` DTD rules**:
- Use repository metadata `REPOSITORY_VERSION="188.97"`, `VERSION="188"`, `CODEPAGE="UTF-8"`, `DATABASETYPE="Oracle"` (or match target repo).
- **Absolute `SYSTEM` DTD paths** (relative filenames fail unless `pmrep` runs from `server\bin`):
  - `<!DOCTYPE POWERMART SYSTEM "D:/Informatica/10.4.0/server/bin/powrmart.dtd">`
  - `<!DOCTYPE IMPORTPARAMS SYSTEM "D:/Informatica/10.4.0/server/bin/impcntl.dtd">`
- **Strict `<TARGET>` child order:** `KEYWORD* → FLATFILE? → XMLINFO? → GROUP* → TARGETFIELD* → TARGETINDEX* → TABLEATTRIBUTE* → METADATAEXTENSION*` (do not place `TABLEATTRIBUTE` before `TARGETFIELD`).
- **Valid `<TASKINSTANCE>` attributes only:** `DESCRIPTION`, `ISENABLED`, `NAME`, `REUSABLE`, `TASKNAME`, `TASKTYPE`, `TREAT_INPUTLINK_AS_AND` (do not emit invalid attributes like `FAIL_PARENT_IF_INSTANCE_DEPENDS_ON` or `FAIL_PARENT_IF_INSTANCE_FAILED`).
- **Flat-file codepage:** Set `FLATFILE CODEPAGE="MS1252"` when the Integration Service runs on Windows ANSI (`Codepage_Id=2252`) to avoid codepage mismatch (`LM_36011`).
- Remember PowerCenter prefixes header rows with `#` when `Header Options="Output Field Names"`.
- For `import_control.xml`, use `<FOLDERMAP>` matching source/target folder & repo, plus `<RESOLVECONFLICT><TYPEOBJECT OBJECTTYPENAME="ALL" RESOLUTION="REPLACE"/></RESOLVECONFLICT>`.
- **Note on portability:** When sharing `artifacts/*.xml` with another machine, note that `SYSTEM` DTD paths must be updated to match the recipient's `INFA_HOME/server/bin`.

### 3. Verify Informatica Environment Before Import
Required env vars (User scope):
- `INFA_HOME=D:\Informatica\10.4.0`
- `INFA_DOMAINS_FILE=D:\Informatica\10.4.0\domains.infa`
- `PATH` includes `D:\Informatica\10.4.0\server\bin` and Oracle `bin`

Quick health check (local lab defaults — confirm if environment differs):
- Domain: `Domain_INFA` (`localhost:6005`) · Admin Console: `http://localhost:6008`
- Repository Service: `PCRS` (Oracle `pc_repo`/`XE`, Normal mode)
- Integration Service: `IS` (`Codepage_Id=2252`, `DataMovementMode=Unicode`)
- Oracle: `OracleServiceXE` & `OracleXETNSListener` on `localhost:1521`

If `pmrep connect` hangs or `pmcmd pingservice` fails:
1. Check ports `6005`, `6006`, `6008` are listening.
2. If offline, Informatica needs to be started via `D:\InfaInstall\start_infa_fg.bat` (uses `-Xmx512m` for 8 GB RAM systems) — wait for `PmRepAgent` and `pmserver` to come up (cold boot can take several minutes).
3. Known Windows `10.4.1` pitfalls already handled on this machine:
   - Never use a hostname containing `_` (Java `URI` rejects underscores — use `localhost:6005`).
   - Keep `DisableExtendedStat=true` to avoid `sigar-amd64-winnt.dll` (`0xc0000409`) crashes.

### 4. Import, Validate, Execute & Verify
1. Copy sample input file to `$PMSourceFileDir\` (e.g., `D:\Informatica\10.4.0\server\infa_shared\SrcFiles\`).
2. Import and validate via `pmrep`:
   ```cmd
   pmrep connect -r PCRS -d Domain_INFA -n %INFA_USER% -x %INFA_PASS%
   pmrep objectimport -i "artifacts\<mapping>.xml" -c "artifacts\import_control.xml"
   ```
   Confirm output reports:
   - `Mapping <mapping_name> is VALID`
   - `0 Errors`
   - `objectimport completed successfully.`
3. Run workflow via `pmcmd`:
   ```cmd
   pmcmd startworkflow -sv IS -d Domain_INFA -u %INFA_USER% -p %INFA_PASS% -f <INFA_FOLDER> -wait <workflow_name>
   pmcmd getworkflowdetails -sv IS -d Domain_INFA -u %INFA_USER% -p %INFA_PASS% -f <INFA_FOLDER> <workflow_name>
   ```
   Confirm: `Execution succeeded.`
4. Verify output file in `$PMTargetFileDir\` matches `samples/expected_<target>` (content and row count).
5. Update `verification.last_verified_run` in `stm.yaml` and Section 7 in `STM.md` with date, `run_id`, import summary, and row count.
