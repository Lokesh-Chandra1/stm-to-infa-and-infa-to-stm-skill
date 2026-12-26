# Source-to-Target Mapping: `m_dummy_ff_to_ff_v2`

> **STM ID:** `STM-TEST-002` · **Version:** `2.0.0` · **Status:** `draft` · **Owner:** `Administrator` · **Date:** `2026-12-26`  
> **Machine/AI source of truth:** [stm.yaml](./stm.yaml) · **Excel matrix:** [field_mapping.csv](./field_mapping.csv) · **PowerCenter XML:** [dummy_ff_to_ff_v2.xml](./artifacts/dummy_ff_to_ff_v2.xml)

## 1. Overview
Enhanced flat-file mapping that reads `dummy_src.csv` via `FF_DUMMY_SRC` and **Source Qualifier** `SQ_FF_DUMMY_SRC`, applies standardization and label derivation in **Expression** `EXP_ENRICH`, and writes 4 enriched columns (`ID`, `NAME_UPPER`, `DEPT_CLEAN`, `FULL_LABEL`) to `dummy_tgt_v2.csv` (`FF_DUMMY_TGT_V2`).

## 2. Environment & Deployment Context
| Property | Value |
| :--- | :--- |
| **Platform** | Informatica PowerCenter `10.4.1` |
| **Domain / Gateway** | `Domain_INFA` (`localhost:6005`) |
| **Repository** | `PCRS` (Oracle, `UTF-8`, repo version `188.97`) |
| **Folder** | `TEST_FOLDER` |
| **Integration Service** | `IS` (`MS1252` / codepage `2252`, `Unicode` data movement) |
| **Mapping → Session → Workflow** | `m_dummy_ff_to_ff_v2` → `s_m_dummy_ff_to_ff_v2` → `wf_dummy_ff_to_ff_v2` |

## 3. Data Lineage Diagram

```mermaid
flowchart LR
    subgraph SRC["Source (Flat File)"]
        F1["FF_DUMMY_SRC\n(dummy_src.csv, skip header)"]
    end
    subgraph MAP["Mapping: m_dummy_ff_to_ff_v2"]
        SQ["SQ_FF_DUMMY_SRC\n(Source Qualifier)"]
        EXP["EXP_ENRICH\n(Expression)"]
    end
    subgraph TGT["Target (Flat File)"]
        T1["FF_DUMMY_TGT_V2\n(dummy_tgt_v2.csv, header w/ #)"]
    end
    F1 -->|"ID, NAME, DEPT"| SQ
    SQ -->|"ID, NAME, DEPT"| EXP
    EXP -->|"ID_OUT->ID, NAME_UPPER, DEPT_CLEAN, FULL_LABEL"| T1
```

**Workflow control flow:** `Start` → `s_m_dummy_ff_to_ff_v2` (on-demand scheduler, Integration Service `IS`).

## 4. Source & Target Definitions

### Source: `FF_DUMMY_SRC`
- **File path:** `$PMSourceFileDir\dummy_src.csv` ([sample](./samples/dummy_src.csv))
- **Format:** Delimited `,`, codepage `MS1252`, `Quote = NONE`, **`Skip Rows = 1`** (skips CSV header)

### Target: `FF_DUMMY_TGT_V2`
- **File path:** `$PMTargetFileDir\dummy_tgt_v2.csv` ([expected output](./samples/expected_dummy_tgt_v2.csv))
- **Format:** Delimited `,`, codepage `MS1252`, `Quote = NONE`, `Append = NO`, **`Header Options = Output Field Names`** *(PowerCenter prefixes the header line with `#`)*

## 5. Field-Level Mapping (`FM-001` – `FM-004`)

| Rule ID | Source Object | Source Field | Source Type | Transformation Chain | Target Object | Target Field | Target Type | Nullable | Rule Type | Expression / Transformation | Business Rule |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `FM-001` | `FF_DUMMY_SRC` | `ID` | `number(10,0)` | `SQ_FF_DUMMY_SRC` → `EXP_ENRICH (ID -> ID_OUT)` | `FF_DUMMY_TGT_V2` | `ID` | `number(10,0)` | YES | `DIRECT_MOVE` | `ID` | Pass source ID through `SQ_FF_DUMMY_SRC` and `EXP_ENRICH.ID_OUT` to target `ID` without modification. |
| `FM-002` | `FF_DUMMY_SRC` | `NAME` | `string(50)` | `SQ_FF_DUMMY_SRC` → `EXP_ENRICH (NAME -> NAME_UPPER)` | `FF_DUMMY_TGT_V2` | `NAME_UPPER` | `string(50)` | YES | `EXPRESSION` | `UPPER(LTRIM(RTRIM(NAME)))` | Trim whitespace and uppercase source `NAME`. |
| `FM-003` | `FF_DUMMY_SRC` | `DEPT` | `string(50)` | `SQ_FF_DUMMY_SRC` → `EXP_ENRICH (DEPT -> DEPT_CLEAN)` | `FF_DUMMY_TGT_V2` | `DEPT_CLEAN` | `string(50)` | YES | `EXPRESSION` | `UPPER(LTRIM(RTRIM(DEPT)))` | Trim whitespace and uppercase source `DEPT`. |
| `FM-004` | `FF_DUMMY_SRC` | `NAME, DEPT` | `string(50)` | `SQ_FF_DUMMY_SRC` → `EXP_ENRICH (NAME, DEPT -> FULL_LABEL)` | `FF_DUMMY_TGT_V2` | `FULL_LABEL` | `string(120)` | YES | `EXPRESSION` | `UPPER(LTRIM(RTRIM(NAME))) \|\| ' [' \|\| UPPER(LTRIM(RTRIM(DEPT))) \|\| ']'` | Concatenate standardized uppercase `NAME` and `DEPT` formatted as `NAME [DEPT]`. |

## 6. Session & Workflow Configuration
- **Session:** `s_m_dummy_ff_to_ff_v2` (non-reusable, `Sort Order = Binary`, `Treat source rows as = Insert`, `Commit Type = Target`, `Commit Interval = 10000`, `Commit on EOF = YES`)
- **Workflow:** `wf_dummy_ff_to_ff_v2` (`IS`, `ONDEMAND` scheduler)
- **Logs:** `$PMSessionLogDir\s_m_dummy_ff_to_ff_v2.log` · `$PMWorkflowLogDir\wf_dummy_ff_to_ff_v2.log`

## 7. Verification & Test Plan

| Sample Input (`samples/dummy_src.csv`) | Expected Output (`samples/expected_dummy_tgt_v2.csv`) |
| :--- | :--- |
| `ID,NAME,DEPT` | `#ID,NAME_UPPER,DEPT_CLEAN,FULL_LABEL` |
| `1,Alice,Engineering` | `1,ALICE,ENGINEERING,ALICE [ENGINEERING]` |
| `2,Bob,Data` | `2,BOB,DATA,BOB [DATA]` |
| `3,Charlie,Analytics` | `3,CHARLIE,ANALYTICS,CHARLIE [ANALYTICS]` |

## 8. Reproduce / Run
```cmd
:: Set credentials in your shell (never commit passwords)
pmrep connect -r PCRS -d Domain_INFA -n %INFA_USER% -x %INFA_PASS%
pmrep objectimport -i "artifacts\dummy_ff_to_ff_v2.xml" -c "artifacts\import_control.xml"
pmcmd startworkflow -sv IS -d Domain_INFA -u %INFA_USER% -p %INFA_PASS% -f TEST_FOLDER -wait wf_dummy_ff_to_ff_v2
```
