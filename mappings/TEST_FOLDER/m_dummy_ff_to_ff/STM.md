# Source-to-Target Mapping: `m_dummy_ff_to_ff`

> **STM ID:** `STM-TEST-001` · **Version:** `1.0.0` · **Status:** `verified` · **Owner:** `Administrator` · **Date:** `2026-12-26`  
> **Machine/AI source of truth:** [stm.yaml](./stm.yaml) · **Excel matrix:** [field_mapping.csv](./field_mapping.csv) · **PowerCenter XML:** [dummy_ff_to_ff.xml](./artifacts/dummy_ff_to_ff.xml)

## 1. Overview
Pass-through reference mapping that reads a delimited CSV file (`dummy_src.csv`), passes all columns through a **Source Qualifier**, and writes them to a delimited CSV target file (`dummy_tgt.csv`).

## 2. Environment & Deployment Context
| Property | Value |
| :--- | :--- |
| **Platform** | Informatica PowerCenter `10.4.1` |
| **Domain / Gateway** | `Domain_INFA` (`localhost:6005`) |
| **Repository** | `PCRS` (Oracle, `UTF-8`, repo version `188.97`) |
| **Folder** | `TEST_FOLDER` |
| **Integration Service** | `IS` (`MS1252` / codepage `2252`, `Unicode` data movement) |
| **Mapping → Session → Workflow** | `m_dummy_ff_to_ff` → `s_m_dummy_ff_to_ff` → `wf_dummy_ff_to_ff` |

## 3. Data Lineage Diagram

```mermaid
flowchart LR
    subgraph SRC["Source (Flat File)"]
        F1["FF_DUMMY_SRC\n(dummy_src.csv, skip header)"]
    end
    subgraph MAP["Mapping: m_dummy_ff_to_ff"]
        SQ["SQ_FF_DUMMY_SRC\n(Source Qualifier)"]
    end
    subgraph TGT["Target (Flat File)"]
        T1["FF_DUMMY_TGT\n(dummy_tgt.csv, header w/ #)"]
    end
    F1 -->|"ID, NAME, DEPT"| SQ
    SQ -->|"ID, NAME, DEPT"| T1
```

**Workflow control flow:** `Start` → `s_m_dummy_ff_to_ff` (on-demand scheduler, Integration Service `IS`).

## 4. Source & Target Definitions

### Source: `FF_DUMMY_SRC`
- **File path:** `$PMSourceFileDir\dummy_src.csv` ([sample](./samples/dummy_src.csv))
- **Format:** Delimited `,`, codepage `MS1252`, `Quote = NONE`, **`Skip Rows = 1`** (skips CSV header)

### Target: `FF_DUMMY_TGT`
- **File path:** `$PMTargetFileDir\dummy_tgt.csv` ([expected output](./samples/expected_dummy_tgt.csv))
- **Format:** Delimited `,`, codepage `MS1252`, `Quote = NONE`, `Append = NO`, **`Header Options = Output Field Names`** *(PowerCenter prefixes the header line with `#`)*

## 5. Field-Level Mapping (`FM-001` – `FM-003`)

| Rule ID | Source Object | Source Field | Source Type | SQ Port / Type | Target Object | Target Field | Target Type | Nullable | Rule Type | Expression / Transformation | Business Rule |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `FM-001` | `FF_DUMMY_SRC` | `ID` | `number(10,0)` | `ID` `decimal(10,0)` | `FF_DUMMY_TGT` | `ID` | `number(10,0)` | YES | `DIRECT_MOVE` | `ID` | Pass source ID directly to target ID without modification. |
| `FM-002` | `FF_DUMMY_SRC` | `NAME` | `string(50)` | `NAME` `string(50)` | `FF_DUMMY_TGT` | `NAME` | `string(50)` | YES | `DIRECT_MOVE` | `NAME` | Pass source NAME directly to target NAME without modification. |
| `FM-003` | `FF_DUMMY_SRC` | `DEPT` | `string(50)` | `DEPT` `string(50)` | `FF_DUMMY_TGT` | `DEPT` | `string(50)` | YES | `DIRECT_MOVE` | `DEPT` | Pass source DEPT directly to target DEPT without modification. |

## 6. Session & Workflow Configuration
- **Session:** `s_m_dummy_ff_to_ff` (non-reusable, `Sort Order = Binary`, `Treat source rows as = Insert`, `Commit Type = Target`, `Commit Interval = 10000`, `Commit on EOF = YES`)
- **Workflow:** `wf_dummy_ff_to_ff` (`IS`, `ONDEMAND` scheduler)
- **Logs:** `$PMSessionLogDir\s_m_dummy_ff_to_ff.log` · `$PMWorkflowLogDir\wf_dummy_ff_to_ff.log`

## 7. Verification & Test Results

| Sample Input (`samples/dummy_src.csv`) | Expected Output (`samples/expected_dummy_tgt.csv`) |
| :--- | :--- |
| `ID,NAME,DEPT` | `#ID,NAME,DEPT` |
| `1,Alice,Engineering` | `1,Alice,Engineering` |
| `2,Bob,Data` | `2,Bob,Data` |
| `3,Charlie,Analytics` | `3,Charlie,Analytics` |

**Last verified run (`2026-12-26`, `run id [2]`):**
- `pmrep objectimport`: `m_dummy_ff_to_ff is VALID` (`4 Processed, 0 Errors`)
- `pmcmd startworkflow`: `INFO: Workflow [wf_dummy_ff_to_ff]: Execution succeeded.`
- Row count: `3` source data rows → `3` target data rows (+ `#`-prefixed header)

## 8. Reproduce / Re-Run
```cmd
:: Set credentials in your shell (never commit passwords)
pmrep connect -r PCRS -d Domain_INFA -n %INFA_USER% -x %INFA_PASS%
pmrep objectimport -i "artifacts\dummy_ff_to_ff.xml" -c "artifacts\import_control.xml"
pmcmd startworkflow -sv IS -d Domain_INFA -u %INFA_USER% -p %INFA_PASS% -f TEST_FOLDER -wait wf_dummy_ff_to_ff
```
