# Source-to-Target Mapping: `m_dummy_ff_to_ff`

> **Folder:** `TEST_FOLDER` · **Repository:** `PCRS` · **Generated from:** `dummy_ff_to_ff.xml`  
> **Excel STM:** `STM_m_dummy_ff_to_ff.xlsx` · **Machine spec:** `stm.yaml` · **CSV matrix:** `field_mapping.csv`

## Lineage Diagram

```mermaid
flowchart LR
    FF_DUMMY_SRC["FF_DUMMY_SRC"] --> SQ_FF_DUMMY_SRC["SQ_FF_DUMMY_SRC"]
    SQ_FF_DUMMY_SRC["SQ_FF_DUMMY_SRC"] --> FF_DUMMY_TGT["FF_DUMMY_TGT"]
```

## Field-Level Mapping

| Rule ID | Source | Type | Transformation Chain | Target | Type | Rule | Expression |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `FM-001` | `FF_DUMMY_SRC.ID` | `number(10,0)` | `SQ_FF_DUMMY_SRC (Source Qualifier)` | `FF_DUMMY_TGT.ID` | `number(10,0)` | `DIRECT_MOVE` | `ID` |
| `FM-002` | `FF_DUMMY_SRC.NAME` | `string(50,0)` | `SQ_FF_DUMMY_SRC (Source Qualifier)` | `FF_DUMMY_TGT.NAME` | `string(50,0)` | `DIRECT_MOVE` | `NAME` |
| `FM-003` | `FF_DUMMY_SRC.DEPT` | `string(50,0)` | `SQ_FF_DUMMY_SRC (Source Qualifier)` | `FF_DUMMY_TGT.DEPT` | `string(50,0)` | `DIRECT_MOVE` | `DEPT` |
