---
name: cap-dm-lineage-excel
description: Builds the formatted lineage/documentation Excel of a CAP_DM table (one row per DM column with its origin CAP_DM -> CAP_DWH -> CAP_ODS -> CAP_STA and the S1 System / Table / Field), connecting to Snowflake CAP_PRO with your own user. Traces each column through CAP_TECH_ETL_JOB_MASTER insert queries, CAP_TECH.DDL_VIEWS, CTEs/subqueries and dictionaries (CAP_TECH_DIM_DICTIONARIES ENTITY + CODE_SET, the manual Excel dictionary CAP_STA_XLS_DICTIONARY, SAP SELECT_OPTIONS STA tables), plus manual Excel tables (CAP_TECH_XLS_*). Use when the user asks for the lineage, origins, "documentación", "Excel de documentación" or "Excel de linaje" of a DM table/entity (e.g. "saca el excel de AAD_GROUP").
---

# CAP DM lineage Excel

Run from the project root (`C:\Users\nicolas.gorostidi\Desktop\AutoDocu`): it connects with your own Snowflake user from `config/snw_user.json` (SSO through the browser, `USE SECONDARY ROLES ALL`). Snowflake access is **read-only** (metadata and the master / DDL tables).

```powershell
python "<this skill dir>\build_lineage_excel.py" --table <ENTITY> [--target-table CAP_DM_<ENTITY>_TMP] [--view <VIEW>] [--domain "<Data Domain>"] [--created-by "Nicolas Gorostidi"] [--output-dir out] [--database CAP_PRO]
```

- `--table`: entity without prefix/suffix (`AAD_GROUP`, `SITE`, `WAREHOUSE`). It is the "Data Entity" and "Entity View" of the Excel.
- `--target-table`: DM table to document; default `CAP_DM_<ENTITY>_TMP`. Pass it only when the user names another table.
- `--domain`: "Data Domain" in the header (G1-H2). The Development Assistant apps ask for it on the entity screen and pass it every time (empty = blank cell). From Claude Code take it from the prompt; if it is not given it stays `Domain` (say so when handing over).
- `--created-by`: the user running the skill (default Nicolas Gorostidi).
- Requires `sqlglot`, `snowflake-snowpark-python`, `pandas`, `openpyxl` (`python -m pip install --user sqlglot` if missing).

- `--view`: the entity's `CAP_DM` view; by default the view whose main `FROM` is the DM table (`CAP_PRO.CAP_TECH.DDL_VIEWS`; e.g. `CAP_DM_AAD_GROUP_TMP` → `GROUP_AAD`), or the entity if there is none. Pass it when the script warns about several views.
- `--database` (default `CAP_PRO`): database every query reads (master, DDL_VIEWS, INFORMATION_SCHEMA, dictionaries). Use `CAP_DEV` for an entity still only in development; views missing from `DDL_VIEWS` (a periodic copy) are read from `INFORMATION_SCHEMA.VIEWS`. The Development Assistant app always passes `CAP_DEV`.

Output: `out\<view lowercase> <YYYYMMDD>.xlsx` (e.g. `out\group_aad 20261025.xlsx`), the same name the entity Word (`cap-entity-doc` skill) cites in 3.1. Only the Excel is written in the project; the full trace with `lineage_path` per column goes to `%TEMP%\cap-dm-lineage-excel\<ENTITY>_lineage.csv` (path printed at the end), for reviewing. Always hand over the Excel path, and mention the columns whose S1 Table / Field ended up empty or `N/A` (read them from the CSV) and any `[WARN]` / `[TRACE]` lines printed.

## How the origin of each column is resolved

1. DM query = `DS_INSERT_QUERY` of the target table in `CAP_PRO.CAP_TECH.CAP_TECH_ETL_JOB_MASTER`; DM columns = `CAP_PRO.INFORMATION_SCHEMA.COLUMNS` (ordinal order). Each projection of the main SELECT is parsed with sqlglot.
2. **Dictionaries**: if the column is followed (CTEs/subqueries) to a `CAP_DM_DICTIONARY[_BE|_ENERGY|_AGORA|_MULTILANGUAGE...][_TMP]`, its `CODE_SET` and **all its `ENTITY` filters** (e.g. `WHERE ENTITY='SITE' OR ENTITY='COUNTRY'`) are read only from the SELECTs the column passes through, so several `D1`, `D2`... joins never mix. Fallback: by alias of the DM column. The origin is then searched in the same order `CAP_TECH.LOAD_DICTIONARY_CAP` loads the dictionary:
   1. `CAP_TECH_DIM_DICTIONARIES` (CODE_SET + ENTITY, preferring `ID_PROJECT` = dictionary variant, `CAP_DM_DICTIONARY_TMP` → `CAP`, and `ID_ACTIVE = 1`) → ODS table / `DS_DIC`, then traced ODS → STA with the generic logic (step 3).
   2. **Manual Excel dictionary** `CAP_STA.CAP_STA_XLS_DICTIONARY` (CODE_SET + ENTITY) → S1 Table `XLS_DICTIONARY`, S1 Field the CODE_SET.
   3. SAP select options `CAP_STA_SAP_SC_SELECT_OPTIONS_V3_MASTER` → `_V3_TRANSLATE` → `_V2`.
3. **Generic**: the column is followed through CTEs/subqueries to a physical table/view, then hop by hop: table → its master query (exact match, then fuzzy), view → `CAP_PRO.CAP_TECH.DDL_VIEWS.VIEW_DEFINITION`, until a `CAP_STA` table or a manual Excel `CAP_TECH_XLS_*` (max 20 hops, cycle-safe). Ambiguous sources are disambiguated with `INFORMATION_SCHEMA` columns; CASE/IFF/COALESCE take the first value branch; `INSERT INTO t (cols) SELECT` is mapped by position.
   - **Dictionary inside an intermediate table** (e.g. `CAP_DM_OBJECTS_PER_CHARACTERISTIC_TMP.DS_CHAR_OPTION_DESCRIPTION` ← `CAP_DM_DICTIONARY_BE_TMP` with `ENTITY='CHAR_OPTION'`, `CODE_SET='ID_CHAR_OPTION'`): the same dictionary logic of step 2 is applied on that table's query, and the trace goes on from the dictionary's ODS (characteristics end in `CAP_STA_SAP_CAWNT.ATWTB`).
   - **Table with no source for the column** (no definition, or its SQL does not resolve it), in order: the `AUDIT_RECORD_SOURCE` of its rows when it names a single table with the same column, also without the `CAP_` prefix (only for tables without definition and for audit columns; e.g. `CAP_DWH_S_COUNTRY` → `CAP_TECH_XLS_COUNTRY`); then the manual exceptions `TABLE_SOURCE_OVERRIDES` (`CAP_DWH_S_REGION` → `CAP_ODS_SAP_T005U`, `CAP_DWH_S_SUPRAREGION` → `CAP_ODS_SAP_ZRECADDRCOMAUTT`; add new ones there); for audit columns, finally the main `FROM` table of its query.
   - **Audit columns**: `AUDIT_LOAD_JOB` / `AUDIT_RECORD_SOURCE` are traced to the STA the table comes from (e.g. `CAP_DWH_S_SITE` → `CAP_ODS_SAP_SITE_R3` → `CAP_STA_SAP_VIBDAO`), `ETL` if none; `AUDIT_LAST_SEEN_DATE` is always `ETL`.
4. **S1 System** = `ID_PROJECT` of the target table in the master: `AGORA`, `LIM` → `HANA Pro`; `BE`, `ENERGY`, `FINANCE`, `GLOBAL` → `C3P`; anything else → the ID_PROJECT itself. Exceptions by STA table name (`S1_SYSTEM_EXCEPTIONS`): contains `sdesk` → `sdesk`; contains `_XLS_` → `XLS`. **S1 Table** = STA table without `CAP_STA_` / `CAP_TECH_` / `SAP_`; **S1 Field** = last field of the lineage path, upper case. **ETL rows** (S1 Full Name and S1 System = `ETL`, S1 Table and S1 Field empty): literals / functions computed by the ETL (e.g. `DT_EXECUTION_DATE`), `AUDIT_LAST_SEEN_DATE`, and, when no STA origin is reached, audit columns, calculated flags `CF_*` and columns whose source table cannot be identified (`UNKNOWN`).

The tunables (`STA_SELECT_OPTIONS_TABLES`, `STA_CODE_SET_COLUMN_HINTS`, `STA_FIELD_MODE`, `XLS_DICTIONARY_TABLE`, `ORIGIN_TABLE_RE`, `TABLE_SOURCE_OVERRIDES`, `AUDIT_TRACED_COLUMNS`, `AUDIT_ETL_COLUMNS`, `S1_SYSTEM_*`, `VIEW_DDL_TABLE`, `MAX_HOPS`) are constants at the top of the script. When the user says where a table is loaded from, add it to `TABLE_SOURCE_OVERRIDES` (in both copies of the script).

When handing over, list the columns still without origin from the CSV: `origin_reached` False and S1 System not `ETL`.

Known limitation: a `CASE` with two different sources (e.g. `CASE WHEN SITE.ID_MANAGING_COUNTRY IS NULL THEN G5.DS_COUNTRY ELSE SITE.DS_MANAGING_COUNTRY END`) is documented with the first value branch only; mention it when handing over so the second source can go in S2.

## Excel layout (sheet `Sheet1`)

- Rows 1-2, metadata (bold label on `D9D9D9`, size 9, centered): B1 `Formula` / B2 `To Cellnex DGC`; D1-E1 Created by; D2-E2 Created at (today, dd/mm/yyyy); G1-H1 Data Domain; G2-H2 Data Entity.
- Row 5, merged section titles (white bold 10, no border): A-G `CAP` `00B0F0`, H-I `92D050`, J-N `SOURCE 1` `ED7D31`, O-S `SOURCE 2` `4472C4`, T-W `SOURCE 3` `7030A0`.
- Row 6, group labels on `404040` (ID_COLUMN, COMMENTS, KEY_TYPE, ID_COLUMN_KEY, ID_SYSTEM_FIELD / SYSTEM / TABLE / FIELD per source).
- Row 7, column headers on `404040`, white bold 9, wrapped: CAP Full Name, Order, Reps View, CAP Schema, Entity View, Entity View Field, Comments, Key Type, CAP Full Name Key, S1 Full Name, S1 System, S1 Table, S1 Field, S1 Field Details, S2 ... S3 Field (23 columns, A-W).
- Data from row 8: size 9, thin bottom border `A6A6A6`, zebra `F2F2F2` on odd rows, height 16; Order and Reps View centered. `CAP Full Name` = `CAP_DM > <ENTITY> > <field>`, `S1 Full Name` = `<system> > <table> > <field>`; S2/S3 and Comments are left empty for manual completion. Key Type follows the CAP naming convention: `ID_<ENTITY>_CAP` = `PK CAP` (encrypted primary key), `ID_<ENTITY>` = `PK Source` (business key), any other `ID_<X>_CAP` = `FK CAP`, and `ID_<X>` = `FK Source` when `ID_<X>_CAP` is also in the table or `<X>` is another CAP_DM entity (`CAP_DM_<X>_TMP`).
- Widths: `len * 1.1 + 3`, between 12 and 45; B ≥ 25, D ≥ 20. Freeze panes at A8, gridlines hidden.

The project copy of this script is `main_service_user.py` in AutoDocu; keep both in sync when the logic changes.
