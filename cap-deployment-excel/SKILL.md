---
name: cap-deployment-excel
description: Fills the Cellnex CAP change-request Excel ("Excel de subida", EXCEL-SUBIDA, Gestión del cambio) from a release tag worksheet and its Jira issue (CDM-XXXXX in EXTERNAL_SOURCES.JIRA_PRO.ODS_ISSUES): Datos generales (title, project, ID, description, dates, environment, roles) and task 2.1 "Execute TAG <tag>". Use when the user asks for the Excel de subida, change request or "gestión del cambio" of a tag. Always returns the filled .xlsx.
---

# CAP change-request Excel ("Excel de subida")

Run from the project root (it connects with your own Snowflake user from `config/snw_user.json`, SSO through the browser). Snowflake access is **read-only** (the Jira issue).

```powershell
python "<this skill dir>\build_deployment_excel.py" --tag-file out/<SOURCE>/TAG_<NAME>.sql [--tag cdm-XXXXX_vN] [--jira-key CDM-XXXXX] [--request-date dd/mm/yyyy] [--deploy-date dd/mm/yyyy] [--environment PRO] [--author "Nicolas Gorostidi"] [--author-email nicolas.gorostidi@sdggroup.com] [--output file.xlsx]
```

- `--tag-file`: worksheet produced by the `snowflake-release-tag` skill. Its `QUERY_TAG` is the tag name used in task 2.1, unless `--tag` is given.
- `--tag`: the CICD tag name with its version (`cdm-9179_v8`), used in task 2.1 instead of the script's `QUERY_TAG`.
- The Jira key is the number right after `cdm` in the tag name (`--tag`, else `QUERY_TAG`), without version suffixes (`cdm-9179_v8`, `CDM-9179_1` → `CDM-9179`). Pass `--jira-key` when the tag is not named after the Jira task, or has no `cdm-` key.
- **Dates and environment come from the user's prompt** (2.1 fecha de solicitud, 2.2 propuesta prevista de implantación, 2.3 entorno). When the prompt does not give them: request date = today, environment = `PRO`, and deploy date = the **Friday of the request week** (Monday-Sunday) for `PRO`, the request date otherwise. Say so when handing over the file. (Production release days may be fixed later: then pass `--deploy-date`.)
- **Author** (solicitante, contacto técnico, validador técnico) is the user running the skill: default Nicolas Gorostidi / nicolas.gorostidi@sdggroup.com; for another user pass `--author` and `--author-email`.
- The template is `assets/EXCEL-SUBIDA.xlsx`; `--template` overrides it.

Output: `EXCEL_SUBIDA_<KEY>.xlsx` next to the tag file. Always hand it to the user.

## Cells filled

**Datos generales**

| Cell | Field | Value |
|---|---|---|
| C9 | 1.1 Título | Jira `summary` (same as the Word deployment name) |
| C10 | 1.2 Nombre de proyecto | `CAP` |
| C11 | 1.3 ID Proyecto | Jira key |
| C13 | 1.5 País afectado | `GLOBAL` |
| C14 | 1.6 Motivo del cambio | `Change requested by corporate users to improve production data` (always) |
| C15 | 1.7 Descripción detallada | Jira `description` (same as the Word) |
| C16 | 1.8 Consecuencia de la no implementación | `No one may access the information stored in these fields.` |
| C19 / C20 / C21 | 2.1 / 2.2 / 2.3 | request date, deploy date, environment (from the prompt) |
| C33-C35, I33-I35 | Solicitante, Contacto técnico, Validador técnico | author name and e-mail |
| C36 | Responsable Cellnex | Raúl Caro (e-mail in I36 kept) |

**Tareas** (dates are the deploy date, shown `dd/mm/yyyy hh:mm`)

| Cell | Field | Value |
|---|---|---|
| C19 / D19 / E19 | 2.1 Descripción / Inicio / Fin | `Execute TAG <full tag name, with version>` / deploy date 09:00 / deploy date 09:30 |
| C31 / D31 / E31 | 3.1 Descripción / Inicio / Fin | `Launch Validation Script` / deploy date 09:00 / deploy date 09:30 |

Everything else is left exactly as in the template (C12 "ID incidencia", duration, responsible and the rest of the tasks too).

## Implementation notes

The template has form controls, a WMF image and data-validation extensions that openpyxl drops, so the script edits `xl/worksheets/sheet2.xml` (Datos generales) and `sheet3.xml` (Tareas) directly: the cell keeps its style and gets an inline string (or a date serial), and every other part of the file is copied byte for byte. The task date cells have no date format in the template, so `xl/styles.xml` gets one extra `numFmt` (`dd/mm/yyyy hh:mm`) and a copy of the D19 cell style using it. If the template changes, check that these parts and cell references still match.

To check the result, open it read-only with Excel COM and read the cells (`Range(...).Text`); only those three parts should differ from the template.
