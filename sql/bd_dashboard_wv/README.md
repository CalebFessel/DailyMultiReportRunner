# Business Development Dashboard: WV

MySQL queries for the BD dashboard, run against the Lynx TraumaSoft database. Each report file is one self-contained `SELECT` statement with no `SET` variables and no temp tables, so you can paste it straight into a dashboard or BI tool.

| File | Report | Grain |
|---|---|---|
| `00_schema_discovery.sql` | Read-only checks to run **first** | n/a |
| `01_call_turndown_detail.sql` | Call turndown detail (Turndown + BD Denied) | one row per trip leg |
| `02_turndowns_by_division_facility.sql` | Turndowns by division and facility, split WC / ALS / BLS | division × facility |
| `03_turndown_reasons.sql` | Turndown and BD Denied reasons, split WC / ALS / BLS | division × outcome × reason |
| `04_monthly_volume_by_facility.sql` | Monthly volume by facility, with capture rate | month × facility |

The queries need **MySQL 8.0+** because they use CTEs, and `03` also uses a window function. Query #1 in `00_schema_discovery.sql` shows the server version.

## Definitions

| Term | Rule |
|---|---|
| **Level of service** | Call type name (`sched_unit_types.name`) bucketed as: contains `WHEEL`, `W/C` or the word `WC` gives **WC**; contains `BLS` gives **BLS**; contains `ALS` gives **ALS**; anything else (CCT, SCT, …) gives **Other**. Reports 01–03 show only WC, ALS and BLS. Report 04 also has an `Other` column. |
| **Facility** | Pickup facility. If the pickup has no facility (for example a residence-to-facility trip), the drop-off facility is used instead. `facility_role` says which one was used. |
| **Division** | Cost center on the trip. If the trip has none, the assigned unit's cost center is used. |
| **WV only** | The facility's state is `WV`. You can also set `division_like` (for example `'WV%'`) so that WV-division trips with no facility, such as residence to residence, are included. |
| **Completed** | `last_status_id` in `2,3,4,5,6,7`. This is the same set the existing OTP report uses. |
| **Turndown** | `last_status_id` in `turndown_status_ids`. |
| **BD Denied** | `last_status_id` in `bd_denied_status_ids`, **or** a reason text matching `%BD%DENIED%` on a trip that wasn't completed. |
| **Lost calls / lost %** | Turndown + BD Denied, as a share of all requests (completed + lost). |
| **Capture %** | Completed as a share of all requests. |
| **Date window** | Based on pickup time. It runs from the first day of the month 12 months ago through today, so the current month is partial; report 04 flags it with `is_partial_month`. |

## Parameters

All the settings are in the `params` CTE at the top of each report file. The `params` and `trip_requests` blocks are identical across files 01–04, so when you change one, make the same change in the others.

## Before first use: confirm the schema

These names are already proven by the existing `Script` (the daily runner):
`cad_trip_legs`, `cad_trip_legs_rev` (`leg_id`, `rev`, `unit_id`, `calltype_id`, `pickup_time`, `last_status_id`, `deleted`), `sched_unit_types`, `sched_units.cost_center_id` and `cost_centers`.

These names are **assumed** and marked `/*VERIFY*/` in files 01–04:

| Assumed name | Purpose | Discovery query |
|---|---|---|
| `cad_facilities` (`id`, `name`, `state`) | facility name + WV filter | #2, #3 |
| `cad_trip_legs_rev.pickup_facility_id` / `dropoff_facility_id` | link trip to facility | #3, #4 |
| `cad_trip_legs_rev.cost_center_id` | division on the trip | #3, #4 |
| `cad_cancel_reasons` (`id`, `name`) + `cad_trip_legs_rev.cancel_reason_id` | turndown / denial reason | #2, #3, #4 |
| `turndown_status_ids`, `bd_denied_status_ids` (left blank) | which statuses mean Turndown and BD Denied | #7 |

Also check query #8. If turned-down trips are soft-deleted (`deleted = 1`), the `rev.deleted = 0` filter will hide them and needs to change.

If TraumaSoft records turndowns in a separate table instead of as a trip status, replace the `outcome` logic in `trip_requests` and keep the output columns the same. The four reports will keep working.
