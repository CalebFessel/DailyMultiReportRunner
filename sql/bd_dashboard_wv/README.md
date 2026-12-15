# Business Development Dashboard: WV

MySQL queries for the BD dashboard, run against the Lynx TraumaSoft database. Each report file is one self-contained `SELECT` statement with no `SET` variables and no temp tables, so you can paste it straight into a dashboard or BI tool.

| File | Report | Grain |
|---|---|---|
| `00_schema_discovery.sql` | Round 1 read-only schema checks (done) | n/a |
| `00b_schema_discovery_round2.sql` | Round 2 read-only checks: how turndowns, BD Denied and divisions are recorded | n/a |
| `01_call_turndown_detail.sql` | Call turndown detail (Turndown + BD Denied) | one row per trip leg |
| `02_turndowns_by_division_facility.sql` | Turndowns by division and facility, split WC / ALS / BLS | division × facility |
| `03_turndown_reasons.sql` | Turndown and BD Denied reasons, split WC / ALS / BLS | division × outcome × reason |
| `04_monthly_volume_by_facility.sql` | Monthly volume by facility, with capture rate | month × facility |

The queries need **MySQL 8.0+** because they use CTEs, and `03` also uses a window function. Query #1 in `00_schema_discovery.sql` shows the server version.

## Definitions

| Term | Rule |
|---|---|
| **Level of service** | Call type (`sched_unit_types.name`): Wheelchair Unit and Vended Call - WC are **WC**; Basic Life Support and Vended Call - BLS are **BLS**; Advanced Life Support is **ALS**. Everything else (CCT, C3IFT, Ambulatory Care, …) is **Other**. Reports 01–03 show only WC, ALS and BLS. Report 04 also has an `Other` column. |
| **Facility** | The ordering (requesting) facility on the leg. If there isn't one, the pickup facility is used, then the drop-off facility. `facility_role` says which one was used. |
| **Division** | Cost center of the assigned unit. If there is no unit, the cost center of the leg's schedule is used. |
| **WV only** | Pickup state (`pu_state`) is `WV`. You can also list WV cost center ids in `wv_cost_center_ids` so that WV-division calls picking up across the state line are included. |
| **Completed** | `last_status_id` in `2,3,4,5,6,7`. This is the same set the existing OTP report uses. |
| **Turndown** | `lost_call_status` in `turndown_lost_call_statuses`, or `last_status_id` in `turndown_status_ids`. |
| **BD Denied** | `lost_call_status` in `bd_denied_lost_call_statuses`, `last_status_id` in `bd_denied_status_ids`, or a reason matching `%BD%DENIED%` on a call that wasn't completed. |
| **Reason** | The `cad_trip_cancel_reason` text for `canceled_reason_id`. If there isn't one, the free-text `canceled_reason` is used. |
| **Lost calls / lost %** | Turndown + BD Denied, as a share of all requests (completed + lost). |
| **Capture %** | Completed as a share of all requests. |
| **Date window** | Based on pickup time. It runs from the first day of the month 12 months ago through today, so the current month is partial; report 04 flags it with `is_partial_month`. |

## Parameters

All the settings are in the `params` CTE at the top of each report file. The `params`, `cancel_reasons` and `trip_requests` blocks are identical across files 01–04, so when you change one, make the same change in the others.

## Still to confirm (marked `/*VERIFY*/`)

The round-1 results confirmed the facility, state, reason and call-type columns. The items below are still open. `00b_schema_discovery_round2.sql` answers them:

| Setting | Why | Round 2 query |
|---|---|---|
| `turndown_lost_call_statuses` / `turndown_status_ids` | Blank until we know how a turndown is recorded | #1, #2, #3, #4 |
| `bd_denied_lost_call_statuses` / `bd_denied_status_ids` | Blank until we know how a BD Denied call is recorded | #1, #2, #3, #4 |
| `include_deleted` | Only statuses NULL / -2 / -3 / -4 have soft-deleted legs; if turndowns are among them, this may need to be 1 | #3 |
| `rev.schedule_id` → `sched_schedules` | Division fallback for calls with no unit; `profit_center` may be a better source | #6, #7 |
| `wv_cost_center_ids` | Which cost centers are WV | #8 |
