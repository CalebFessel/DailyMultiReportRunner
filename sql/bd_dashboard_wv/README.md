# Business Development Dashboard: WV

MySQL queries for the BD dashboard, run against the Lynx TraumaSoft database. Each report file is one self-contained `SELECT` statement with no `SET` variables and no temp tables, so you can paste it straight into a dashboard or BI tool.

| File | Report | Grain |
|---|---|---|
| `00_schema_discovery.sql` | Round 1 read-only schema checks (done) | n/a |
| `00b_schema_discovery_round2.sql` | Round 2 read-only checks: how turndowns, BD Denied and divisions are recorded | n/a |
| `00c_schema_discovery_round3_portal.sql` | Round 3 read-only checks: where request-portal (BD) requests and denials are stored | n/a |
| `00d_schema_discovery_round4_bd.sql` | Round 4 read-only checks: confirm `bd_trip_legs` marks portal (BD) calls | n/a |
| `00e_schema_discovery_round5_bd_denied.sql` | Round 5 read-only checks: cancel reasons on cancelled BD calls, to define BD Denied | n/a |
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
| **Division** | Cost center of the assigned unit, else of the leg's schedule. Most lost calls have neither (~90%), so the next fallback is the facility's usual division: the cost center that ran most of that facility's completed calls in the window. After that comes the pickup ZIP's usual division. `division_source` in the detail report says which one was used. |
| **WV only** | Pickup state (`pu_state`) is `WV`. You can also list WV cost center ids in `wv_cost_center_ids` so that WV-division calls picking up across the state line are included. |
| **Completed** | `trip_status` is 4 Complete, 5 Validated, 6 Billed, 7 Closed or 8 No Bill (`cad_trip_status`). |
| **Lost call** | `lost_call_status` 1–4. Every lost call has trip status -1 Cancelled. Ordinary cancellations (no lost-call status) are not counted. |
| **BD call** | A trip that a facility requested through the request portal: the leg has a row in `bd_trip_legs`. All 29,275 rows match a trip leg, and BD calls are 6.5–11.7% of legs each month. The trip table's own portal flags (`request_type`, `tripviewer_schedule`) are never set. Shown as `request_channel` = `BD (Portal)`. |
| **Turndown** | A lost call that is not a BD Denied call. |
| **BD Denied** | A BD call that is a lost call, **or** a cancelled BD call whose cancel reason id is in `bd_denied_cancel_reason_ids`. Only 96 BD calls in 12 months were lost calls, against 3,562 plain cancellations, so most denials are probably recorded as cancellations. |
| **Reason** | For a lost call, its lost-call reason (`cad_lost_call_status`): Facility unable to accept ETA, Crew Unavailable, Insurance Issue, or Bariatric Patient. The detail report also shows the cancel reason (`cad_trip_cancel_reason`, falling back to the free-text `canceled_reason`). |
| **Lost calls / lost %** | Turndown + BD Denied, as a share of all requests (completed + lost). |
| **Capture %** | Completed as a share of all requests. |
| **Date window** | Based on pickup time. It runs from the first day of the month 12 months ago through today, so the current month is partial; report 04 flags it with `is_partial_month`. |

## Parameters

All the settings are in the `params` CTE at the top of each report file. The `params`, `cancel_reasons` and `trip_requests` blocks are identical across files 01–04, so when you change one, make the same change in the others.

## Still to confirm (marked `/*VERIFY*/`)

| Item | Why | Query |
|---|---|---|
| `bd_denied_cancel_reason_ids` | Which cancel reasons mean the request was denied (not cancelled by the facility). Until it's set, BD Denied counts only the 96 BD lost calls | Round 5: 1 |
| Division fallback | Facility / ZIP "usual division" is an estimate for calls with no unit; check that it looks right in report 01 (`division_source`) | n/a |
| `wv_cost_center_ids` (optional) | Only needed to include WV-division calls that pick up outside WV | Round 2: 8 |
