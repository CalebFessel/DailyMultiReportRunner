# Business Development Dashboard: WV

## How to run

Open `BD_DASHBOARD_WV_RUN_ALL.sql` (West Virginia) or `BD_DASHBOARD_OH_RUN_ALL.sql` (Ohio) in MySQL Workbench or any MySQL 8.0+ client and run the whole script. Each one holds this README as a comment, followed by reports 01–04, and returns four result grids in that order. Both are built from the files below by `build_run_all.py`: after changing this README or any 01–04 file, run `python3 build_run_all.py` so the run-all files pick up the change. Don't edit the run-all files by hand.

The Ohio copy uses the same rules with pickup state `OH` and only Ohio divisions: 12 Cincinnati, 11 Massillon, 13 Columbus, 14 Sandusky, 19 Dayton, 15 Toledo, 24 Parma Heights, 21 Shelby, 30 Boardman, 40 Newark. These are the divisions whose units ran Ohio pickups in the last 12 months (round 10, `00j`). Parkersburg (92 completed Ohio legs, a WV division), Salem (3, state not confirmed) and a few strays with 6 or fewer are left out, so their Ohio calls fall back to an Ohio division. To change the list, edit `STATES` in `build_run_all.py` and rebuild.

## Files

MySQL queries for the BD dashboard, run against the Lynx TraumaSoft database. Each report file is one self-contained `SELECT` statement with no `SET` variables and no temp tables, so you can paste it straight into a dashboard or BI tool.

| File | Report | Grain |
|---|---|---|
| `00_schema_discovery.sql` | Round 1 read-only schema checks (done) | n/a |
| `00b_schema_discovery_round2.sql` | Round 2 read-only checks: how turndowns, BD Denied and divisions are recorded | n/a |
| `00c_schema_discovery_round3_portal.sql` | Round 3 read-only checks: where request-portal (BD) requests and denials are stored | n/a |
| `00d_schema_discovery_round4_bd.sql` | Round 4 read-only checks: confirm `bd_trip_legs` marks portal (BD) calls | n/a |
| `00e_schema_discovery_round5_bd_denied.sql` | Round 5 read-only checks: cancel reasons on cancelled BD calls, to define BD Denied | n/a |
| `00f_schema_discovery_round6_requests.sql` | Round 6 read-only checks: which column groups legs into one request, and whether the on-scene time is reliable on cancelled legs | n/a |
| `00g_schema_discovery_round7_calls_workflow.sql` | Round 7 read-only checks: how legs group into trips, calls and recurrences, and which workflow status shows a crew reached the scene | n/a |
| `00h_schema_discovery_round8_repeats_divisions.sql` | Round 8 read-only checks: recurrence parent trips, the same patient turned down and requested again, lost-call statuses on non-turndown cancellations, and which divisions run WV work | n/a |
| `00i_schema_discovery_round9_placeholder_patient.sql` | Round 9 read-only check: finds placeholder patient ids to list in `placeholder_patient_ids` | n/a |
| `00j_schema_discovery_round10_ohio_divisions.sql` | Round 10 read-only check: which divisions run Ohio work, for the Ohio copy's `division_ids` | n/a |
| `BD_DASHBOARD_WV_RUN_ALL.sql` | The whole WV dashboard in one file: this README plus reports 01–04. Generated, don't edit | four result grids |
| `BD_DASHBOARD_OH_RUN_ALL.sql` | The same for Ohio (pickup state `OH`). Generated, don't edit | four result grids |
| `build_run_all.py` | Rebuilds the two run-all files from this README and reports 01–04 | n/a |
| `01_call_turndown_detail.sql` | Call turndown detail (Turndown + BD Denied) | one row per call |
| `02_turndowns_by_division_facility.sql` | Turndowns by division and facility, split WC / ALS / BLS | division × facility |
| `03_turndown_reasons.sql` | Turndown and BD Denied reasons, split WC / ALS / BLS | division × outcome × reason |
| `04_monthly_volume_by_facility.sql` | Monthly volume by facility, with capture rate | month × facility |

The queries need **MySQL 8.0+** because they use CTEs, and `03` also uses a window function. Query #1 in `00_schema_discovery.sql` shows the server version.

## Definitions

| Term | Rule |
|---|---|
| **Level of service** | Call type (`sched_unit_types.name`): Wheelchair Unit and Vended Call - WC are **WC**; Basic Life Support and Vended Call - BLS are **BLS**; Advanced Life Support is **ALS**. Everything else (CCT, C3IFT, Ambulatory Care, …) is **Other**. Reports 01–03 show only WC, ALS and BLS. Report 04 also has an `Other` column. |
| **Facility** | The ordering (requesting) facility on the leg. If there isn't one, the pickup facility is used, then the drop-off facility. `facility_role` says which one was used. |
| **Division** | Cost center of the assigned unit. The schedule's cost center is not used: on WV pickups it is set only on cancelled legs and points at out-of-state divisions (Cincinnati, Sandusky, Indianapolis; round 8, query 5). Most lost calls have no unit, so the next fallback is the facility's usual division: the cost center that ran most of that facility's completed calls in the window. After that comes the pickup ZIP's usual division. Only the WV divisions in `division_ids` count at every step: a Columbus or Cincinnati unit, or a facility or ZIP whose usual division is Massillon, falls through to the next WV choice (6 calls in the first full run). `division_source` in the detail report says which one was used. |
| **WV only** | Pickup state (`pu_state`) is `WV`. You can also list WV cost center ids in `scope_division_ids` so that WV-division calls picking up across the state line are included. |
| **Call (request)** | What the reports count. A call (`cad_trips.call_id`) is one request for one pickup date, so both legs of a round trip are one call. Each leg links to its call through `cad_trip_legs.trip_id` → `cad_trips`. A recurring (standing order) transport is one call per date. Its series is the recurrence plus its parent trip (`cad_trip_recurrences.parent_trip_id`), which is the first date but carries no `recurrence_id` (round 8: 813 of 816 recurrences). A renewed series, whose parent trip belongs to an older recurrence (179 of 816), joins that older series. Report 01's `recurrence_id` is the series: the oldest recurrence in the chain. Report 01 shows the call's details from one representative leg: its first completed leg, else its first lost leg, else its first leg. |
| **Completed** | A call with at least one leg whose `trip_status` is 4 Complete, 5 Validated, 6 Billed, 7 Closed or 8 No Bill (`cad_trip_status`). |
| **Crew reached the patient** | A leg was completed, was cancelled with reason 40 "Canceled on scene" (`on_scene_cancel_reason_ids`), or has an on-scene time. The on-scene time is missing on most cancelled legs, even on-scene cancellations (round 6), and the workflow status history doesn't record the at-scene step (round 7), so the cancel reason is the main signal. |
| **BD call** | A trip that a facility requested through the request portal: the leg has a row in `bd_trip_legs`. All 29,275 rows match a trip leg, and BD calls are 6.5–11.7% of legs each month. The trip table's own portal flags (`request_type`, `tripviewer_schedule`) are never set. Shown as `request_channel` = `BD (Portal)`. |
| **Lost call** | A call that a crew never reached (business rule, 2026-12-16). It is lost when no leg reached the patient and at least one leg is lost: it has a lost-call status (1-4) and its cancel reason is not one that only corrects the record (`not_lost_cancel_reason_ids`: 126 Duplicate run accidentally created, 58 Duplicate transport already in the system, 118 Scheduled date or time is incorrect, 119 Time/date of the appointment changed; 42 legs in 12 months, round 8 query 4), **or** it was cancelled (trip_status -1) with a cancel reason id in `lost_cancel_reason_ids`: reasons that mean we could not or would not do the transport (no capacity / referred out, requester declined our ETA, equipment, unsafe or impractical, insurance). Confirmed with the business on 2026-12-16, including the ETA-declined and insurance reasons. Reason 41 "Turndown/lost call" is already flagged with a lost-call status on 94% of calls, and those calls count once. Report 01's `lost_basis` column shows which rule counted each call. **Recurring transports:** if a crew reached the patient on any leg of the series, at any date, none of its cancellations are lost, even if later dates were cancelled with a lost reason. A series (recurrence plus its parent trip, renewals included) that never ran counts as one lost call, on its first call. **Re-requests:** a lost call is not lost if we completed another call for the same patient (`cad_trips.patient_id`) on the same pickup date, created at or after the lost call (business rule, 2026-12-16). Placeholder patient records listed in `placeholder_patient_ids` never link two calls: 29724, 118332, 69199 and 78539, which have calls from 24 to 797 different facilities and up to 57 calls a day (round 9). **Exact repeats:** when two or more lost calls have the same facility, pickup time and level of service, only the one with the lowest call_id counts; the others are Other and drop out of every total (business rule, 2026-12-16; 6 pairs in the first full run, such as 363569/363570). Calls with no facility are not merged. |
| **Turndown** | A lost call that is not a BD Denied call. |
| **BD Denied** | A lost call that came in through the request portal (BD call). Only 96 BD calls in 12 months had a lost-call status, against 3,562 plain cancellations, so most denials are recorded as cancellations with a reason. |
| **Reason** | For a call with a lost-call status, its lost-call reason (`cad_lost_call_status`): Facility unable to accept ETA, Crew Unavailable, Insurance Issue, or Bariatric Patient. For a call counted by its cancel reason, the cancel reason. So ETA declines appear under two names: "Facility unable to accept ETA" and "Requester / Patient unable to accept the eta". The detail report also shows the cancel reason (`cad_trip_cancel_reason`, falling back to the free-text `canceled_reason`). |
| **Lost calls / lost %** | Turndown + BD Denied, as a share of all requests (completed + lost). |
| **Capture %** | Completed as a share of all requests. |
| **Date window** | Based on pickup time. It runs from the first day of the month 12 months ago through today, so the current month is partial; report 04 flags it with `is_partial_month`. |

## Parameters

All the settings are in the `params` CTE at the top of each report file. The run-all files get `state_code` and `division_ids` from `STATES` in `build_run_all.py`; every other setting comes from the report files. The `params`, `cancel_reasons` and `trip_requests` blocks are identical across files 01–04, so when you change one, make the same change in the others.

## Still to confirm (marked `/*VERIFY*/`)

| Item | Why | Query |
|---|---|---|
| Division fallback | Facility / ZIP "usual division" is an estimate for calls with no unit; check that it looks right in report 01 (`division_source`) | n/a |
| `scope_division_ids` (optional) | Only needed to include WV-division calls that pick up outside WV. The WV divisions are 23 Morgantown, 29 Charles Town, 32 Charleston, 28 Clarksburg, 35 Parkersburg, 27 Berkeley Springs, 31 McDowell, 37 Beckley, 39 Wyoming (round 8, query 5) | Round 8: 5 |
