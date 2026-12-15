/* =====================================================================
   BD DASHBOARD (WV) - 02 TURNDOWNS BY DIVISION AND FACILITY
   ---------------------------------------------------------------------
   One row per division + facility. Turndowns and BD Denied calls are
   split by level of service (WC / ALS / BLS), next to completed calls so
   the lost-call rate can be read directly.
     lost_calls      = turndowns + BD denied
     total_requests  = completed + lost_calls
     lost_pct        = lost_calls / total_requests * 100
   Run the 00 discovery scripts first and fix every name marked VERIFY.
   Requires MySQL 8.0+ (CTEs).
   ===================================================================== */

WITH
/* ---------------------------------------------------------------------
   PARAMETERS - edit here only.
   --------------------------------------------------------------------- */
params AS (
    SELECT
        /* Window: first day of the month 12 months ago -> end of today. */
        CAST(DATE_FORMAT(CURDATE() - INTERVAL 12 MONTH, '%Y-%m-01') AS DATETIME) AS start_dt,
        CAST(CURDATE() + INTERVAL 1 DAY AS DATETIME)                             AS end_dt,

        /* WV scope: pickup address is in this state ... */
        'WV' AS state_code,
        /* ... OR the call's division is one of these cost_centers.id values
           (comma-separated). Leave '' to scope by pickup state only. */
        ''   AS wv_cost_center_ids,                 /*VERIFY*/

        /* Completed = cad_trip_legs_rev.trip_status in these cad_trip_status
           ids: 4 Complete, 5 Validated, 6 Billed, 7 Closed, 8 No Bill. */
        '4,5,6,7,8'   AS completed_trip_statuses,

        /* Lost call = cad_trip_legs_rev.lost_call_status in these
           cad_lost_call_status ids. Each id is the turndown reason:
           1 Facility unable to accept ETA, 2 Crew Unavailable,
           3 Insurance Issue, 4 Bariatric Patient. Every lost call has
           trip_status -1 Cancelled. */
        '1,2,3,4'     AS lost_call_statuses,

        /* BD call = requested by a facility through the request portal:
           cad_trip_legs_rev.request_type in this list, or
           tripviewer_schedule = 1. A lost BD call is "BD Denied"; any
           other lost call is "Turndown". */
        'tripviewer'  AS bd_request_types,              /*VERIFY*/

        /* 1 = keep soft-deleted legs. Only 14 lost calls in 12 months are
           soft-deleted (round 2, query 3), so the default leaves them out. */
        0             AS include_deleted
),

/* Cancel-reason lookup, one row per id (guards against duplicate ids). */
cancel_reasons AS (
    SELECT cr.cancel_reason_id, MIN(TRIM(cr.reason)) AS reason
    FROM cad_trip_cancel_reason cr
    GROUP BY cr.cancel_reason_id
),

/* ---------------------------------------------------------------------
   One row per trip leg (current revision) with everything the BD
   reports need. Identical in files 01-04: when you change it, make the
   same change in the other files.
   --------------------------------------------------------------------- */
trip_requests AS (
    SELECT
        leg.id                                   AS leg_id,
        leg.run_number,
        rev.pickup_time,
        DATE(DATE_FORMAT(rev.pickup_time, '%Y-%m-01')) AS month_start,
        rev.last_status_id,
        rev.trip_status,
        rev.lost_call_status,
        rev.deleted,

        COALESCE(TRIM(ut.name), 'Unknown Call Type') AS call_type,
        CASE
            WHEN UPPER(ut.name) LIKE '%WHEEL%'
              OR UPPER(ut.name) LIKE '%W/C%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])WC([^A-Z]|$)'  THEN 'WC'
            WHEN UPPER(ut.name) LIKE '%BASIC LIFE%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])BLS([^A-Z]|$)' THEN 'BLS'
            WHEN UPPER(ut.name) LIKE '%ADVANCED LIFE%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])ALS([^A-Z]|$)' THEN 'ALS'
            ELSE 'Other'
        END AS level_of_service,

        /* Facility = the ordering (requesting) facility; falls back to the
           pickup facility, then the drop-off facility. */
        CASE
            WHEN rev.ordering_facility_id > 0 AND TRIM(rev.ordering_facility_name) <> ''
                THEN TRIM(rev.ordering_facility_name)
            WHEN rev.pu_facility_id > 0 AND TRIM(rev.pu_facility_name) <> ''
                THEN TRIM(rev.pu_facility_name)
            WHEN rev.do_facility_id > 0 AND TRIM(rev.do_facility_name) <> ''
                THEN TRIM(rev.do_facility_name)
            ELSE 'Non-Facility (Residence/Other)'
        END AS facility_name,
        CASE
            WHEN rev.ordering_facility_id > 0 AND TRIM(rev.ordering_facility_name) <> '' THEN 'Ordering'
            WHEN rev.pu_facility_id > 0 AND TRIM(rev.pu_facility_name) <> ''             THEN 'Pickup'
            WHEN rev.do_facility_id > 0 AND TRIM(rev.do_facility_name) <> ''             THEN 'Drop-off'
            ELSE 'None'
        END AS facility_role,
        UPPER(TRIM(rev.pu_state)) AS pickup_state,

        /* Division = cost center of the assigned unit; falls back to the
           cost center of the leg's schedule. Only ~10% of lost calls have a
           unit and ~5% a schedule (round 2, query 3), so this needs a better
           source - see round 2, queries 6-7.                     VERIFY */
        COALESCE(unit_cc.id, sched_cc.id)                                      AS division_id,
        COALESCE(TRIM(unit_cc.name), TRIM(sched_cc.name), 'No Division Assigned') AS division,

        /* Request channel: BD (portal) vs. everything else. */
        CASE
            WHEN FIND_IN_SET(rev.request_type, p.bd_request_types) > 0
              OR rev.tripviewer_schedule = 1               THEN 'BD (Portal)'
            WHEN rev.request_type IS NOT NULL
             AND rev.request_type <> ''                    THEN CONCAT('Other (', rev.request_type, ')')
            ELSE 'Dispatch-entered'
        END AS request_channel,
        rev.broker_status,

        /* Reason: for a lost call, its lost-call reason; otherwise the
           cancel reason. cancel_reason is kept separately for detail. */
        CASE
            WHEN FIND_IN_SET(rev.lost_call_status, p.lost_call_statuses) > 0
                THEN COALESCE(
                    NULLIF(TRIM(REPLACE(lcs.status, 'Lost Call - ', '')), ''),
                    CONCAT('Lost call status ', rev.lost_call_status))
            ELSE COALESCE(NULLIF(rsn.reason, ''), NULLIF(TRIM(rev.canceled_reason), ''))
        END AS reason,
        COALESCE(NULLIF(rsn.reason, ''), NULLIF(TRIM(rev.canceled_reason), '')) AS cancel_reason,

        CASE
            WHEN FIND_IN_SET(rev.trip_status, p.completed_trip_statuses) > 0
                THEN 'Completed'
            WHEN FIND_IN_SET(rev.lost_call_status, p.lost_call_statuses) > 0
             AND (FIND_IN_SET(rev.request_type, p.bd_request_types) > 0
                  OR rev.tripviewer_schedule = 1)
                THEN 'BD Denied'
            WHEN FIND_IN_SET(rev.lost_call_status, p.lost_call_statuses) > 0
                THEN 'Turndown'
            ELSE 'Other'
        END AS outcome,

        p.state_code,
        p.wv_cost_center_ids
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    CROSS JOIN params p
    LEFT JOIN sched_unit_types ut
        ON ut.id = rev.calltype_id
    LEFT JOIN sched_units su
        ON su.id = rev.unit_id
    LEFT JOIN cost_centers unit_cc
        ON unit_cc.id = su.cost_center_id
    LEFT JOIN sched_schedules ss
        ON ss.id = rev.schedule_id                  /*VERIFY*/
    LEFT JOIN cost_centers sched_cc
        ON sched_cc.id = ss.cost_center_id
    LEFT JOIN cancel_reasons rsn
        ON rsn.cancel_reason_id = rev.canceled_reason_id
    LEFT JOIN cad_lost_call_status lcs
        ON lcs.id = rev.lost_call_status
    WHERE (rev.deleted = 0 OR p.include_deleted = 1)
      AND rev.pickup_time >= p.start_dt
      AND rev.pickup_time <  p.end_dt
),

/* WV only. */
wv_requests AS (
    SELECT tr.*
    FROM trip_requests tr
    WHERE tr.pickup_state = tr.state_code
       OR FIND_IN_SET(tr.division_id, tr.wv_cost_center_ids) > 0
)
SELECT
    r.division,
    r.facility_name,

    SUM(r.outcome = 'Turndown' AND r.level_of_service = 'WC')  AS turndown_wc,
    SUM(r.outcome = 'Turndown' AND r.level_of_service = 'ALS') AS turndown_als,
    SUM(r.outcome = 'Turndown' AND r.level_of_service = 'BLS') AS turndown_bls,
    SUM(r.outcome = 'Turndown')                                AS turndown_total,

    SUM(r.outcome = 'BD Denied' AND r.level_of_service = 'WC')  AS bd_denied_wc,
    SUM(r.outcome = 'BD Denied' AND r.level_of_service = 'ALS') AS bd_denied_als,
    SUM(r.outcome = 'BD Denied' AND r.level_of_service = 'BLS') AS bd_denied_bls,
    SUM(r.outcome = 'BD Denied')                                AS bd_denied_total,

    SUM(r.outcome IN ('Turndown', 'BD Denied'))                 AS lost_calls,
    SUM(r.outcome = 'Completed')                                AS completed_calls,
    SUM(r.outcome IN ('Turndown', 'BD Denied', 'Completed'))    AS total_requests,
    ROUND(
        100 * SUM(r.outcome IN ('Turndown', 'BD Denied'))
            / NULLIF(SUM(r.outcome IN ('Turndown', 'BD Denied', 'Completed')), 0),
        2
    ) AS lost_pct
FROM wv_requests r
WHERE r.level_of_service IN ('WC', 'ALS', 'BLS')
GROUP BY r.division, r.facility_name
HAVING lost_calls > 0
ORDER BY r.division, lost_calls DESC, r.facility_name;
