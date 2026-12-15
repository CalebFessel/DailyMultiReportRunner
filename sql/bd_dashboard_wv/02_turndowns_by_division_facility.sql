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

        /* Completed = these last_status_id values (same set the OTP report uses). */
        '2,3,4,5,6,7' AS completed_status_ids,

        /* Turndown / BD Denied: match on cad_trip_legs_rev.lost_call_status
           text values and/or last_status_id values (comma-separated, no
           spaces). Fill in from 00b_schema_discovery_round2 #1-#3. */
        ''            AS turndown_lost_call_statuses, /*VERIFY*/
        ''            AS turndown_status_ids,         /*VERIFY*/
        ''            AS bd_denied_lost_call_statuses,/*VERIFY*/
        ''            AS bd_denied_status_ids,        /*VERIFY*/

        /* A non-completed call whose reason text matches this is also BD Denied. */
        '%BD%DENIED%' AS bd_denied_reason_like,

        /* 1 = keep soft-deleted legs. Only statuses NULL/-2/-3/-4 have
           deleted = 1 (discovery #8); set to 1 if turndowns live there. */
        0             AS include_deleted              /*VERIFY*/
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
           cost center of the leg's schedule. Turned-down calls often have
           neither, see 00b_schema_discovery_round2 #6. */
        COALESCE(unit_cc.id, sched_cc.id)                                      AS division_id,
        COALESCE(TRIM(unit_cc.name), TRIM(sched_cc.name), 'No Division Assigned') AS division,

        COALESCE(NULLIF(rsn.reason, ''), NULLIF(TRIM(rev.canceled_reason), '')) AS reason,

        CASE
            WHEN FIND_IN_SET(rev.last_status_id, p.completed_status_ids) > 0
                THEN 'Completed'
            WHEN FIND_IN_SET(rev.lost_call_status, p.bd_denied_lost_call_statuses) > 0
              OR FIND_IN_SET(rev.last_status_id,   p.bd_denied_status_ids) > 0
              OR UPPER(COALESCE(rsn.reason, rev.canceled_reason)) LIKE p.bd_denied_reason_like
                THEN 'BD Denied'
            WHEN FIND_IN_SET(rev.lost_call_status, p.turndown_lost_call_statuses) > 0
              OR FIND_IN_SET(rev.last_status_id,   p.turndown_status_ids) > 0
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
