/* =====================================================================
   BD DASHBOARD (WV) - 02 TURNDOWNS BY DIVISION AND FACILITY
   ---------------------------------------------------------------------
   One row per division + facility. Turndowns and BD Denied calls are
   split by level of service (WC / ALS / BLS), next to completed calls so
   the lost-call rate can be read directly.
     lost_calls      = turndowns + BD denied
     total_requests  = completed + lost_calls
     lost_pct        = lost_calls / total_requests * 100
   Run 00_schema_discovery.sql first and fix every name marked VERIFY.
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

        /* WV scope: a trip is in scope if its facility is in this state ... */
        'WV' AS state_code,
        /* ... OR its division (cost center) name matches this LIKE pattern.
           Leave '' to scope by facility state only. Example: '%WV%'. */
        ''   AS division_like,

        /* Status ids (comma-separated). Confirm with 00_schema_discovery #7. */
        '2,3,4,5,6,7' AS completed_status_ids,   /* same set the OTP report uses */
        ''            AS turndown_status_ids,    /*VERIFY*/
        ''            AS bd_denied_status_ids,   /*VERIFY*/

        /* A trip whose reason text matches this is also counted as BD Denied. */
        '%BD%DENIED%' AS bd_denied_reason_like
),

/* ---------------------------------------------------------------------
   One row per trip leg (current revision) with everything the BD
   reports need. Identical in files 01-04: fix a name marked VERIFY once,
   then make the same change in the other files.
   --------------------------------------------------------------------- */
trip_requests AS (
    SELECT
        leg.id                                   AS leg_id,
        leg.run_number,
        rev.pickup_time,
        DATE(DATE_FORMAT(rev.pickup_time, '%Y-%m-01')) AS month_start,
        rev.last_status_id,

        COALESCE(TRIM(ut.name), 'Unknown Call Type') AS call_type,
        CASE
            WHEN UPPER(ut.name) LIKE '%WHEEL%'
              OR UPPER(ut.name) LIKE '%W/C%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])WC([^A-Z]|$)' THEN 'WC'
            WHEN UPPER(ut.name) LIKE '%BLS%' THEN 'BLS'
            WHEN UPPER(ut.name) LIKE '%ALS%' THEN 'ALS'
            ELSE 'Other'
        END AS level_of_service,

        /* Facility = pickup facility; falls back to drop-off facility
           (e.g. residence -> facility trips). */
        COALESCE(TRIM(pf.name), TRIM(df.name), 'Non-Facility (Residence/Other)') AS facility_name,
        CASE
            WHEN pf.id IS NOT NULL THEN 'Pickup'
            WHEN df.id IS NOT NULL THEN 'Drop-off'
            ELSE 'None'
        END AS facility_role,
        CASE WHEN pf.id IS NOT NULL THEN pf.state ELSE df.state END AS facility_state,

        /* Division = cost center on the trip; falls back to the assigned
           unit's cost center (turned-down trips usually have no unit). */
        COALESCE(TRIM(trip_cc.name), TRIM(unit_cc.name), 'No Division Assigned') AS division,

        TRIM(rsn.name) AS reason,

        CASE
            WHEN FIND_IN_SET(rev.last_status_id, p.bd_denied_status_ids) > 0
                THEN 'BD Denied'
            WHEN FIND_IN_SET(rev.last_status_id, p.completed_status_ids) = 0
             AND UPPER(rsn.name) LIKE p.bd_denied_reason_like
                THEN 'BD Denied'
            WHEN FIND_IN_SET(rev.last_status_id, p.turndown_status_ids) > 0
                THEN 'Turndown'
            WHEN FIND_IN_SET(rev.last_status_id, p.completed_status_ids) > 0
                THEN 'Completed'
            ELSE 'Other'
        END AS outcome,

        p.state_code,
        p.division_like
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    CROSS JOIN params p
    LEFT JOIN sched_unit_types ut
        ON ut.id = rev.calltype_id
    LEFT JOIN cad_facilities pf                     /*VERIFY*/
        ON pf.id = rev.pickup_facility_id           /*VERIFY*/
    LEFT JOIN cad_facilities df                     /*VERIFY*/
        ON df.id = rev.dropoff_facility_id          /*VERIFY*/
    LEFT JOIN cost_centers trip_cc
        ON trip_cc.id = rev.cost_center_id          /*VERIFY*/
    LEFT JOIN sched_units su
        ON su.id = rev.unit_id
    LEFT JOIN cost_centers unit_cc
        ON unit_cc.id = su.cost_center_id
    LEFT JOIN cad_cancel_reasons rsn                /*VERIFY*/
        ON rsn.id = rev.cancel_reason_id            /*VERIFY*/
    WHERE rev.deleted = 0                           /* see 00_schema_discovery #8 */
      AND rev.pickup_time >= p.start_dt
      AND rev.pickup_time <  p.end_dt
),

/* WV only. */
wv_requests AS (
    SELECT tr.*
    FROM trip_requests tr
    WHERE tr.facility_state = tr.state_code
       OR (tr.division_like <> '' AND tr.division LIKE tr.division_like)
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
