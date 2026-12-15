/* =====================================================================
   BD DASHBOARD (WV) - 03 TURNDOWN / BD DENIED REASONS
   ---------------------------------------------------------------------
   One row per division + outcome + reason, split by level of service.
   pct_of_outcome = share of that division's Turndowns (or BD Denied)
   that carry this reason.
   Run 00_schema_discovery.sql first and fix every name marked VERIFY.
   Requires MySQL 8.0+ (CTEs and window functions).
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
    x.division,
    x.outcome,
    x.reason,
    x.wc,
    x.als,
    x.bls,
    x.total,
    ROUND(100 * x.total / SUM(x.total) OVER (PARTITION BY x.division, x.outcome), 2) AS pct_of_outcome
FROM (
    SELECT
        r.division,
        r.outcome,
        COALESCE(r.reason, 'No Reason Recorded') AS reason,
        SUM(r.level_of_service = 'WC')  AS wc,
        SUM(r.level_of_service = 'ALS') AS als,
        SUM(r.level_of_service = 'BLS') AS bls,
        COUNT(*)                        AS total
    FROM wv_requests r
    WHERE r.outcome IN ('Turndown', 'BD Denied')
      AND r.level_of_service IN ('WC', 'ALS', 'BLS')
    GROUP BY r.division, r.outcome, COALESCE(r.reason, 'No Reason Recorded')
) x
ORDER BY x.division, x.outcome, x.total DESC, x.reason;
