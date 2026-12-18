/* =====================================================================
   MILEAGE BY STATE AND BASE LOCATION - LAST 4 YEARS
   ---------------------------------------------------------------------
   One row per calendar year x state x base location, for completed trip
   legs picked up in the last 4 years (rolling, through today).

   Mileage for each leg:
     1. the CAD Estimated Mileage, when it is above zero
     2. otherwise the mileage from the ePCR for the same run number
     3. otherwise the leg has no mileage and adds 0 (counted in
        legs_no_mileage so the gap is visible)

   State         = pickup state of the leg (cad_trip_legs_rev.pu_state).
   Base location = cost center of the unit that ran the leg.

   Two names in this file have not been confirmed against the database.
   Both are marked VERIFY. Run 00_schema_discovery.sql first and fix
   them here if the results differ.

   Read-only. Requires MySQL 8.0+ (CTEs). No bind parameters, so it can
   be pasted into MySQL Workbench or run by mileage_report.py as is.
   ===================================================================== */

WITH
/* ---------------------------------------------------------------------
   PARAMETERS - edit here only.
   --------------------------------------------------------------------- */
params AS (
    SELECT
        /* Window, by pickup time: 4 years ago today -> end of today.
           For whole calendar years instead, use
           CAST(DATE_FORMAT(CURDATE() - INTERVAL 4 YEAR, '%Y-01-01') AS DATETIME). */
        CAST(CURDATE() - INTERVAL 4 YEAR AS DATETIME) AS start_dt,
        CAST(CURDATE() + INTERVAL 1 DAY AS DATETIME)  AS end_dt,

        /* Completed = cad_trip_legs_rev.trip_status in these cad_trip_status
           ids: 4 Complete, 5 Validated, 6 Billed, 7 Closed, 8 No Bill.
           Same list as the BD dashboard reports. */
        '4,5,6,7,8' AS completed_trip_statuses,

        /* A mileage above this on one leg is treated as a typing error and
           ignored, so the next source is used. */
        1000 AS max_leg_miles
),

/* ---------------------------------------------------------------------
   ePCR mileage, one row per run number. Only used for legs that have no
   Estimated Mileage.
   VERIFY: replace 0 with the epcr_v2_values.field_id of the ePCR mileage
   field (discovery queries 5 and 6). Several ids can be listed: IN (12, 34).
   While it is 0 this block returns nothing and the report uses the
   Estimated Mileage only.
   --------------------------------------------------------------------- */
epcr_miles AS (
    SELECT
        r.run_num,
        MAX(CAST(v.field_value AS DECIMAL(12,2))) AS epcr_miles
    FROM epcr_v2_runs r
    JOIN epcr_v2_values v
        ON v.run_id = r.id
    WHERE r.deleted = 0
      AND v.field_id IN (0)                                   /*VERIFY*/
      AND v.field_value REGEXP '^[0-9]+([.][0-9]+)$|^[0-9]+$'
    GROUP BY r.run_num
),

/* One row per completed trip leg (current revision) in the window. */
legs AS (
    SELECT
        YEAR(rev.pickup_time)                                          AS report_year,
        COALESCE(NULLIF(UPPER(TRIM(rev.pu_state)), ''), 'Unknown')     AS state,
        COALESCE(NULLIF(TRIM(cc.name), ''), 'No Unit Assigned')        AS base_location,
        /* VERIFY: rev.mileage is assumed to be the CAD Estimated Mileage
           (discovery queries 1 and 2). This is the only place it is named. */
        CASE WHEN rev.mileage > 0 AND rev.mileage <= p.max_leg_miles
             THEN rev.mileage END                                      AS est_miles,
        CASE WHEN em.epcr_miles > 0 AND em.epcr_miles <= p.max_leg_miles
             THEN em.epcr_miles END                                    AS epcr_miles
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    CROSS JOIN params p
    LEFT JOIN sched_units su
        ON su.id = rev.unit_id
    LEFT JOIN cost_centers cc
        ON cc.id = su.cost_center_id
    LEFT JOIN epcr_miles em
        ON em.run_num = leg.run_number
    WHERE rev.deleted = 0
      AND rev.pickup_time >= p.start_dt
      AND rev.pickup_time <  p.end_dt
      AND FIND_IN_SET(rev.trip_status, p.completed_trip_statuses) > 0
)

SELECT
    l.report_year,
    l.state,
    l.base_location,
    COUNT(*)                                                          AS completed_legs,
    ROUND(SUM(COALESCE(l.est_miles, l.epcr_miles, 0)), 1)             AS total_miles,
    ROUND(SUM(COALESCE(l.est_miles, 0)), 1)                           AS miles_from_estimate,
    ROUND(SUM(CASE WHEN l.est_miles IS NULL
                   THEN COALESCE(l.epcr_miles, 0) ELSE 0 END), 1)     AS miles_from_epcr,
    SUM(l.est_miles IS NOT NULL)                                      AS legs_from_estimate,
    SUM(l.est_miles IS NULL AND l.epcr_miles IS NOT NULL)             AS legs_from_epcr,
    SUM(l.est_miles IS NULL AND l.epcr_miles IS NULL)                 AS legs_no_mileage
FROM legs l
GROUP BY l.report_year, l.state, l.base_location
ORDER BY l.report_year, l.state, l.base_location;
