/* =====================================================================
   MILEAGE BY STATE AND BASE - 00 SCHEMA DISCOVERY     (read-only, run first)
   ---------------------------------------------------------------------
   01_mileage_by_state_base.sql assumes two names nobody has confirmed:
     - cad_trip_legs_rev.mileage holds the CAD Estimated Mileage
     - which epcr_v2_values.field_id holds the ePCR mileage
   Run each query below against the TraumaSoft reporting database and
   send back the results. Nothing here writes to the database.
   ===================================================================== */


/* 1. Mileage / odometer / distance columns on the CAD trip tables.
      Look for the one that is the Estimated Mileage. */
SELECT c.table_name, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name IN ('cad_trip_legs_rev', 'cad_trip_legs', 'cad_trips', 'cad_unit_schedules')
  AND c.column_name REGEXP 'mile|odom|dist|est_'
ORDER BY c.table_name, c.ordinal_position;


/* 2. The same search over every table, in case the estimate is stored
      somewhere else (billing, routing). */
SELECT c.table_name, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.column_name REGEXP 'mile|odom|distance'
ORDER BY c.table_name, c.column_name;


/* 3. ePCR tables and their sizes. */
SELECT t.table_name, t.table_rows
FROM information_schema.tables t
WHERE t.table_schema = DATABASE()
  AND t.table_name LIKE 'epcr%'
ORDER BY t.table_name;


/* 4. ePCR tables that could hold the field definitions: any epcr table
      with a field id or a name / label column. */
SELECT c.table_name, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name LIKE 'epcr%'
  AND c.column_name REGEXP 'field|label|name|title|caption'
ORDER BY c.table_name, c.ordinal_position;


/* 5. Every column of the three ePCR tables the daily report already reads. */
SELECT c.table_name, c.ordinal_position, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name IN ('epcr_v2_values', 'epcr_v2_runs', 'epcr_v2_custom_configs')
ORDER BY c.table_name, c.ordinal_position;


/* 6. How well the Estimated Mileage is filled in, by year, on completed
      legs. Run this after query 1: if the column is not called mileage,
      change rev.mileage in the three places below first. */
SELECT
    YEAR(rev.pickup_time)             AS report_year,
    COUNT(*)                          AS completed_legs,
    SUM(rev.mileage > 0)              AS legs_with_estimate,
    SUM(COALESCE(rev.mileage, 0) = 0) AS legs_without_estimate,
    ROUND(SUM(rev.mileage), 1)        AS estimated_miles,
    MAX(rev.mileage)                  AS largest_single_leg
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.deleted = 0
  AND rev.trip_status IN (4, 5, 6, 7, 8)
  AND rev.pickup_time >= CURDATE() - INTERVAL 4 YEAR
GROUP BY YEAR(rev.pickup_time)
ORDER BY report_year;


/* 7. Base locations (cost centers) with the states their units picked up
      in over the last 12 months. Shows which state each base belongs to
      and whether any base works across a state line. */
SELECT
    cc.id                                  AS cost_center_id,
    TRIM(cc.name)                          AS base_location,
    UPPER(TRIM(rev.pu_state))              AS pickup_state,
    COUNT(*)                               AS completed_legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN sched_units su
    ON su.id = rev.unit_id
LEFT JOIN cost_centers cc
    ON cc.id = su.cost_center_id
WHERE rev.deleted = 0
  AND rev.trip_status IN (4, 5, 6, 7, 8)
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
GROUP BY cc.id, TRIM(cc.name), UPPER(TRIM(rev.pu_state))
ORDER BY base_location, completed_legs DESC;
