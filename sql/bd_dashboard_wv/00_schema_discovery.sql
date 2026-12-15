/* =====================================================================
   BD DASHBOARD (WV) - 00 SCHEMA DISCOVERY            (read-only, run first)
   ---------------------------------------------------------------------
   The report files (01-04) rely on some TraumaSoft table/column names
   that are NOT used anywhere else in this repo yet. Every such name is
   marked VERIFY in those files. Run each query below against the
   Lynx TraumaSoft MySQL database and use the results to confirm or fix
   them. Nothing here writes to the database.
   ===================================================================== */


/* 1. MySQL version. Reports 01-04 use CTEs (WITH ...), which need 8.0+. */
SELECT VERSION() AS mysql_version;


/* 2. Candidate tables for facilities, turndowns, denials, reasons,
      statuses and divisions. */
SELECT t.table_name, t.table_rows
FROM information_schema.tables t
WHERE t.table_schema = DATABASE()
  AND t.table_name REGEXP 'facilit|location|turn|deni|deny|reason|status|division|region|cost_cent|unit_type|calltype|level'
ORDER BY t.table_name;


/* 3. Candidate columns anywhere in the schema. Look especially for:
        - a turndown / denied flag or status on the trip
        - a reason id or reason text
        - pickup / drop-off facility ids
        - a division / cost center / region id on the trip itself
        - a state column on the facility table                        */
SELECT c.table_name, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.column_name REGEXP 'turn_?down|deni|deny|reason|facilit|division|region|cost_center|state'
ORDER BY c.table_name, c.column_name;


/* 4. Every column on the trip-leg revision table (the main table the
      reports read from). */
SELECT c.ordinal_position, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name = 'cad_trip_legs_rev'
ORDER BY c.ordinal_position;


/* 5. Call types -> level of service. Reports bucket these names into
      WC / ALS / BLS / Other. Check that every type lands where expected. */
SELECT
    ut.id,
    ut.name,
    CASE
        WHEN UPPER(ut.name) LIKE '%WHEEL%'
          OR UPPER(ut.name) LIKE '%W/C%'
          OR UPPER(ut.name) REGEXP '(^|[^A-Z])WC([^A-Z]|$)'  THEN 'WC'
        WHEN UPPER(ut.name) LIKE '%BASIC LIFE%'
          OR UPPER(ut.name) REGEXP '(^|[^A-Z])BLS([^A-Z]|$)' THEN 'BLS'
        WHEN UPPER(ut.name) LIKE '%ADVANCED LIFE%'
          OR UPPER(ut.name) REGEXP '(^|[^A-Z])ALS([^A-Z]|$)' THEN 'ALS'
        ELSE 'Other'
    END AS level_of_service_bucket
FROM sched_unit_types ut
ORDER BY level_of_service_bucket, ut.name;


/* 6. Cost centers (used as "Division"). Identify the WV ones. */
SELECT cc.id, cc.name
FROM cost_centers cc
ORDER BY cc.name;


/* 7. Trip status ids in use over the last 90 days. Use this to find the
      ids that mean "Turned Down" and "BD Denied" (and to confirm that
      2-7 are the completed/handled statuses, as the OTP report assumes).
      If query 2 found a status lookup table, join it here for names. */
SELECT
    rev.last_status_id,
    COUNT(*) AS legs_last_90_days,
    MIN(rev.pickup_time) AS first_seen,
    MAX(rev.pickup_time) AS last_seen
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 90 DAY
GROUP BY rev.last_status_id
ORDER BY rev.last_status_id;


/* 8. Are turned-down / denied trips soft-deleted? If they are, the
      reports' "rev.deleted = 0" filter would hide them. */
SELECT
    rev.deleted,
    rev.last_status_id,
    COUNT(*) AS legs_last_90_days
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 90 DAY
GROUP BY rev.deleted, rev.last_status_id
ORDER BY rev.deleted, rev.last_status_id;
