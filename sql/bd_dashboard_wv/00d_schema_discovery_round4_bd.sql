/* =====================================================================
   BD DASHBOARD (WV) - 00d SCHEMA DISCOVERY, ROUND 4: BD TABLES
   ---------------------------------------------------------------------
   Round 3 showed the trip table's portal flags (request_type,
   tripviewer_schedule) are never set, while bd_calls / bd_trip_legs
   are active. The reports now treat a leg with a bd_trip_legs row as a
   BD (portal) call. This round confirms that.
   Structure and counts only; nothing here returns patient data or
   writes to the database.
   ===================================================================== */


/* 1. All columns of the BD tables. */
SELECT c.table_name, c.ordinal_position, c.column_name, c.column_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name IN ('bd_calls', 'bd_trip_legs')
ORDER BY c.table_name, c.ordinal_position;


/* 2. Does bd_trip_legs.leg_id point at cad_trip_legs.id? */
SELECT
    COUNT(*)                   AS bd_trip_legs_rows,
    COUNT(DISTINCT b.leg_id)   AS distinct_leg_ids,
    SUM(leg.id IS NOT NULL)    AS rows_matching_a_trip_leg
FROM bd_trip_legs b
LEFT JOIN cad_trip_legs leg
    ON leg.id = b.leg_id;


/* 3. BD vs. other legs, last 12 months, by month: share of legs that
      are BD. A portal share that is steady month to month (and not
      100% or ~0%) fits "requested through the portal". */
SELECT
    DATE_FORMAT(rev.pickup_time, '%Y-%m') AS month,
    COUNT(*)                              AS legs,
    SUM(bd.leg_id IS NOT NULL)            AS bd_legs,
    ROUND(100 * SUM(bd.leg_id IS NOT NULL) / COUNT(*), 1) AS bd_pct
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN (SELECT DISTINCT leg_id FROM bd_trip_legs) bd
    ON bd.leg_id = leg.id
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
GROUP BY DATE_FORMAT(rev.pickup_time, '%Y-%m')
ORDER BY month;


/* 4. How BD legs end vs. other legs, last 12 months. */
SELECT
    (bd.leg_id IS NOT NULL) AS is_bd,
    ts.name                 AS trip_status_name,
    rev.lost_call_status,
    COUNT(*)                AS legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN (SELECT DISTINCT leg_id FROM bd_trip_legs) bd
    ON bd.leg_id = leg.id
LEFT JOIN cad_trip_status ts
    ON ts.id = rev.trip_status
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
GROUP BY is_bd, ts.name, rev.lost_call_status
ORDER BY is_bd, legs DESC;
