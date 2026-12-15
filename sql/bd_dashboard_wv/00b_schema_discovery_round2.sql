/* =====================================================================
   BD DASHBOARD (WV) - 00b SCHEMA DISCOVERY, ROUND 2     (read-only)
   ---------------------------------------------------------------------
   Follows up on the round-1 results. Answers the three things the
   reports still need:
     A. how a turndown and a BD Denied call are recorded   (queries 1-4)
     B. where the division comes from on a turned-down call (queries 5-7)
     C. which cost centers are WV                           (query 8)
   Lookup tables only; nothing here returns patient data or writes to
   the database.
   ===================================================================== */


/* 1. Trip status lookup (9 rows). Maps last_status_id -2/-3/-4/-7/-8. */
SELECT * FROM cad_trip_status;


/* 2. Lost-call status lookup (4 rows). */
SELECT * FROM cad_lost_call_status;


/* 3. How calls end, last 12 months: one row per combination of
      lost_call_status, trip_status (named from query 1), last_status_id,
      canceled_type and deleted. */
SELECT
    rev.lost_call_status,
    rev.trip_status,
    ts.name AS trip_status_name,
    rev.last_status_id,
    rev.canceled_type,
    rev.deleted,
    COUNT(*)                          AS legs,
    SUM(rev.canceled_reason_id > 0)   AS with_cancel_reason_id,
    SUM(TRIM(rev.canceled_reason) <> '') AS with_cancel_reason_text,
    SUM(rev.unit_id > 0)              AS with_unit,
    SUM(rev.schedule_id > 0)          AS with_schedule
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN cad_trip_status ts
    ON ts.id = rev.trip_status
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY rev.lost_call_status, rev.trip_status, ts.name,
         rev.last_status_id, rev.canceled_type, rev.deleted
ORDER BY legs DESC
LIMIT 80;


/* 4. Cancel reasons with how often each was used in the last 12 months.
      Look for the reasons that mean "turned down" and "BD denied". */
SELECT
    cr.*,
    COALESCE(x.legs, 0) AS legs_last_12_months
FROM cad_trip_cancel_reason cr
LEFT JOIN (
    SELECT rev.canceled_reason_id, COUNT(*) AS legs
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
      AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
    GROUP BY rev.canceled_reason_id
) x ON x.canceled_reason_id = cr.cancel_reason_id
ORDER BY legs_last_12_months DESC;


/* 5. Columns of the remaining lookup / lost-call tables. */
SELECT c.table_name, c.ordinal_position, c.column_name, c.data_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name IN (
      'cad_trip_status', 'cad_lost_call_status', 'cad_trip_cancel_reason',
      'cad_trip_legs_lc', 'sched_divisions', 'sched_schedules',
      'bd_contract_statuses', 'ibd_level_of_service'
  )
ORDER BY c.table_name, c.ordinal_position;


/* 6. Can a division be found for WV calls, by lost_call_status? Counts
      how many legs have a unit cost center, a schedule cost center, or a
      profit_center value. */
SELECT
    rev.lost_call_status,
    COUNT(*)                        AS legs,
    SUM(su.cost_center_id > 0)      AS with_unit_cost_center,
    SUM(ss.cost_center_id > 0)      AS with_schedule_cost_center,
    SUM(rev.profit_center > 0)      AS with_profit_center,
    SUM(rev.dispatch_zone_id > 0)   AS with_dispatch_zone
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN sched_units su     ON su.id = rev.unit_id
LEFT JOIN sched_schedules ss ON ss.id = rev.schedule_id
WHERE UPPER(TRIM(rev.pu_state)) = 'WV'
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY rev.lost_call_status
ORDER BY legs DESC;


/* 7. Does profit_center hold a cost_centers.id? If the names in
      cost_center_if_same_id look right, profit_center can be the division. */
SELECT
    rev.profit_center,
    cc.name  AS cost_center_if_same_id,
    COUNT(*) AS wv_legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN cost_centers cc ON cc.id = rev.profit_center
WHERE UPPER(TRIM(rev.pu_state)) = 'WV'
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY rev.profit_center, cc.name
ORDER BY wv_legs DESC
LIMIT 40;


/* 8. Which cost centers are in WV, by the state of their stations, plus
      the division lookup. */
SELECT
    cc.id,
    cc.name,
    GROUP_CONCAT(DISTINCT UPPER(TRIM(st.state)) ORDER BY st.state) AS station_states,
    GROUP_CONCAT(DISTINCT st.division_id ORDER BY st.division_id)   AS station_division_ids
FROM cost_centers cc
LEFT JOIN sched_stations st ON st.cost_center_id = cc.id
GROUP BY cc.id, cc.name
ORDER BY cc.name;

SELECT * FROM sched_divisions;
