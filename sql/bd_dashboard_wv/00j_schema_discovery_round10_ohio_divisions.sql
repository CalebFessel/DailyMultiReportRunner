/* =====================================================================
   BD DASHBOARD - ROUND 10 READ-ONLY CHECK: OHIO DIVISIONS
   ---------------------------------------------------------------------
   For the Ohio copy of the dashboard. Lists the divisions (cost centers
   of the assigned unit) on Ohio-pickup legs in the last 12 months.
   completed_legs shows which divisions really run Ohio work. Put the ids
   of the Ohio divisions in division_ids at the top of the OH run-all
   file (comma-separated, no spaces), then rebuild with
   build_run_all.py. Until then the Ohio copy allows any division.
   Read-only. Requires MySQL 8.0+.
   ===================================================================== */

SELECT
    unit_cc.id                                                      AS cost_center_id,
    COALESCE(TRIM(unit_cc.name), '(no unit)')                       AS division,
    COUNT(*)                                                        AS legs,
    COALESCE(SUM(rev.trip_status IN (4, 5, 6, 7, 8)), 0)            AS completed_legs,
    COALESCE(SUM(rev.trip_status = -1), 0)                          AS cancelled_legs,
    COALESCE(SUM(COALESCE(rev.lost_call_status IN ('1', '2', '3', '4'), 0)
        OR (rev.trip_status = -1
            AND FIND_IN_SET(rev.canceled_reason_id,
                '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131') > 0)), 0)
                                                                    AS lost_legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN sched_units su
    ON su.id = rev.unit_id
LEFT JOIN cost_centers unit_cc
    ON unit_cc.id = su.cost_center_id
WHERE rev.deleted = 0
  AND UPPER(TRIM(rev.pu_state)) = 'OH'
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY unit_cc.id, COALESCE(TRIM(unit_cc.name), '(no unit)')
ORDER BY completed_legs DESC, legs DESC;
