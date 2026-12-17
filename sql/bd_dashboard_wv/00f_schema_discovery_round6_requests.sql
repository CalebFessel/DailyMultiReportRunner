/* =====================================================================
   BD DASHBOARD (WV) - 00f SCHEMA DISCOVERY, ROUND 6: REQUESTS AND ON SCENE
   ---------------------------------------------------------------------
   Two new rules from the business:
     1. Count calls per request, not per trip leg. A round trip is two
        legs and a recurring (standing order) transport is many legs,
        but each is one request.
     2. A lost call is one that a crew never made it on scene for. A
        recurring transport that was accepted, ran a few times and was
        then cancelled is not a lost call.
   This round finds the column that groups legs into one request, and
   checks whether the on-scene time is reliable on cancelled legs.
   Run each query on its own and paste back the results.
   Column names, ids, flags, times and counts only. Nothing here returns
   patient data or writes to the database.
   ===================================================================== */


/* 1. Columns of the tables that may group legs into a trip or request,
      or record each status a leg went through. */
SELECT table_name, ordinal_position, column_name, column_type
FROM information_schema.columns
WHERE table_schema = DATABASE()
  AND table_name IN ('cad_trip_legs', 'cad_trips', 'cad_trip_leg_statuses',
                     'cad_trip_workflow_statuses', 'cad_trip_legs_misc')
ORDER BY table_name, ordinal_position;


/* 2. Any other dispatch or scheduling column that looks like a link
      between legs (trip, set, parent, recurring series, standing order). */
SELECT table_name, column_name, column_type
FROM information_schema.columns
WHERE table_schema = DATABASE()
  AND (table_name LIKE 'cad%' OR table_name LIKE 'sched%')
  AND (column_name LIKE '%leg_set%'
       OR column_name LIKE '%recur%'
       OR column_name LIKE '%repeat%'
       OR column_name LIKE '%series%'
       OR column_name LIKE '%standing%'
       OR column_name LIKE '%parent%'
       OR column_name IN ('trip_id', 'call_id', 'request_id'))
ORDER BY table_name, column_name
LIMIT 100;


/* 3. How often the link and on-scene columns are filled on trip legs,
      last 12 months, by completed / cancelled / other. */
SELECT
    CASE
        WHEN rev.trip_status IN (4, 5, 6, 7, 8) THEN 'Completed'
        WHEN rev.trip_status = -1               THEN 'Cancelled'
        ELSE 'Other'
    END                                                              AS leg_group,
    COUNT(*)                                                         AS legs,
    SUM(COALESCE(NULLIF(TRIM(rev.leg), ''), '0') <> '0')             AS with_leg,
    SUM(COALESCE(NULLIF(TRIM(rev.leg_set), ''), '0') <> '0')         AS with_leg_set,
    COUNT(DISTINCT NULLIF(NULLIF(TRIM(rev.leg_set), ''), '0'))       AS distinct_leg_sets,
    COALESCE(SUM(rev.round_trip = 1), 0)                                          AS round_trip_flag,
    COALESCE(SUM(rev.standing_order = 1), 0)                                      AS standing_order_flag,
    SUM(COALESCE(rev.return_will_call, 0) <> 0)                      AS return_will_call_flag,
    SUM(COALESCE(rev.schedule_id, 0) <> 0)                           AS with_schedule_id,
    COALESCE(SUM(rev.enroute_time        > '2000-01-01'), 0)                      AS with_enroute_time,
    COALESCE(SUM(rev.at_scene_time       > '2000-01-01'), 0)                      AS with_at_scene_time,
    COALESCE(SUM(rev.atpatientbs_time    > '2000-01-01'), 0)                      AS with_at_patient_time,
    COALESCE(SUM(rev.transporting_time   > '2000-01-01'), 0)                      AS with_transporting_time,
    COALESCE(SUM(rev.at_destination_time > '2000-01-01'), 0)                      AS with_at_destination_time
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
GROUP BY leg_group
ORDER BY leg_group;


/* 4. Which leg numbers are used (for example 1 = outbound, 2 = return),
      last 12 months. */
SELECT
    rev.leg,
    COUNT(*) AS legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
GROUP BY rev.leg
ORDER BY legs DESC
LIMIT 20;


/* 5. How many legs share one leg_set, last 12 months. If leg_set is a
      round trip, most sets have 2 legs on one day. If it is a recurring
      series, many sets have lots of legs over weeks. mixed_sets = sets
      with both completed and cancelled legs. */
WITH sets AS (
    SELECT
        TRIM(rev.leg_set)                                      AS leg_set,
        COUNT(*)                                               AS legs,
        COUNT(DISTINCT DATE(rev.pickup_time))                  AS days,
        DATEDIFF(MAX(rev.pickup_time), MIN(rev.pickup_time))   AS span_days,
        SUM(rev.trip_status IN (4, 5, 6, 7, 8))                AS completed_legs,
        SUM(rev.trip_status = -1)                              AS cancelled_legs
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
      AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
      AND rev.deleted = 0
      AND COALESCE(NULLIF(TRIM(rev.leg_set), ''), '0') <> '0'
    GROUP BY TRIM(rev.leg_set)
)
SELECT
    CASE
        WHEN legs = 1   THEN '1 leg'
        WHEN legs = 2   THEN '2 legs'
        WHEN legs <= 5  THEN '3-5 legs'
        WHEN legs <= 20 THEN '6-20 legs'
        ELSE '21+ legs'
    END                                         AS set_size,
    COUNT(*)                                    AS sets,
    SUM(legs)                                   AS legs,
    SUM(days = 1)                               AS sets_on_one_day,
    MAX(span_days)                              AS max_span_days,
    SUM(completed_legs > 0 AND cancelled_legs > 0) AS mixed_sets,
    SUM(completed_legs = 0 AND cancelled_legs > 0) AS all_cancelled_sets
FROM sets
GROUP BY set_size
ORDER BY MIN(legs);


/* 6. The legs from your report 01 sample, with every other leg that
      shares their leg_set (12 months back to 90 days ahead). Shows what
      a set looks like in practice. */
SELECT
    TRIM(rev.leg_set)         AS leg_set,
    rev.leg_id,
    rev.leg,
    leg.run_number,
    DATE(rev.pickup_time)     AS pickup_date,
    TIME(rev.pickup_time)     AS pickup_time,
    rev.trip_status,
    rev.lost_call_status,
    rev.canceled_reason_id,
    rev.round_trip,
    rev.standing_order,
    rev.schedule_id,
    COALESCE(rev.at_scene_time > '2000-01-01', 0) AS crew_on_scene
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 90 DAY
  AND rev.leg_set IN (
        SELECT r2.leg_set
        FROM cad_trip_legs l2
        JOIN cad_trip_legs_rev r2
            ON r2.leg_id = l2.id
           AND r2.rev = l2.rev
        WHERE l2.id IN (437421, 437422, 535202, 535203, 496609, 474710)
          AND COALESCE(NULLIF(TRIM(r2.leg_set), ''), '0') <> '0'
      )
ORDER BY leg_set, rev.pickup_time, rev.leg_id
LIMIT 200;


/* 7. Did a crew reach the scene on cancelled legs, last 12 months?
      "Canceled on scene" (reason 40) is the check: if the on-scene
      time is reliable, nearly all of those have it. */
SELECT
    CASE
        WHEN rev.canceled_reason_id = 40 THEN 'Cancel reason 40 Canceled on scene'
        WHEN COALESCE(rev.lost_call_status, '') IN ('1', '2', '3', '4') THEN 'Lost-call status'
        WHEN FIND_IN_SET(rev.canceled_reason_id,
               '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131') > 0
             THEN 'Lost cancel reason'
        ELSE 'Other cancellation'
    END                                                  AS cancel_group,
    COUNT(*)                                             AS legs,
    SUM(COALESCE(rev.unit_id, 0) <> 0)                   AS with_unit,
    COALESCE(SUM(rev.enroute_time      > '2000-01-01'), 0)            AS with_enroute_time,
    COALESCE(SUM(rev.at_scene_time     > '2000-01-01'), 0)            AS with_at_scene_time,
    COALESCE(SUM(rev.atpatientbs_time  > '2000-01-01'), 0)            AS with_at_patient_time,
    COALESCE(SUM(rev.transporting_time > '2000-01-01'), 0)            AS with_transporting_time
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
  AND rev.trip_status = -1
GROUP BY cancel_group
ORDER BY cancel_group;


/* 8. What the leg status table holds (a lookup, or a history of each
      status a leg went through). First 30 rows only. */
SELECT *
FROM cad_trip_leg_statuses
LIMIT 30;
