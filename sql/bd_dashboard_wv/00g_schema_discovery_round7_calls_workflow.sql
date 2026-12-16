/* =====================================================================
   BD DASHBOARD (WV) - 00g SCHEMA DISCOVERY, ROUND 7: CALLS AND WORKFLOW
   ---------------------------------------------------------------------
   Round 6 showed:
     - leg_set is not a grouping (4 values across all legs). Legs link
       up through cad_trip_legs.trip_id to cad_trips, which has call_id
       and recurrence_id. So the request is probably the call, and a
       recurring transport is one call with many trips.
     - at_scene_time is wiped or never set on most cancelled legs, so it
       cannot show whether a crew reached the scene. The status history
       in cad_trip_workflow_statuses may still hold it.
   This round checks both. Run each query on its own and paste back the
   results.
   Ids, flags, dates and counts only. Nothing here returns patient data
   or writes to the database.
   ===================================================================== */


/* 1. How legs link to trips, calls and recurrences, last 12 months. */
SELECT
    COUNT(*)                                            AS legs,
    SUM(t.id IS NOT NULL)                               AS legs_with_trip,
    COUNT(DISTINCT t.id)                                AS trips,
    SUM(COALESCE(t.call_id, 0) <> 0)                    AS legs_with_call,
    COUNT(DISTINCT NULLIF(t.call_id, 0))                AS calls,
    SUM(COALESCE(t.recurrence_id, 0) <> 0)              AS legs_with_recurrence,
    COUNT(DISTINCT NULLIF(t.recurrence_id, 0))          AS recurrences,
    COALESCE(SUM(t.deleted = 1), 0)                     AS legs_on_deleted_trips
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN cad_trips t
    ON t.id = leg.trip_id
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0;


/* 2. Size of a trip, a call and a recurrence, last 12 months.
      span_days = days from first to last pickup in the group.
      mixed = groups with both completed and cancelled legs. */
WITH l AS (
    SELECT
        leg.trip_id,
        NULLIF(t.call_id, 0)        AS call_id,
        NULLIF(t.recurrence_id, 0)  AS recurrence_id,
        rev.pickup_time,
        rev.trip_status
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    LEFT JOIN cad_trips t
        ON t.id = leg.trip_id
    WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
      AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
      AND rev.deleted = 0
),
g AS (
    SELECT 'Trip' AS grouping_level, trip_id AS group_id,
           COUNT(*) AS legs, COUNT(DISTINCT trip_id) AS trips,
           DATEDIFF(MAX(pickup_time), MIN(pickup_time)) AS span_days,
           SUM(trip_status IN (4, 5, 6, 7, 8)) AS completed_legs,
           SUM(trip_status = -1) AS cancelled_legs
    FROM l WHERE trip_id IS NOT NULL GROUP BY trip_id
    UNION ALL
    SELECT 'Call', call_id,
           COUNT(*), COUNT(DISTINCT trip_id),
           DATEDIFF(MAX(pickup_time), MIN(pickup_time)),
           SUM(trip_status IN (4, 5, 6, 7, 8)), SUM(trip_status = -1)
    FROM l WHERE call_id IS NOT NULL GROUP BY call_id
    UNION ALL
    SELECT 'Recurrence', recurrence_id,
           COUNT(*), COUNT(DISTINCT trip_id),
           DATEDIFF(MAX(pickup_time), MIN(pickup_time)),
           SUM(trip_status IN (4, 5, 6, 7, 8)), SUM(trip_status = -1)
    FROM l WHERE recurrence_id IS NOT NULL GROUP BY recurrence_id
)
SELECT
    grouping_level,
    CASE
        WHEN legs = 1   THEN '1 leg'
        WHEN legs = 2   THEN '2 legs'
        WHEN legs <= 5  THEN '3-5 legs'
        WHEN legs <= 20 THEN '6-20 legs'
        ELSE '21+ legs'
    END                                              AS group_size,
    COUNT(*)                                         AS groups_n,
    SUM(legs)                                        AS legs,
    SUM(trips)                                       AS trips,
    SUM(span_days = 0)                               AS groups_on_one_day,
    MAX(span_days)                                   AS max_span_days,
    SUM(completed_legs > 0 AND cancelled_legs > 0)   AS mixed,
    SUM(completed_legs = 0 AND cancelled_legs > 0)   AS all_cancelled
FROM g
GROUP BY grouping_level, group_size
ORDER BY grouping_level, MIN(legs);


/* 3. Columns of the call and recurrence tables. */
SELECT table_name, ordinal_position, column_name, column_type
FROM information_schema.columns
WHERE table_schema = DATABASE()
  AND table_name IN ('cad_trip_recurrences', 'cad_call_recurrences', 'cad_calls')
ORDER BY table_name, ordinal_position;


/* 4. The legs from your report 01 sample, with every other leg on the
      same call or recurrence (12 months back to 90 days ahead). */
WITH sample_trips AS (
    SELECT t.call_id, t.recurrence_id
    FROM cad_trip_legs l2
    JOIN cad_trips t
        ON t.id = l2.trip_id
    WHERE l2.id IN (437421, 437422, 535202, 535203, 496609, 474710)
)
SELECT
    t.call_id,
    t.recurrence_id,
    t.id                      AS trip_id,
    t.trip_date,
    t.trip_number,
    t.origin,
    leg.id                    AS leg_id,
    rev.leg,
    DATE(rev.pickup_time)     AS pickup_date,
    TIME(rev.pickup_time)     AS pickup_time,
    rev.trip_status,
    rev.last_status_id,
    rev.lost_call_status,
    rev.canceled_reason_id,
    rev.standing_order
FROM cad_trips t
JOIN cad_trip_legs leg
    ON leg.trip_id = t.id
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 90 DAY
  AND rev.deleted = 0
  AND (t.call_id IN (SELECT call_id FROM sample_trips WHERE COALESCE(call_id, 0) <> 0)
       OR t.recurrence_id IN (SELECT recurrence_id FROM sample_trips WHERE COALESCE(recurrence_id, 0) <> 0))
ORDER BY t.call_id, t.recurrence_id, rev.pickup_time, leg.id
LIMIT 300;


/* 5. Which workflow status id means "at scene". On completed legs from
      the last 3 months, count how often each status's timestamp equals
      the leg's enroute, at-scene, transporting and destination times. */
SELECT
    w.status_id,
    w.trip_status_id,
    COUNT(*)                                       AS status_rows,
    COUNT(DISTINCT w.leg_id)                       AS legs,
    COALESCE(SUM(w.timestamp = rev.assigned_time), 0)           AS matches_assigned,
    COALESCE(SUM(w.timestamp = rev.enroute_time), 0)            AS matches_enroute,
    COALESCE(SUM(w.timestamp = rev.at_scene_time), 0)           AS matches_at_scene,
    COALESCE(SUM(w.timestamp = rev.transporting_time), 0)       AS matches_transporting,
    COALESCE(SUM(w.timestamp = rev.at_destination_time), 0)     AS matches_at_destination,
    COALESCE(SUM(w.timestamp = rev.clear_time), 0)              AS matches_clear
FROM cad_trip_workflow_statuses w
JOIN cad_trip_legs leg
    ON leg.id = w.leg_id
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 3 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
  AND rev.trip_status IN (4, 5, 6, 7, 8)
GROUP BY w.status_id, w.trip_status_id
ORDER BY legs DESC
LIMIT 60;


/* 6. Which workflow statuses cancelled legs went through, last 12
      months. Reason 40 "Canceled on scene" is the check: the crew was
      there, so those legs should show the at-scene status. */
SELECT
    CASE
        WHEN rev.canceled_reason_id = 40 THEN 'Reason 40 Canceled on scene'
        WHEN COALESCE(rev.lost_call_status, '') IN ('1', '2', '3', '4') THEN 'Lost-call status'
        WHEN FIND_IN_SET(rev.canceled_reason_id,
               '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131') > 0
             THEN 'Lost cancel reason'
        ELSE 'Other cancellation'
    END                          AS cancel_group,
    w.status_id,
    COUNT(DISTINCT leg.id)       AS legs_with_status
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
JOIN cad_trip_workflow_statuses w
    ON w.leg_id = leg.id
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
  AND rev.trip_status = -1
GROUP BY cancel_group, w.status_id
ORDER BY cancel_group, w.status_id;


/* 7. Total cancelled legs per group, to compare with query 6. */
SELECT
    CASE
        WHEN rev.canceled_reason_id = 40 THEN 'Reason 40 Canceled on scene'
        WHEN COALESCE(rev.lost_call_status, '') IN ('1', '2', '3', '4') THEN 'Lost-call status'
        WHEN FIND_IN_SET(rev.canceled_reason_id,
               '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131') > 0
             THEN 'Lost cancel reason'
        ELSE 'Other cancellation'
    END                          AS cancel_group,
    COUNT(*)                     AS cancelled_legs,
    COALESCE(SUM(rev.at_scene_time > '2000-01-01'), 0) AS with_at_scene_time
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
