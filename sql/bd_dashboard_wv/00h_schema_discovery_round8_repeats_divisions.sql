/* =====================================================================
   BD DASHBOARD (WV) - 00h SCHEMA DISCOVERY, ROUND 8: REPEATS AND DIVISIONS
   ---------------------------------------------------------------------
   The first call-level run of report 01 raised four questions:
     A. Recurring transports may be counted twice. Call 300338 (Jul 10,
        no recurrence) and call 300339 (Jul 13, recurrence 2002) are both
        Morgantown Heights dialysis-rotation turndowns. Willow Tree calls
        327300 and 327304 (recurrence 2160) look the same. The first call
        may be the recurrence's parent trip (cad_trip_recurrences.
        parent_trip_id), which carries no recurrence_id.
     B. The same patient may be turned down, then requested again, as a
        new call. Pairs such as 363569 / 363570 and 353579 / 353581 have
        the same facility and pickup time.
     C. Some calls have a lost-call status but a cancel reason such as
        "Duplicate run accidentally created" (343569, 327754).
     D. Some WV calls get an out-of-state division (Cincinnati, Sandusky,
        Indianapolis, Columbus, Massillon) from the unit or schedule.
   Run each query on its own and paste back the results.
   Ids, flags, dates and counts only. Patients appear as a group number
   inside the result, never as an id. Nothing here writes to the database.
   ===================================================================== */


/* 1. A: How a recurrence's parent trip links to the recurrence, for
      recurrences that started in the last 13 months. */
SELECT
    CASE
        WHEN pt.id IS NULL                       THEN 'Parent trip not found'
        WHEN pt.recurrence_id = r.id             THEN 'Parent trip has this recurrence_id'
        WHEN COALESCE(pt.recurrence_id, 0) = 0   THEN 'Parent trip has no recurrence_id'
        ELSE 'Parent trip has another recurrence_id'
    END                                                     AS parent_link,
    COUNT(*)                                                AS recurrences,
    COALESCE(SUM(DATE(pt.trip_date) < ch.first_child_date), 0) AS parent_before_first_child,
    COALESCE(SUM(DATE(pt.trip_date) = ch.first_child_date), 0) AS parent_same_day_as_first_child,
    COALESCE(SUM(pt.call_id = ch.first_child_call_id), 0)   AS parent_shares_call_with_first_child
FROM cad_trip_recurrences r
LEFT JOIN cad_trips pt
    ON pt.id = r.parent_trip_id
LEFT JOIN (
    SELECT
        c.recurrence_id,
        MIN(DATE(c.trip_date)) AS first_child_date,
        MIN(c.call_id)         AS first_child_call_id
    FROM cad_trips c
    WHERE c.recurrence_id > 0
    GROUP BY c.recurrence_id
) ch
    ON ch.recurrence_id = r.id
WHERE r.start_date >= CURDATE() - INTERVAL 13 MONTH
GROUP BY parent_link
ORDER BY recurrences DESC;


/* 2. A and B: the trips behind the calls named above. patient_group
      numbers the patients within this result only (same number = same
      patient). parent_of_recurrence is the recurrence this trip is the
      parent trip of, if any. */
SELECT
    t.call_id,
    t.id                                                    AS trip_id,
    DATE(t.trip_date)                                       AS trip_date,
    DENSE_RANK() OVER (ORDER BY t.patient_id)               AS patient_group,
    NULLIF(t.recurrence_id, 0)                              AS recurrence_id,
    (SELECT MIN(r.id)
       FROM cad_trip_recurrences r
      WHERE r.parent_trip_id = t.id)                        AS parent_of_recurrence,
    t.ordering_facility_id,
    t.deleted
FROM cad_trips t
WHERE t.call_id IN (300338, 300339, 327300, 327304,
                    338471, 338474,
                    333436, 333443, 333444,
                    363569, 363570, 353579, 353581, 266281, 266285,
                    343569, 327754)
ORDER BY t.call_id, t.id;


/* 3. B: Lost calls, last 12 months, WV pickups, and what else happened
      to the same patient around that date. Uses the report's lost and
      reached rules, without the recurring-transport rule.
      served_same_day = we completed another call for the patient that day.
      served_within_3_days = we completed one 0 to 3 days later.
      other_lost_within_3_days = another lost call within 3 days either way. */
WITH call_flags AS (
    SELECT
        t.call_id,
        MIN(t.patient_id)                                   AS patient_id,
        MIN(DATE(rev.pickup_time))                          AS call_date,
        MAX(NULLIF(t.recurrence_id, 0) IS NOT NULL)         AS in_recurrence,
        MAX(rev.trip_status IN (4, 5, 6, 7, 8))             AS completed,
        MAX(rev.trip_status IN (4, 5, 6, 7, 8)
            OR rev.canceled_reason_id = 40
            OR COALESCE(rev.at_scene_time > '2000-01-01', 0)) AS reached,
        MAX(rev.lost_call_status IN ('1', '2', '3', '4')
            OR (rev.trip_status = -1
                AND FIND_IN_SET(rev.canceled_reason_id,
                    '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131') > 0))
                                                            AS lost
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    JOIN cad_trips t
        ON t.id = leg.trip_id
    WHERE rev.deleted = 0
      AND t.call_id > 0
      AND t.patient_id > 0
      AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH - INTERVAL 7 DAY
      AND rev.pickup_time <  CURDATE() + INTERVAL 8 DAY
    GROUP BY t.call_id
),
lost_calls AS (
    SELECT cf.*
    FROM call_flags cf
    JOIN cad_trips t1
        ON t1.call_id = cf.call_id
    JOIN cad_trip_legs leg1
        ON leg1.trip_id = t1.id
    JOIN cad_trip_legs_rev rev1
        ON rev1.leg_id = leg1.id
       AND rev1.rev = leg1.rev
    WHERE cf.lost = 1
      AND cf.reached = 0
      AND cf.call_date >= CURDATE() - INTERVAL 12 MONTH
      AND cf.call_date <  CURDATE() + INTERVAL 1 DAY
      AND UPPER(TRIM(rev1.pu_state)) = 'WV'
    GROUP BY cf.call_id, cf.patient_id, cf.call_date, cf.in_recurrence,
             cf.completed, cf.reached, cf.lost
),
matches AS (
    SELECT
        lc.call_id,
        lc.in_recurrence,
        COALESCE(MAX(o.completed = 1 AND o.call_date = lc.call_date), 0)            AS served_same_day,
        COALESCE(MAX(o.completed = 1
                     AND DATEDIFF(o.call_date, lc.call_date) BETWEEN 0 AND 3), 0)   AS served_within_3_days,
        COALESCE(MAX(o.lost = 1 AND o.reached = 0
                     AND ABS(DATEDIFF(o.call_date, lc.call_date)) <= 3), 0)         AS other_lost_within_3_days
    FROM lost_calls lc
    LEFT JOIN call_flags o
        ON o.patient_id = lc.patient_id
       AND o.call_id <> lc.call_id
    GROUP BY lc.call_id, lc.in_recurrence
)
SELECT
    in_recurrence,
    served_same_day,
    served_within_3_days,
    other_lost_within_3_days,
    COUNT(*) AS lost_calls
FROM matches
GROUP BY in_recurrence, served_same_day, served_within_3_days, other_lost_within_3_days
ORDER BY in_recurrence, served_same_day, served_within_3_days, other_lost_within_3_days;


/* 4. C: Legs with a lost-call status, last 12 months, by cancel reason.
      Shows how often the lost-call status sits on a cancellation that is
      not a turndown (duplicate run, same-day disregard, and so on). */
SELECT
    rev.lost_call_status,
    rev.canceled_reason_id,
    COALESCE(MIN(TRIM(cr.reason)), MIN(TRIM(rev.canceled_reason))) AS cancel_reason,
    COUNT(*)                                                     AS legs,
    MIN(DATE(rev.pickup_time))                                   AS first_seen,
    MAX(DATE(rev.pickup_time))                                   AS last_seen
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN cad_trip_cancel_reason cr
    ON cr.cancel_reason_id = rev.canceled_reason_id
WHERE rev.deleted = 0
  AND rev.lost_call_status IN ('1', '2', '3', '4')
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY rev.lost_call_status, rev.canceled_reason_id
ORDER BY legs DESC
LIMIT 60;


/* 5. D: Divisions (cost centers) on WV-pickup legs, last 12 months,
      from the assigned unit, else the schedule. completed_legs shows
      which divisions really run WV work. lost_legs shows where lost
      legs land. This is also the list for wv_cost_center_ids. */
SELECT
    COALESCE(unit_cc.id, sched_cc.id)                               AS cost_center_id,
    COALESCE(TRIM(unit_cc.name), TRIM(sched_cc.name), '(none)')     AS division,
    COUNT(*)                                                        AS legs,
    COALESCE(SUM(rev.trip_status IN (4, 5, 6, 7, 8)), 0)            AS completed_legs,
    COALESCE(SUM(rev.trip_status = -1), 0)                          AS cancelled_legs,
    COALESCE(SUM(COALESCE(rev.lost_call_status IN ('1', '2', '3', '4'), 0)
        OR (rev.trip_status = -1
            AND FIND_IN_SET(rev.canceled_reason_id,
                '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131') > 0)), 0)
                                                                    AS lost_legs,
    COALESCE(SUM(unit_cc.id IS NULL AND sched_cc.id IS NOT NULL), 0) AS from_schedule_only
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN sched_units su
    ON su.id = rev.unit_id
LEFT JOIN cost_centers unit_cc
    ON unit_cc.id = su.cost_center_id
LEFT JOIN sched_schedules ss
    ON ss.id = rev.schedule_id
LEFT JOIN cost_centers sched_cc
    ON sched_cc.id = ss.cost_center_id
WHERE rev.deleted = 0
  AND UPPER(TRIM(rev.pu_state)) = 'WV'
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY COALESCE(unit_cc.id, sched_cc.id),
         COALESCE(TRIM(unit_cc.name), TRIM(sched_cc.name), '(none)')
ORDER BY legs DESC;
