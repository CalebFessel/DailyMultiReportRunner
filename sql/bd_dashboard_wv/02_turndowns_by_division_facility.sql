/* =====================================================================
   BD DASHBOARD (WV) - 02 TURNDOWNS BY DIVISION AND FACILITY
   ---------------------------------------------------------------------
   One row per division + facility. Turndowns and BD Denied calls are
   split by level of service (WC / ALS / BLS), next to completed calls so
   the lost-call rate can be read directly.
     lost_calls      = turndowns + BD denied
     total_requests  = completed + lost_calls
     lost_pct        = lost_calls / total_requests * 100
   Counts are calls (requests), not trip legs: both legs of a round trip
   are one call. A call is lost only if no crew reached the patient. A
   recurring transport that ran at least once has no lost calls, and one
   that never ran counts as one lost call.
   Run the 00 discovery scripts first and fix every name marked VERIFY.
   Requires MySQL 8.0+ (CTEs).
   ===================================================================== */

WITH RECURSIVE
/* ---------------------------------------------------------------------
   PARAMETERS - edit here only.
   --------------------------------------------------------------------- */
params AS (
    SELECT
        /* Window: first day of the month 12 months ago -> end of today. */
        CAST(DATE_FORMAT(CURDATE() - INTERVAL 12 MONTH, '%Y-%m-01') AS DATETIME) AS start_dt,
        CAST(CURDATE() + INTERVAL 1 DAY AS DATETIME)                             AS end_dt,

        /* Scope: pickup address is in this state ... */
        'WV' AS state_code,
        /* ... OR the call's division is one of these cost_centers.id values
           (comma-separated). Leave '' to scope by pickup state only. */
        ''   AS scope_division_ids,                 /*VERIFY*/

        /* Divisions a call can be reported under (cost_centers.id,
           comma-separated). WV: 23 Morgantown, 29 Charles Town,
           32 Charleston, 28 Clarksburg, 35 Parkersburg, 27 Berkeley
           Springs, 31 McDowell, 37 Beckley, 39 Wyoming (round 8).
           A unit from any other division (for WV: Columbus, Cincinnati,
           Massillon) does not set the division, and the usual division
           of a facility or pickup ZIP is picked only from these,
           so such calls fall back to a division of this state.
           Leave '' to allow any. */
        '23,29,32,28,35,27,31,37,39' AS division_ids,

        /* Completed = cad_trip_legs_rev.trip_status in these cad_trip_status
           ids: 4 Complete, 5 Validated, 6 Billed, 7 Closed, 8 No Bill. */
        '4,5,6,7,8'   AS completed_trip_statuses,

        /* Lost call = cad_trip_legs_rev.lost_call_status in these
           cad_lost_call_status ids. Each id is the turndown reason:
           1 Facility unable to accept ETA, 2 Crew Unavailable,
           3 Insurance Issue, 4 Bariatric Patient. Every lost call has
           trip_status -1 Cancelled. */
        '1,2,3,4'     AS lost_call_statuses,

        /* BD call = requested by a facility through the request portal:
           the leg has a row in bd_trip_legs (all 29,275 rows match a trip
           leg, ~8% of legs per month), or request_type is in this list or
           tripviewer_schedule = 1 (both unused in the last 12 months). */
        'tripviewer'  AS bd_request_types,

        /* Also lost: a cancelled call (trip_status -1) whose cancel reason
           means we could not or would not do the transport
           (cad_trip_cancel_reason ids, comma-separated, no spaces):
             capacity / referred out  144 41 113 120 51 121 122 100
             requester declined ETA   127 45 50 137 69
             equipment / vehicle      135 136 56 93
             unsafe / impractical     143 145 124 125
             insurance                130 131
           Patient- or facility-driven cancellations are left out.
           A lost BD call is "BD Denied", any other lost call is "Turndown". */
        '144,41,113,120,51,121,122,100,127,45,50,137,69,135,136,56,93,143,145,124,125,130,131'
                      AS lost_cancel_reason_ids,

        /* A crew reached the patient on a cancelled leg with these cancel
           reasons (40 Canceled on scene), so the call is not lost. */
        '40'          AS on_scene_cancel_reason_ids,

        /* Not lost even with a lost-call status: cancellations that only
           correct the record. 126 Duplicate run accidentally created,
           58 Duplicate transport already in the system, 118 Scheduled date
           or time is incorrect, 119 Time/date of the appointment changed. */
        '126,58,118,119' AS not_lost_cancel_reason_ids,

        /* Not lost either: we completed another call for the same patient
           (cad_trips.patient_id) on the same pickup date, created at or
           after the lost call, so the re-request was served. Patient ids
           that are placeholders shared by unrelated calls never link two
           calls. Round 9 (12 months): 29724 has 4,523 calls from 797
           facilities, up to 57 a day. 118332 has 3,502 from 762, up to 43.
           69199 has 118 from 73, up to 12. 78539 has 71 from 24, up to 7.
           Listing a real patient here only keeps their turndowns counted. */
        '29724,118332,69199,78539' AS placeholder_patient_ids,

        /* 1 = keep soft-deleted legs. Only 14 lost calls in 12 months are
           soft-deleted (round 2, query 3), so the default leaves them out. */
        0             AS include_deleted
),

/* Cancel-reason lookup, one row per id (guards against duplicate ids). */
cancel_reasons AS (
    SELECT cr.cancel_reason_id, MIN(TRIM(cr.reason)) AS reason
    FROM cad_trip_cancel_reason cr
    GROUP BY cr.cancel_reason_id
),

/* Legs that came in through the request portal (BD calls). */
bd_legs AS (
    SELECT DISTINCT b.leg_id
    FROM bd_trip_legs b
),

/* Recurring series. A recurring transport is a recurrence plus its parent
   trip (cad_trip_recurrences.parent_trip_id). The parent trip is the
   series' first date but carries no recurrence_id. A renewed series is a
   new recurrence whose parent trip belongs to the old one, so the chain
   is followed back and series_id is the oldest recurrence in it. */
recurrence_chain AS (
    SELECT r.id AS recurrence_id, r.id AS series_id, r.parent_trip_id, 0 AS depth
    FROM cad_trip_recurrences r
    UNION ALL
    SELECT rc.recurrence_id, pr.id, pr.parent_trip_id, rc.depth + 1
    FROM recurrence_chain rc
    JOIN cad_trips pt
        ON pt.id = rc.parent_trip_id
    JOIN cad_trip_recurrences pr
        ON pr.id = pt.recurrence_id
    WHERE rc.depth < 20
      AND pr.id <> rc.series_id
),
recurrence_series AS (
    SELECT x.recurrence_id, x.series_id
    FROM (
        SELECT rc.recurrence_id, rc.series_id,
               ROW_NUMBER() OVER (PARTITION BY rc.recurrence_id
                                  ORDER BY rc.depth DESC) AS rn
        FROM recurrence_chain rc
    ) x
    WHERE x.rn = 1
),
/* Each trip's series: from its own recurrence, else from the recurrence
   it is the parent trip of. */
trip_series AS (
    SELECT s.trip_id, MIN(COALESCE(rs.series_id, s.recurrence_id)) AS series_id
    FROM (
        SELECT t.id AS trip_id, t.recurrence_id
        FROM cad_trips t
        WHERE t.recurrence_id > 0
        UNION ALL
        SELECT r.parent_trip_id, r.id
        FROM cad_trip_recurrences r
        WHERE r.parent_trip_id > 0
    ) s
    LEFT JOIN recurrence_series rs
        ON rs.recurrence_id = s.recurrence_id
    GROUP BY s.trip_id
),

/* ---------------------------------------------------------------------
   One row per trip leg (current revision) in the window. Everything
   from here to wv_requests is identical in files 01-04: when you change
   it, make the same change in the other files.
   --------------------------------------------------------------------- */
legs AS (
    SELECT
        leg.id                                   AS leg_id,
        leg.run_number,
        leg.trip_id,
        NULLIF(t.call_id, 0)                     AS call_id,
        ts.series_id                             AS recurrence_id,
        CASE
            WHEN t.patient_id > 0
             AND NOT FIND_IN_SET(t.patient_id, p.placeholder_patient_ids) > 0
                THEN t.patient_id
        END                                      AS patient_id,
        leg.created                              AS leg_created,
        /* The call is the request: one pickup date, both legs of a round
           trip. A recurring transport is one call per date, all in one
           series (recurrence_id here is the series, see trip_series). */
        CASE
            WHEN t.call_id > 0   THEN CONCAT('C', t.call_id)
            WHEN leg.trip_id > 0 THEN CONCAT('T', leg.trip_id)
            ELSE CONCAT('L', leg.id)
        END                                      AS call_key,
        rev.pickup_time,
        DATE(DATE_FORMAT(rev.pickup_time, '%Y-%m-01')) AS month_start,
        rev.last_status_id,
        rev.trip_status,
        rev.lost_call_status,
        rev.deleted,

        COALESCE(TRIM(ut.name), 'Unknown Call Type') AS call_type,
        CASE
            WHEN UPPER(ut.name) LIKE '%WHEEL%'
              OR UPPER(ut.name) LIKE '%W/C%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])WC([^A-Z]|$)'  THEN 'WC'
            WHEN UPPER(ut.name) LIKE '%BASIC LIFE%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])BLS([^A-Z]|$)' THEN 'BLS'
            WHEN UPPER(ut.name) LIKE '%ADVANCED LIFE%'
              OR UPPER(ut.name) REGEXP '(^|[^A-Z])ALS([^A-Z]|$)' THEN 'ALS'
            ELSE 'Other'
        END AS level_of_service,

        /* Facility = the ordering (requesting) facility, falls back to the
           pickup facility, then the drop-off facility. */
        CASE
            WHEN rev.ordering_facility_id > 0 AND TRIM(rev.ordering_facility_name) <> ''
                THEN TRIM(rev.ordering_facility_name)
            WHEN rev.pu_facility_id > 0 AND TRIM(rev.pu_facility_name) <> ''
                THEN TRIM(rev.pu_facility_name)
            WHEN rev.do_facility_id > 0 AND TRIM(rev.do_facility_name) <> ''
                THEN TRIM(rev.do_facility_name)
            ELSE 'Non-Facility (Residence/Other)'
        END AS facility_name,
        CASE
            WHEN rev.ordering_facility_id > 0 AND TRIM(rev.ordering_facility_name) <> '' THEN 'Ordering'
            WHEN rev.pu_facility_id > 0 AND TRIM(rev.pu_facility_name) <> ''             THEN 'Pickup'
            WHEN rev.do_facility_id > 0 AND TRIM(rev.do_facility_name) <> ''             THEN 'Drop-off'
            ELSE 'None'
        END AS facility_role,
        UPPER(TRIM(rev.pu_state)) AS pickup_state,

        /* Direct division = cost center of the assigned unit. The
           schedule's cost center is not used: on WV pickups it is only
           ever set on cancelled legs and points at out-of-state divisions
           (Cincinnati, Sandusky, Indianapolis), round 8 query 5. Calls with
           no unit get the facility's or pickup ZIP's usual division in
           trip_requests below. */
        unit_cc.id                                        AS direct_division_id,
        TRIM(unit_cc.name)                                AS direct_division,
        LEFT(TRIM(rev.pu_zipcode), 5)                     AS pickup_zip,

        /* Request channel: BD (portal) vs. everything else. */
        CASE
            WHEN bd.leg_id IS NOT NULL
              OR FIND_IN_SET(rev.request_type, p.bd_request_types) > 0
              OR rev.tripviewer_schedule = 1               THEN 'BD (Portal)'
            WHEN rev.request_type IS NOT NULL
             AND rev.request_type <> ''                    THEN CONCAT('Other (', rev.request_type, ')')
            ELSE 'Dispatch-entered'
        END AS request_channel,
        rev.broker_status,

        /* Reason: for a lost call, its lost-call reason, otherwise the
           cancel reason. cancel_reason is kept separately for detail. */
        CASE
            WHEN FIND_IN_SET(rev.lost_call_status, p.lost_call_statuses) > 0
                THEN COALESCE(
                    NULLIF(TRIM(REPLACE(lcs.status, 'Lost Call - ', '')), ''),
                    CONCAT('Lost call status ', rev.lost_call_status))
            ELSE COALESCE(NULLIF(rsn.reason, ''), NULLIF(TRIM(rev.canceled_reason), ''))
        END AS reason,
        COALESCE(NULLIF(rsn.reason, ''), NULLIF(TRIM(rev.canceled_reason), '')) AS cancel_reason,

        /* Leg flags, 1 or 0. */
        COALESCE(FIND_IN_SET(rev.trip_status, p.completed_trip_statuses) > 0, 0) AS is_completed,
        /* A crew reached the patient: the leg was completed, was cancelled
           with an on-scene reason, or has an on-scene time. */
        COALESCE(FIND_IN_SET(rev.trip_status, p.completed_trip_statuses) > 0
                 OR FIND_IN_SET(rev.canceled_reason_id, p.on_scene_cancel_reason_ids) > 0
                 OR rev.at_scene_time > '2000-01-01', 0)                         AS is_reached,
        COALESCE((FIND_IN_SET(rev.lost_call_status, p.lost_call_statuses) > 0
                  AND NOT FIND_IN_SET(COALESCE(rev.canceled_reason_id, 0),
                                      p.not_lost_cancel_reason_ids) > 0)
                 OR (rev.trip_status = -1
                     AND FIND_IN_SET(rev.canceled_reason_id, p.lost_cancel_reason_ids) > 0), 0) AS is_lost,
        COALESCE(bd.leg_id IS NOT NULL
                 OR FIND_IN_SET(rev.request_type, p.bd_request_types) > 0
                 OR rev.tripviewer_schedule = 1, 0)                              AS is_bd,

        /* Which rule made the leg a lost leg. */
        CASE
            WHEN FIND_IN_SET(rev.trip_status, p.completed_trip_statuses) > 0 THEN NULL
            WHEN FIND_IN_SET(rev.lost_call_status, p.lost_call_statuses) > 0
             AND NOT FIND_IN_SET(COALESCE(rev.canceled_reason_id, 0),
                                 p.not_lost_cancel_reason_ids) > 0       THEN 'Lost-call status'
            WHEN rev.trip_status = -1
             AND FIND_IN_SET(rev.canceled_reason_id, p.lost_cancel_reason_ids) > 0 THEN 'Cancel reason'
            ELSE NULL
        END AS lost_basis,

        p.state_code,
        p.scope_division_ids
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    CROSS JOIN params p
    LEFT JOIN cad_trips t
        ON t.id = leg.trip_id
    LEFT JOIN trip_series ts
        ON ts.trip_id = leg.trip_id
    LEFT JOIN sched_unit_types ut
        ON ut.id = rev.calltype_id
    LEFT JOIN sched_units su
        ON su.id = rev.unit_id
    LEFT JOIN cost_centers unit_cc
        ON unit_cc.id = su.cost_center_id
       AND (p.division_ids = ''
            OR FIND_IN_SET(su.cost_center_id, p.division_ids) > 0)
    LEFT JOIN cancel_reasons rsn
        ON rsn.cancel_reason_id = rev.canceled_reason_id
    LEFT JOIN cad_lost_call_status lcs
        ON lcs.id = rev.lost_call_status
    LEFT JOIN bd_legs bd
        ON bd.leg_id = leg.id
    WHERE (rev.deleted = 0 OR p.include_deleted = 1)
      AND rev.pickup_time >= p.start_dt
      AND rev.pickup_time <  p.end_dt
),

/* Every leg, at any date, of the recurring transports that have a leg in
   the window. A recurring transport was accepted if a crew reached the
   patient on any of its legs. first_call_id is the call of its first leg. */
recurrence_legs AS (
    SELECT
        ts.series_id         AS recurrence_id,
        NULLIF(t.call_id, 0) AS call_id,
        leg.id               AS leg_id,
        rev.pickup_time,
        COALESCE(FIND_IN_SET(rev.trip_status, p.completed_trip_statuses) > 0
                 OR FIND_IN_SET(rev.canceled_reason_id, p.on_scene_cancel_reason_ids) > 0
                 OR rev.at_scene_time > '2000-01-01', 0) AS is_reached
    FROM (SELECT DISTINCT l.recurrence_id FROM legs l WHERE l.recurrence_id IS NOT NULL) wr
    JOIN trip_series ts
        ON ts.series_id = wr.recurrence_id
    JOIN cad_trips t
        ON t.id = ts.trip_id
    JOIN cad_trip_legs leg
        ON leg.trip_id = t.id
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    CROSS JOIN params p
    WHERE (rev.deleted = 0 OR p.include_deleted = 1)
),
recurrence_history AS (
    SELECT
        x.recurrence_id,
        MAX(x.is_reached)                            AS ever_reached,
        MAX(CASE WHEN x.rn = 1 THEN x.call_id END)   AS first_call_id
    FROM (
        SELECT rl.*,
               ROW_NUMBER() OVER (PARTITION BY rl.recurrence_id
                                  ORDER BY rl.pickup_time, rl.leg_id) AS rn
        FROM recurrence_legs rl
    ) x
    GROUP BY x.recurrence_id
),

/* Call-level flags on every leg, and the leg that represents the call:
   its first completed leg, else its first lost leg, else its first leg. */
call_legs AS (
    SELECT
        l.*,
        MAX(l.is_completed) OVER w AS call_completed,
        MAX(l.is_reached)   OVER w AS call_reached,
        MAX(l.is_lost)      OVER w AS call_lost,
        MAX(l.is_bd)        OVER w AS call_bd,
        COUNT(*)            OVER w AS legs_in_call,
        MIN(l.patient_id)   OVER w AS call_patient_id,
        MIN(l.leg_created)  OVER w AS call_created,
        ROW_NUMBER() OVER (PARTITION BY l.call_key
                           ORDER BY l.is_completed DESC, l.is_lost DESC,
                                    l.pickup_time, l.leg_id) AS call_rn
    FROM legs l
    WINDOW w AS (PARTITION BY l.call_key)
),

/* Completed calls by patient and pickup date, for the re-request rule. */
patient_served AS (
    SELECT
        cl.call_key,
        cl.call_patient_id      AS patient_id,
        DATE(cl.pickup_time)    AS pickup_date,
        cl.call_created
    FROM call_legs cl
    WHERE cl.call_rn = 1
      AND cl.call_completed = 1
      AND cl.call_patient_id IS NOT NULL
),

/* One row per call (request) with its outcome.
   Completed  = a leg was completed.
   Lost       = a leg was lost and no crew reached the patient on any leg
                of the call. For a recurring transport: no crew reached
                the patient on any leg of the whole series, and then it
                counts once, on the series' first call. And no later call
                for the same patient on the same day was completed.
   A lost BD call is "BD Denied", any other lost call is "Turndown". */
call_outcomes AS (
    SELECT
        cl.call_key,
        cl.call_id,
        cl.recurrence_id,
        cl.legs_in_call,
        cl.leg_id,
        cl.run_number,
        cl.pickup_time,
        cl.month_start,
        cl.last_status_id,
        cl.trip_status,
        cl.lost_call_status,
        cl.call_type,
        cl.level_of_service,
        cl.facility_name,
        cl.facility_role,
        cl.pickup_state,
        cl.direct_division_id,
        cl.direct_division,
        cl.pickup_zip,
        CASE WHEN cl.call_bd = 1 THEN 'BD (Portal)' ELSE cl.request_channel END AS request_channel,
        cl.broker_status,
        cl.reason,
        cl.cancel_reason,
        cl.lost_basis,
        CASE
            WHEN cl.call_completed = 1 THEN 'Completed'
            WHEN cl.call_lost = 0 OR cl.call_reached = 1 THEN 'Other'
            WHEN rh.recurrence_id IS NOT NULL
             AND (rh.ever_reached = 1 OR NOT (cl.call_id <=> rh.first_call_id)) THEN 'Other'
            WHEN EXISTS (
                SELECT 1
                FROM patient_served ps
                WHERE ps.patient_id = cl.call_patient_id
                  AND ps.pickup_date = DATE(cl.pickup_time)
                  AND ps.call_key <> cl.call_key
                  AND (ps.call_created >= cl.call_created
                       OR ps.call_created IS NULL
                       OR cl.call_created IS NULL)
            ) THEN 'Other'
            WHEN cl.call_bd = 1 THEN 'BD Denied'
            ELSE 'Turndown'
        END AS outcome_raw,
        cl.state_code,
        cl.scope_division_ids
    FROM call_legs cl
    LEFT JOIN recurrence_history rh
        ON rh.recurrence_id = cl.recurrence_id
    WHERE cl.call_rn = 1
),

/* Exact repeats: two or more lost calls for the same facility, pickup
   time and level of service are one request entered more than once, so
   only the first (lowest call_id) stays lost. The others become Other.
   Calls with no facility are left alone. */
calls AS (
    SELECT
        co.*,
        CASE
            WHEN co.outcome_raw IN ('Turndown', 'BD Denied')
             AND co.facility_role <> 'None'
             AND ROW_NUMBER() OVER (
                     PARTITION BY co.facility_name, co.pickup_time,
                                  co.level_of_service,
                                  co.outcome_raw IN ('Turndown', 'BD Denied')
                     ORDER BY co.call_id, co.call_key) > 1 THEN 'Other'
            ELSE co.outcome_raw
        END AS outcome
    FROM call_outcomes co
),

/* Usual division of each facility / pickup ZIP: the division that ran
   most of its completed legs in the window. */
facility_division AS (
    SELECT
        l.facility_name,
        l.direct_division_id   AS division_id,
        MIN(l.direct_division) AS division,
        ROW_NUMBER() OVER (PARTITION BY l.facility_name
                           ORDER BY COUNT(*) DESC, l.direct_division_id) AS rn
    FROM legs l
    WHERE l.is_completed = 1
      AND l.direct_division_id IS NOT NULL
      AND l.facility_role <> 'None'
    GROUP BY l.facility_name, l.direct_division_id
),
zip_division AS (
    SELECT
        l.pickup_zip,
        l.direct_division_id   AS division_id,
        MIN(l.direct_division) AS division,
        ROW_NUMBER() OVER (PARTITION BY l.pickup_zip
                           ORDER BY COUNT(*) DESC, l.direct_division_id) AS rn
    FROM legs l
    WHERE l.is_completed = 1
      AND l.direct_division_id IS NOT NULL
      AND l.pickup_zip <> ''
    GROUP BY l.pickup_zip, l.direct_division_id
),

/* Final division: direct, else facility's usual, else pickup ZIP's usual. */
trip_requests AS (
    SELECT
        c.*,
        COALESCE(c.direct_division_id, fd.division_id, zd.division_id) AS division_id,
        COALESCE(c.direct_division, fd.division, zd.division, 'No Division Assigned') AS division,
        CASE
            WHEN c.direct_division_id IS NOT NULL THEN 'Unit'
            WHEN fd.division_id IS NOT NULL       THEN 'Facility usual'
            WHEN zd.division_id IS NOT NULL       THEN 'Pickup ZIP usual'
            ELSE 'None'
        END AS division_source
    FROM calls c
    LEFT JOIN facility_division fd
        ON fd.facility_name = c.facility_name
       AND fd.rn = 1
       AND c.facility_role <> 'None'
    LEFT JOIN zip_division zd
        ON zd.pickup_zip = c.pickup_zip
       AND zd.rn = 1
),

/* This state only. */
wv_requests AS (
    SELECT tr.*
    FROM trip_requests tr
    WHERE tr.pickup_state = tr.state_code
       OR FIND_IN_SET(tr.division_id, tr.scope_division_ids) > 0
)
SELECT
    r.division,
    r.facility_name,

    SUM(r.outcome = 'Turndown' AND r.level_of_service = 'WC')  AS turndown_wc,
    SUM(r.outcome = 'Turndown' AND r.level_of_service = 'ALS') AS turndown_als,
    SUM(r.outcome = 'Turndown' AND r.level_of_service = 'BLS') AS turndown_bls,
    SUM(r.outcome = 'Turndown')                                AS turndown_total,

    SUM(r.outcome = 'BD Denied' AND r.level_of_service = 'WC')  AS bd_denied_wc,
    SUM(r.outcome = 'BD Denied' AND r.level_of_service = 'ALS') AS bd_denied_als,
    SUM(r.outcome = 'BD Denied' AND r.level_of_service = 'BLS') AS bd_denied_bls,
    SUM(r.outcome = 'BD Denied')                                AS bd_denied_total,

    SUM(r.outcome IN ('Turndown', 'BD Denied'))                 AS lost_calls,
    SUM(r.outcome = 'Completed')                                AS completed_calls,
    SUM(r.outcome IN ('Turndown', 'BD Denied', 'Completed'))    AS total_requests,
    ROUND(
        100 * SUM(r.outcome IN ('Turndown', 'BD Denied'))
            / NULLIF(SUM(r.outcome IN ('Turndown', 'BD Denied', 'Completed')), 0),
        2
    ) AS lost_pct
FROM wv_requests r
WHERE r.level_of_service IN ('WC', 'ALS', 'BLS')
GROUP BY r.division, r.facility_name
HAVING lost_calls > 0
ORDER BY r.division, lost_calls DESC, r.facility_name;
