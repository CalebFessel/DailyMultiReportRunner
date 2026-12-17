/* =====================================================================
   BD DASHBOARD (WV) - 00c SCHEMA DISCOVERY, ROUND 3: REQUEST PORTAL
   ---------------------------------------------------------------------
   BD calls are trips that facilities request through the TraumaSoft
   request portal. This round finds:
     A. which tables hold portal requests, and how a denied request
        is recorded                                     (queries 1-3)
     B. how a dispatched trip shows that it came from the portal, and
        how a denied portal request ends                (queries 4-6)
     C. other places a division could come from          (queries 7-8)
   Structure and counts only; nothing here returns patient data or
   writes to the database.
   ===================================================================== */


/* 1. Size and last update of the candidate portal tables. */
SELECT t.table_name, t.table_rows, t.create_time, t.update_time
FROM information_schema.tables t
WHERE t.table_schema = DATABASE()
  AND t.table_name IN (
      'bd_calls', 'bd_calls_log', 'bd_trip_legs', 'bd_trip_legs_log',
      'bd_contract_statuses', 'ibd_trips', 'ibd_trips_requested',
      'ibd_trip_legs_approval', 'ibd_trip_legs_approval_log',
      'ibd_trips_lc', 'ibd_lc_denial_reasons', 'cad_trip_legs_lc',
      'tpi_trip_updates', 'tripviewer_hold_reasons',
      'ibd_verification_hold_reasons', 'ibd_verification_holds'
  )
ORDER BY t.table_name;


/* 2. Key columns of those tables: ids, links to trips, status /
      approval / denial / reason fields, facility, state, call type,
      and dates. */
SELECT c.table_name, c.ordinal_position, c.column_name, c.column_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name IN (
      'bd_calls', 'bd_trip_legs', 'bd_contract_statuses',
      'ibd_trips', 'ibd_trips_requested',
      'ibd_trip_legs_approval', 'ibd_trips_lc', 'ibd_lc_denial_reasons',
      'cad_trip_legs_lc', 'tpi_trip_updates', 'tripviewer_hold_reasons'
  )
  AND (
         c.column_key = 'PRI'
      OR c.column_name REGEXP 'status|approv|accept|deni|deny|declin|reject|reason|cancel|hold'
      OR c.column_name REGEXP '(^|_)(id|leg_id|trip_id|call_id|run_number|rev)$'
      OR c.column_name REGEXP 'facility_id|pu_state|calltype|los_id|company'
      OR c.column_name REGEXP 'created|modified|date|_time$'
  )
ORDER BY c.table_name, c.ordinal_position;


/* 3. Lookup tables that may name the denial / approval outcomes. */
SELECT * FROM bd_contract_statuses;
SELECT * FROM cad_lost_call_status;


/* 4. Definitions of the trip-table columns that may mark a portal
      request (enum values are listed in column_type). */
SELECT c.column_name, c.column_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name = 'cad_trip_legs_rev'
  AND c.column_name IN ('request_type', 'source_id', 'tripviewer_schedule',
                        'tv_ack_by_dispatch', 'broker_status',
                        'broker_status_calltype', 'company_id')
ORDER BY c.ordinal_position;


/* 5. How portal requests end, last 12 months. One row per combination
      of request_type, tripviewer_schedule, broker_status, trip status
      and lost-call status. Shows whether denied portal requests are
      lost calls, plain cancellations, or broker_status = 'denied'. */
SELECT
    rev.request_type,
    rev.tripviewer_schedule,
    rev.broker_status,
    rev.broker_status_calltype,
    ts.name                    AS trip_status_name,
    rev.lost_call_status,
    COUNT(*)                   AS legs,
    SUM(TRIM(rev.canceled_reason) <> '') AS with_cancel_reason_text
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN cad_trip_status ts
    ON ts.id = rev.trip_status
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
GROUP BY rev.request_type, rev.tripviewer_schedule, rev.broker_status,
         rev.broker_status_calltype, ts.name, rev.lost_call_status
ORDER BY legs DESC
LIMIT 80;


/* 6. Most common cancel reasons on cancelled portal requests that are
      NOT lost calls - these may be denials recorded as plain cancels. */
SELECT
    COALESCE(NULLIF(TRIM(cr.reason), ''), '(no reason id)') AS cancel_reason,
    COUNT(*) AS legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN (
    SELECT cancel_reason_id, MIN(reason) AS reason
    FROM cad_trip_cancel_reason
    GROUP BY cancel_reason_id
) cr ON cr.cancel_reason_id = rev.canceled_reason_id
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
  AND rev.trip_status = -1
  AND (rev.lost_call_status IS NULL OR rev.lost_call_status = '')
  AND (rev.request_type = 'tripviewer' OR rev.tripviewer_schedule = 1)
GROUP BY COALESCE(NULLIF(TRIM(cr.reason), ''), '(no reason id)')
ORDER BY legs DESC
LIMIT 40;


/* 7. Division candidates for WV lost calls: company_id (ibd_companies
      has a division_id) and dispatch / response zone. */
SELECT
    rev.company_id,
    rev.dispatch_zone_id,
    rev.response_zone_id,
    COUNT(*) AS wv_lost_calls
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE UPPER(TRIM(rev.pu_state)) = 'WV'
  AND rev.lost_call_status IN ('1', '2', '3', '4')
  AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
GROUP BY rev.company_id, rev.dispatch_zone_id, rev.response_zone_id
ORDER BY wv_lost_calls DESC
LIMIT 40;


/* 8. Columns of the company and division tables, to join query 7. */
SELECT c.table_name, c.ordinal_position, c.column_name, c.column_type
FROM information_schema.columns c
WHERE c.table_schema = DATABASE()
  AND c.table_name IN ('ibd_companies', 'sched_divisions', 'menu_division')
  AND (c.column_key = 'PRI'
       OR c.column_name REGEXP 'name|division|state|company')
ORDER BY c.table_name, c.ordinal_position;
