/* =====================================================================
   BD DASHBOARD (WV) - 00c SCHEMA DISCOVERY, ROUND 3: REQUEST PORTAL
   ---------------------------------------------------------------------
   BD calls are trips that facilities request through the TraumaSoft
   request portal. This round finds:
     A. which tables hold portal requests, and how a denied request
        is recorded                                     (queries 1-3)
     B. how a dispatched trip shows that it came from the portal
                                                        (queries 4-5)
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


/* 5. How those columns are filled on dispatched trips, last 12 months,
      split into lost calls vs. the rest. */
SELECT
    rev.request_type,
    rev.source_id,
    rev.tripviewer_schedule,
    rev.tv_ack_by_dispatch,
    (rev.lost_call_status IS NOT NULL AND rev.lost_call_status <> '') AS is_lost_call,
    COUNT(*) AS legs
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
GROUP BY rev.request_type, rev.source_id, rev.tripviewer_schedule,
         rev.tv_ack_by_dispatch, is_lost_call
ORDER BY legs DESC
LIMIT 60;
