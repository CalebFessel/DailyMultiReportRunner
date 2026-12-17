/* =====================================================================
   BD DASHBOARD (WV) - 00e SCHEMA DISCOVERY, ROUND 5: BD DENIED REASONS
   ---------------------------------------------------------------------
   Round 4: only 96 BD (portal) calls in 12 months ended as lost calls,
   but 3,562 were cancelled with no lost-call status. Denied portal
   requests are probably among those cancellations. This round lists
   their cancel reasons so the lost-call reasons can be picked for
   lost_cancel_reason_ids (used for Turndown and BD Denied alike).
   Lookup text and counts only; nothing here returns patient data or
   writes to the database.
   ===================================================================== */


/* 1. Cancel reasons on cancelled calls, last 12 months: BD vs. other.
      Put the ids that mean "we could not or would not do it" (not "the
      facility or patient cancelled it") into lost_cancel_reason_ids. */
SELECT
    rev.canceled_reason_id,
    COALESCE(NULLIF(TRIM(cr.reason), ''), '(no reason id)') AS cancel_reason,
    SUM(bd.leg_id IS NOT NULL)  AS bd_cancelled,
    SUM(bd.leg_id IS NULL)      AS other_cancelled,
    SUM(bd.leg_id IS NOT NULL AND COALESCE(rev.lost_call_status, '') IN ('1','2','3','4')) AS bd_lost_calls
FROM cad_trip_legs leg
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
LEFT JOIN (SELECT DISTINCT leg_id FROM bd_trip_legs) bd
    ON bd.leg_id = leg.id
LEFT JOIN (
    SELECT cancel_reason_id, MIN(reason) AS reason
    FROM cad_trip_cancel_reason
    GROUP BY cancel_reason_id
) cr ON cr.cancel_reason_id = rev.canceled_reason_id
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0
  AND rev.trip_status = -1
GROUP BY rev.canceled_reason_id, COALESCE(NULLIF(TRIM(cr.reason), ''), '(no reason id)')
ORDER BY bd_cancelled DESC, other_cancelled DESC
LIMIT 60;


/* 2. How the BD-only fields are filled on BD legs, last 12 months.
      Counts only. */
SELECT
    COUNT(*)                                     AS bd_legs,
    SUM(TRIM(b.requested_by) <> '')              AS with_requested_by,
    SUM(b.ip_acknowledge_time IS NOT NULL)       AS with_ip_acknowledge_time,
    SUM(b.ordering_facility_payor = 1)           AS ordering_facility_payor,
    SUM(b.incapable_confirmed = 1)               AS incapable_confirmed,
    SUM(TRIM(b.broker_vehicle) <> '')            AS with_broker_vehicle,
    SUM(rev.ordering_facility_id > 0)            AS with_ordering_facility
FROM bd_trip_legs b
JOIN cad_trip_legs leg
    ON leg.id = b.leg_id
JOIN cad_trip_legs_rev rev
    ON rev.leg_id = leg.id
   AND rev.rev = leg.rev
WHERE rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
  AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
  AND rev.deleted = 0;
