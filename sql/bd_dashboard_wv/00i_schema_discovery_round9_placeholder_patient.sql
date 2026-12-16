/* =====================================================================
   BD DASHBOARD (WV) - 00i SCHEMA DISCOVERY, ROUND 9: PLACEHOLDER PATIENTS
   ---------------------------------------------------------------------
   Business rule (2026-12-16): a turndown is not a lost call if we
   completed a later call for the same patient on the same day.
   Round 8 query 2 showed one patient record on calls from four different
   hospitals (327754, 343569, 353579, 353581, 363569, 363570). That looks
   like a placeholder used when no patient is entered. A placeholder would
   link unrelated calls, so its id must go in placeholder_patient_ids in
   reports 01-04.
   This query lists the patient ids with calls from the most different
   ordering facilities in the last 12 months. holds_round8_calls = 1 marks
   the record behind the round 8 calls. Copy every id that is clearly a
   placeholder (many facilities, many calls a day) into
   placeholder_patient_ids, comma-separated, no spaces.
   Patient ids and counts only. Nothing here writes to the database.
   ===================================================================== */

WITH call_days AS (
    SELECT
        t.patient_id,
        t.call_id,
        MIN(DATE(rev.pickup_time))          AS call_date,
        MIN(NULLIF(rev.ordering_facility_id, 0)) AS ordering_facility_id
    FROM cad_trip_legs leg
    JOIN cad_trip_legs_rev rev
        ON rev.leg_id = leg.id
       AND rev.rev = leg.rev
    JOIN cad_trips t
        ON t.id = leg.trip_id
    WHERE rev.deleted = 0
      AND t.call_id > 0
      AND rev.pickup_time >= CURDATE() - INTERVAL 12 MONTH
      AND rev.pickup_time <  CURDATE() + INTERVAL 1 DAY
    GROUP BY t.patient_id, t.call_id
),
per_day AS (
    SELECT cd.patient_id, cd.call_date, COUNT(*) AS calls_that_day
    FROM call_days cd
    GROUP BY cd.patient_id, cd.call_date
)
SELECT
    cd.patient_id,
    COUNT(*)                                  AS calls,
    COUNT(DISTINCT cd.call_date)              AS days_with_calls,
    COUNT(DISTINCT cd.ordering_facility_id)   AS ordering_facilities,
    MAX(pd.calls_that_day)                    AS max_calls_one_day,
    MAX(cd.call_id IN (327754, 343569, 353579, 353581, 363569, 363570)) AS holds_round8_calls
FROM call_days cd
JOIN per_day pd
    ON pd.patient_id <=> cd.patient_id
   AND pd.call_date = cd.call_date
GROUP BY cd.patient_id
ORDER BY ordering_facilities DESC, calls DESC
LIMIT 15;
