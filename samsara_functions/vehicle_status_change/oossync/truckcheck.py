"""Plan one Truck Check per shift from the Traumasoft schedule.

A shift is keyed by (date, vehicle, shift_name). That separates a truck's day and
night crews -- which is the point, since each shift needs its own check -- while
keeping a staggered start on the same run together as one shift. Verified against
the live tenant: shift_name alone is NOT unique (A-119 and A-123 both ran
OH-A-CIN-(19)-19-08 on the same day), so the vehicle has to be part of the key.

Assignee: the crew member whose license_level says Driver. About 16% of shifts have
no such person -- crews staffed entirely by NEMT/EMT levels -- so those fall back to
the earliest shift start, then the lowest user_id so the choice is stable across runs.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from typing import Any

from .traumasoft import normalize_vehicle_name

try:  # Python 3.9+, present in the Functions runtime
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    ZoneInfo = None  # type: ignore[assignment]


def to_utc_rfc3339(local_time: str, tz_name: str, fallback_offset_hours: int, add_minutes: int = 0) -> str:
    """Convert a Traumasoft local timestamp to the RFC 3339 UTC Samsara expects.

    Traumasoft emits naive local times like '2026-08-20T07:00'. If the tz database
    is unavailable, fall back to a fixed offset -- wrong by an hour across a DST
    boundary, but never a crash, and the config makes the assumption explicit.
    """
    stamp = str(local_time).strip()
    if len(stamp) == 16:  # 'YYYY-MM-DDTHH:MM'
        stamp += ":00"
    naive = datetime.fromisoformat(stamp)

    if ZoneInfo is not None:
        try:
            aware = naive.replace(tzinfo=ZoneInfo(tz_name))
        except Exception:  # noqa: BLE001 - missing tzdata
            aware = naive.replace(tzinfo=timezone(timedelta(hours=fallback_offset_hours)))
    else:  # pragma: no cover
        aware = naive.replace(tzinfo=timezone(timedelta(hours=fallback_offset_hours)))

    utc = (aware + timedelta(minutes=add_minutes)).astimezone(timezone.utc)
    return utc.strftime("%Y-%m-%dT%H:%M:%S.000Z")


@dataclass
class ShiftCheck:
    date: str
    vehicle_name: str
    shift_name: str
    start_time: str
    end_time: str
    assignee_user_id: str
    assignee_reason: str
    district: str = ""
    crew_user_ids: list[str] = field(default_factory=list)
    samsara_driver_id: str = ""
    samsara_driver_name: str = ""
    samsara_vehicle_id: str = ""
    template_title: str = ""
    due_at: str = ""

    @property
    def key(self) -> str:
        """Stable identity for this shift's check, used to avoid duplicates."""
        return f"{self.date}|{self.vehicle_name}|{self.shift_name}"

    @property
    def assignable(self) -> bool:
        return bool(self.samsara_driver_id)


@dataclass
class PlanResult:
    checks: list[ShiftCheck] = field(default_factory=list)
    skipped_no_vehicle: int = 0
    skipped_deleted: int = 0
    unresolved_driver: list[ShiftCheck] = field(default_factory=list)
    unresolved_vehicle: list[ShiftCheck] = field(default_factory=list)

    @property
    def assignable(self) -> list[ShiftCheck]:
        return [c for c in self.checks if c.assignable]


def vehicle_has_tag(vehicle: dict | None, wanted: list[str]) -> bool:
    """Tag match, trimmed and case-insensitive.

    The Cincinnati tag is stored as 'Cincinnati ' with a trailing space, so exact
    comparison silently matches nothing.
    """
    if not vehicle:
        return False
    names = {str(t.get("name") or "").strip().lower() for t in (vehicle.get("tags") or [])}
    return any(str(w).strip().lower() in names for w in wanted)


def shift_matches_location(row: dict, tokens: list[str]) -> bool:
    """Location token appears in the Traumasoft shift name, e.g. OH-A-CIN-(19)-19-08."""
    name = str(row.get("shift_name") or "").upper()
    return any(str(t).strip().upper() in name for t in tokens)


def filter_shifts(
    shifts: list[dict],
    *,
    scope: dict | None,
    vehicle_by_name: dict[str, dict],
    aliases: dict[str, str] | None = None,
    cost_centre_by_user: dict[str, str] | None = None,
    log=None,
) -> list[dict]:
    """Narrow the schedule to the operation currently in scope.

    costCentres is the preferred signal: it is the same value Traumasoft shows in
    its Cost Center column, maintained by HR rather than by a shift-naming
    convention. Verified equal to CIN name-matching on every shift across four days.
    samsaraVehicleTags and shiftNameContains remain available as cross-checks.
    """
    log = log or (lambda *a, **k: None)
    if not scope or not scope.get("enabled"):
        return shifts

    centres = [str(c).strip().lower() for c in (scope.get("costCentres") or [])]
    tags = list(scope.get("samsaraVehicleTags") or [])
    tokens = list(scope.get("shiftNameContains") or [])
    if not centres and not tags and not tokens:
        return shifts

    # "all" requires every configured signal; "any" accepts one. "all" is stricter
    # and keeps a Cincinnati-tagged truck out of scope when it runs someone else's
    # shift -- A-104 is tagged Cincinnati but works Columbus runs.
    mode = str(scope.get("matchMode", "all")).lower()

    kept = []
    for row in shifts:
        vehicle = vehicle_by_name.get(normalize_vehicle_name(row.get("vehicle_name"), aliases))
        signals = []
        if centres:
            centre = str((cost_centre_by_user or {}).get(str(row.get("user_id")), "")).strip().lower()
            signals.append(centre in centres)
        if tags:
            signals.append(vehicle_has_tag(vehicle, tags))
        if tokens:
            signals.append(shift_matches_location(row, tokens))
        if (all(signals) if mode == "all" else any(signals)):
            kept.append(row)

    log(f"Scope filter kept {len(kept)} of {len(shifts)} shift(s) "
        f"(mode={mode}, costCentres={scope.get('costCentres') or 'none'}, "
        f"tags={tags or 'none'}, shiftName={tokens or 'none'}).")
    return kept


def within_creation_window(
    start_time: str, now_local: datetime, *, hours_ahead: float, hours_lookback: float
) -> bool:
    """Should this shift's check be created yet?

    Creating a whole day at once leaves a night crew staring at a form from breakfast
    and makes the pending list look far worse than reality. Instead the job runs
    often and only creates checks for shifts starting soon. The lookback lets a
    missed run catch up; dedupe stops that becoming duplicates.
    """
    try:
        start = datetime.fromisoformat(str(start_time))
    except ValueError:
        return True
    return (now_local - timedelta(hours=hours_lookback)) <= start <= (now_local + timedelta(hours=hours_ahead))


def _is_driver(row: dict) -> bool:
    return "driver" in str(row.get("license_level") or "").lower()


def _sort_key(row: dict) -> tuple:
    # Earliest start wins; user_id breaks ties so repeated runs pick the same person.
    return (str(row.get("start_time") or ""), str(row.get("user_id") or ""))


def choose_assignee(crew: list[dict]) -> tuple[str, str]:
    """Return (user_id, reason) for the crew member who should get the check."""
    drivers = [c for c in crew if _is_driver(c)]
    if drivers:
        chosen = sorted(drivers, key=_sort_key)[0]
        reason = "driver-licensed" if len(drivers) == 1 else f"driver-licensed ({len(drivers)} on shift, earliest start)"
        return str(chosen.get("user_id")), reason

    chosen = sorted(crew, key=_sort_key)[0]
    return str(chosen.get("user_id")), "no driver-licensed crew; earliest start"


def plan_truck_checks(
    shifts: list[dict],
    *,
    for_date: str,
    driver_by_ts_id: dict[str, dict],
    vehicle_by_name: dict[str, dict],
    aliases: dict[str, str] | None = None,
    cluster_hours: float = 6,
    log=None,
) -> PlanResult:
    """Group a day's shifts and pick one assignee per shift.

    driver_by_ts_id maps a Traumasoft user_id to a Samsara driver, via the
    traumasoftUserId external id written by the backfill.
    vehicle_by_name maps a Samsara vehicle name to the vehicle.
    """
    log = log or (lambda *a, **k: None)
    result = PlanResult()

    # Group by truck and shift name first, then cluster crew whose start times are
    # close together. One rig on one run is one check, even when the crew stagger
    # their starts across midnight -- OH-A-CIN-(19)-19-08 had one member on at 23:00
    # and their partner at 00:00 the next calendar day. Keying on the calendar date
    # would split that into two checks for the same truck.
    by_run: dict[tuple[str, str], list[dict]] = {}
    for row in shifts:
        if row.get("deleted"):
            result.skipped_deleted += 1
            continue

        vehicle = normalize_vehicle_name(row.get("vehicle_name"), aliases)
        if not vehicle:
            # Either an office shift, or a truck not assigned yet. Traumasoft will
            # not attach a vehicle while the previous shift still holds it, so these
            # fill in closer to the start; a later run picks them up.
            result.skipped_no_vehicle += 1
            continue

        by_run.setdefault((vehicle, str(row.get("shift_name") or "")), []).append(row)

    groups: dict[tuple[str, str, str], list[dict]] = {}
    for (vehicle, shift_name), rows in by_run.items():
        rows.sort(key=lambda r: str(r.get("start_time") or ""))
        cluster: list[dict] = []
        anchor: datetime | None = None

        for row in rows:
            try:
                start = datetime.fromisoformat(str(row.get("start_time")))
            except ValueError:
                continue

            if anchor is not None and (start - anchor) > timedelta(hours=cluster_hours):
                key = (cluster[0]["_date"], vehicle, shift_name)
                groups[key] = cluster
                cluster, anchor = [], None

            if anchor is None:
                anchor = start
                row = {**row, "_date": start.strftime("%Y-%m-%d")}
            else:
                row = {**row, "_date": cluster[0]["_date"]}
            cluster.append(row)

        if cluster:
            groups[(cluster[0]["_date"], vehicle, shift_name)] = cluster

    groups = {k: v for k, v in groups.items() if k[0] == for_date}

    for (date, vehicle, shift_name), crew in sorted(groups.items()):
        user_id, reason = choose_assignee(crew)
        starts = sorted(str(c.get("start_time") or "") for c in crew)
        ends = sorted(str(c.get("end_time") or "") for c in crew)

        districts = {str(c.get("district") or "") for c in crew if c.get("district")}

        check = ShiftCheck(
            date=date,
            vehicle_name=vehicle,
            shift_name=shift_name,
            start_time=starts[0],
            end_time=ends[-1] if ends else "",
            assignee_user_id=user_id,
            assignee_reason=reason,
            district=sorted(districts)[0] if districts else "",
            crew_user_ids=[str(c.get("user_id")) for c in crew],
        )

        driver = driver_by_ts_id.get(user_id)
        if driver:
            check.samsara_driver_id = str(driver["id"])
            check.samsara_driver_name = str(driver.get("name", ""))
        else:
            result.unresolved_driver.append(check)

        vehicle_record = vehicle_by_name.get(vehicle)
        if vehicle_record:
            check.samsara_vehicle_id = str(vehicle_record["id"])
        else:
            result.unresolved_vehicle.append(check)

        result.checks.append(check)

    log(
        f"{for_date}: {len(result.checks)} shift(s) with a vehicle -> "
        f"{len(result.assignable)} assignable, "
        f"{len(result.unresolved_driver)} without a linked Samsara driver, "
        f"{len(result.unresolved_vehicle)} without a matching Samsara vehicle."
    )
    return result


def index_drivers_by_traumasoft_id(drivers: list[dict], key: str = "traumasoftUserId") -> dict[str, dict]:
    """Index Samsara drivers by the external id the backfill wrote."""
    index: dict[str, dict] = {}
    for driver in drivers:
        external = driver.get("externalIds") or {}
        value = external.get(key)
        if value:
            index[str(value)] = driver
    return index


def index_vehicles_by_name(vehicles: list[dict]) -> dict[str, dict]:
    index: dict[str, dict] = {}
    for vehicle in vehicles:
        name = str(vehicle.get("name") or "").strip()
        if name and name not in index:
            index[name] = vehicle
    return index


@dataclass
class Template:
    """A resolved form template: current revision plus its vehicle field."""
    id: str
    revision_id: str
    title: str
    asset_field_id: str = ""


def resolve_templates(raw_templates: list[dict], wanted_titles: set[str]) -> dict[str, Template]:
    """Index templates by title, capturing the current revisionId.

    The revision changes whenever someone edits the template, so it is read fresh
    every run rather than pinned in config. The first field of type `asset` is the
    vehicle picker; pre-filling it also auto-fills License Plate, VIN and Odometer,
    which the template marks with autofillFromId.
    """
    found: dict[str, Template] = {}
    for raw in raw_templates:
        title = str(raw.get("title") or "")
        if title not in wanted_titles:
            continue
        asset_field = ""
        for field in raw.get("fields") or []:
            if str(field.get("type")) == "asset":
                asset_field = str(field.get("id"))
                break
        found[title] = Template(
            id=str(raw.get("id")),
            revision_id=str(raw.get("revisionId") or ""),
            title=title,
            asset_field_id=asset_field,
        )
    return found


def vehicle_type_code(vehicle_name: str) -> str:
    """Leading letters of the unit number identify the vehicle type.

    Verified against the fleet: every M- carries Unit Type "Secure Car" and every
    WC- carries "Wheelchair"; A- is the ambulance/truck fleet.
    """
    prefix = ""
    for char in str(vehicle_name or "").strip():
        if char.isalpha():
            prefix += char
        else:
            break
    return prefix.upper()


def choose_template_title(vehicle_name: str, district: str, mapping: dict) -> str | None:
    """Pick the template title for a shift, by vehicle type then region."""
    entry = mapping.get(vehicle_type_code(vehicle_name))
    if not entry:
        return None
    region = str(district or "").strip().upper()
    return entry.get(region) or entry.get("default")


def build_submission_payload(
    check: ShiftCheck,
    template: Template,
    *,
    due_at: str,
    prefill_vehicle: bool = True,
) -> dict[str, Any]:
    """Body for POST /form-submissions.

    Samsara forms assign to a driver or a route stop -- never to a vehicle -- so the
    truck is conveyed by pre-filling the asset field instead.
    """
    body: dict[str, Any] = {
        "formTemplate": {"id": template.id, "revisionId": template.revision_id},
        "status": "notStarted",
        "assignedTo": {"id": check.samsara_driver_id, "type": "driver"},
        "dueAtTime": due_at,
    }

    if prefill_vehicle and template.asset_field_id and check.samsara_vehicle_id:
        body["fields"] = [{
            "id": template.asset_field_id,
            "type": "asset",
            "assetValue": {"asset": {"id": check.samsara_vehicle_id}},
        }]

    return body


def canonical_time(value: str) -> str:
    """Normalise an RFC 3339 timestamp so two spellings of one instant compare equal.

    We send '2026-08-22T17:00:00.000Z'; Samsara stores and returns
    '2026-08-22T17:00:00Z'. Comparing the raw strings makes dedupe miss every time,
    which would duplicate every check on every run.
    """
    stamp = str(value or "").strip()
    if not stamp:
        return ""
    try:
        parsed = datetime.fromisoformat(stamp.replace("Z", "+00:00"))
    except ValueError:
        return stamp
    return parsed.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def shift_fingerprint(template_id: str, vehicle_id: str, due_at: str) -> str:
    """Identity of the CHECK FOR A SHIFT, independent of who is assigned.

    Keyed on the truck rather than the person so a crew change is recognised as the
    same shift. Without this, replacing Alice with Bob creates a second check and
    leaves Alice's orphaned -- notStarted forever, on someone who is not working.

    Relies on the vehicle being pre-filled at creation; submissions carry `asset`
    even while notStarted.
    """
    return f"{template_id}|veh:{vehicle_id}|{canonical_time(due_at)}"


def submission_fingerprint(template_id: str, driver_id: str, due_at: str) -> str:
    """Fallback identity keyed on the assignee.

    Used when a submission has no asset recorded, which happens if the vehicle was
    not pre-filled.
    """
    return f"{template_id}|{driver_id}|{canonical_time(due_at)}"


def scoped_vehicle_ids(
    shifts: list[dict],
    vehicle_by_name: dict[str, dict],
    aliases: dict[str, str] | None = None,
) -> set[str]:
    """Samsara vehicle ids for every truck appearing in the scoped schedule.

    This is the roster the cancellation scan is allowed to touch. Deriving it from
    the schedule rather than from config means the scan fails closed: if Traumasoft
    returns nothing, the set is empty and nothing can be archived.
    """
    ids: set[str] = set()
    for row in shifts:
        name = normalize_vehicle_name(row.get("vehicle_name"), aliases)
        vehicle = vehicle_by_name.get(name) if name else None
        if vehicle:
            ids.add(str(vehicle["id"]))
    return ids


def find_cancelled_submissions(
    submissions: list[dict],
    *,
    planned_fingerprints: set[str],
    managed_template_ids: set[str],
    known_vehicle_ids: set[str],
    window_start: datetime,
    window_end: datetime,
) -> list[dict]:
    """Checks that exist for shifts no longer on the schedule.

    Every condition below is a guard against archiving something we did not create,
    because archiving the wrong check hides real work from management:

    * `notStarted` only -- started or completed work is never touched.
    * A template this job manages.
    * A truck on the scoped roster. An empty roster archives nothing, so a
      Traumasoft outage cannot cascade into mass archiving.
    * A due time inside the window this run actually planned. Outside it we have no
      opinion, and Traumasoft's schedule is forward-only, so anything in the past
      looks "cancelled" merely because it has scrolled off.
    * No matching planned shift.
    """
    if not known_vehicle_ids or not managed_template_ids:
        return []

    out: list[dict] = []
    for submission in submissions:
        if str(submission.get("status") or "") != "notStarted":
            continue

        template_id = str((submission.get("formTemplate") or {}).get("id") or "")
        if template_id not in managed_template_ids:
            continue

        vehicle_id = str((submission.get("asset") or {}).get("id") or "")
        if vehicle_id not in known_vehicle_ids:
            continue

        due = str(submission.get("dueAtTime") or "")
        try:
            due_dt = datetime.fromisoformat(canonical_time(due).replace("Z", "+00:00"))
        except ValueError:
            continue
        if not (window_start <= due_dt <= window_end):
            continue

        if shift_fingerprint(template_id, vehicle_id, due) in planned_fingerprints:
            continue

        out.append(submission)

    return out


def adhoc_index(submissions: list[dict]) -> dict[tuple[str, str], list[datetime]]:
    """Crew-initiated submissions, keyed by (template, truck).

    Crews open the check themselves rather than waiting to be assigned -- 201 of 209
    submissions in the week to 2026-08-24 were self-started. Those carry no
    dueAtTime, so the shift fingerprint can never match them and every assigned
    check would duplicate work the crew had already done.
    """
    out: dict[tuple[str, str], list[datetime]] = {}
    for s in submissions:
        if s.get("dueAtTime"):
            continue                      # assigned; handled by the fingerprint path
        template = str((s.get("formTemplate") or {}).get("id") or "")
        vehicle = str((s.get("asset") or {}).get("id") or "")
        stamp = str(s.get("submittedAtTime") or s.get("createdAtTime") or "")
        if not (template and vehicle and stamp):
            continue
        try:
            when = datetime.fromisoformat(canonical_time(stamp).replace("Z", "+00:00"))
        except ValueError:
            continue
        if when.year < 2000:              # unsubmitted rows carry the epoch
            when = None
            created = str(s.get("createdAtTime") or "")
            try:
                when = datetime.fromisoformat(canonical_time(created).replace("Z", "+00:00"))
            except ValueError:
                continue
        out.setdefault((template, vehicle), []).append(when)
    return out


def adhoc_covers_shift(
    index: dict[tuple[str, str], list[datetime]],
    template_id: str,
    vehicle_id: str,
    start_utc: datetime,
    end_utc: datetime,
    grace_hours: float = 1.0,
) -> bool:
    """Has this rig already been checked for this shift, without being assigned?

    The grace window allows a crew who checks just before clocking on -- observed at
    six minutes early -- while the shift end stops a later shift's check counting
    for this one.
    """
    for when in index.get((template_id, vehicle_id), []):
        if (start_utc - timedelta(hours=grace_hours)) <= when <= end_utc:
            return True
    return False
