"""Create one Samsara Truck Check per Traumasoft shift.

Form submissions cannot be deleted or cancelled once created -- only reassigned --
so this is deliberately conservative: it dry-runs by default, deduplicates against
what already exists, and stops at maxCreatesPerRun.
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

from .samsara import SamsaraClient
from .traumasoft import TraumasoftClient
from .truckcheck import (
    adhoc_covers_shift,
    adhoc_index,
    build_submission_payload,
    choose_template_title,
    filter_shifts,
    find_cancelled_submissions,
    index_drivers_by_traumasoft_id,
    index_vehicles_by_name,
    plan_truck_checks,
    resolve_templates,
    scoped_vehicle_ids,
    shift_fingerprint,
    submission_fingerprint,
    to_utc_rfc3339,
    within_creation_window,
)

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    ZoneInfo = None


def _local_now(tz_name: str, fallback_offset_hours: int) -> datetime:
    """Naive local 'now', to compare against Traumasoft's naive local shift times."""
    if ZoneInfo is not None:
        try:
            return datetime.now(ZoneInfo(tz_name)).replace(tzinfo=None)
        except Exception:  # noqa: BLE001 - missing tzdata
            pass
    return datetime.now(timezone(timedelta(hours=fallback_offset_hours))).replace(tzinfo=None)


class PlanHolder:
    """Minimal stand-in so the writer loop keeps one shape across date spans."""

    def __init__(self, checks):
        self.checks = checks


@dataclass
class AssignResult:
    planned: int = 0
    created: int = 0
    failed: int = 0
    already_exists: int = 0
    no_driver: int = 0
    no_vehicle: int = 0
    no_template: list[str] = field(default_factory=list)
    outside_window: int = 0
    reassigned: int = 0
    already_checked: int = 0
    archived: int = 0
    archive_blocked: int = 0
    gaps: list[str] = field(default_factory=list)
    capped: int = 0
    details: list[str] = field(default_factory=list)


def _existing_submissions(client: SamsaraClient, for_date: str, tz: str, offset: int, log):
    """Index existing assigned submissions by shift, and also by assignee.

    Keyed on the shift (template + vehicle + due time) so a crew change is seen as
    the same check and can be reassigned rather than duplicated. The assignee key is
    a fallback for submissions with no vehicle recorded.

    The window is widened by a day either side because dueAtTime is UTC while the
    date being planned is local -- an overnight shift can land on the next UTC day.
    """
    start = to_utc_rfc3339(f"{for_date}T00:00", tz, offset, add_minutes=-24 * 60)
    end = to_utc_rfc3339(f"{for_date}T23:59", tz, offset, add_minutes=24 * 60)

    index: dict[str, dict] = {}
    by_id: dict[str, dict] = {}
    raw: list[dict] = []
    count = 0
    for submission in client.get_form_submissions(start, end):
        raw.append(submission)
        assigned = submission.get("assignedTo") or {}
        due = str(submission.get("dueAtTime") or "")
        template = str((submission.get("formTemplate") or {}).get("id") or "")
        if not (assigned.get("id") and due and template):
            continue
        count += 1
        by_id[str(submission.get("id"))] = submission

        vehicle_id = str((submission.get("asset") or {}).get("id") or "")
        if vehicle_id:
            index[shift_fingerprint(template, vehicle_id, due)] = submission
        index[submission_fingerprint(template, str(assigned["id"]), due)] = submission

    log(f"Found {count} existing assigned submission(s) around {for_date}.")
    return index, by_id, raw


def assign_truck_checks(
    config: dict,
    ts_client: TraumasoftClient,
    sam_client: SamsaraClient,
    *,
    for_date: str | None = None,
    dry_run: bool = True,
    ignore_lead_time: bool = False,
    now_local: datetime | None = None,
    log=None,
) -> AssignResult:
    log = log or (lambda *a, **k: None)
    cfg = config["truckCheck"]
    tz = cfg.get("timezone", "America/New_York")
    offset = int(cfg.get("fallbackUtcOffsetHours", -5))
    mapping = cfg["templatesByVehicleType"]
    lead = cfg.get("leadTime") or {}
    use_lead = bool(lead.get("enabled")) and not ignore_lead_time and for_date is None
    result = AssignResult()

    if now_local is None:
        now_local = _local_now(tz, offset)

    shifts = ts_client.get_shifts()
    drivers = index_drivers_by_traumasoft_id(sam_client.get_drivers(active_only=False))
    vehicles = index_vehicles_by_name(sam_client.get_vehicles())

    # Cost centre comes from the employee record, so the roster is only fetched
    # when the scope actually uses it.
    cost_centre_by_user = {}
    if (cfg.get("scope") or {}).get("costCentres"):
        cost_centre_by_user = {
            str(e.get("user_id")): str(e.get("cost_center_name") or "")
            for e in ts_client.get_employees(include_disabled=True)
        }

    shifts = filter_shifts(
        shifts, scope=cfg.get("scope"), vehicle_by_name=vehicles,
        aliases=config["traumasoft"].get("vehicleNameAliases"),
        cost_centre_by_user=cost_centre_by_user, log=log,
    )

    # With a lead-time window the run is time-based, not date-based, so it covers
    # every date the window touches -- a 22:00 run reaches tomorrow's 01:00 shifts.
    ahead = float(lead.get("hoursAhead", 3))
    lookback = float(lead.get("hoursLookbackHours", lead.get("hoursLookback", 2)))
    if use_lead:
        window_start = now_local - timedelta(hours=lookback)
        window_end = now_local + timedelta(hours=ahead)
        dates = sorted({(window_start + timedelta(days=n)).strftime("%Y-%m-%d")
                        for n in range(0, (window_end.date() - window_start.date()).days + 1)})
        log(f"Lead-time window {window_start:%Y-%m-%d %H:%M} .. {window_end:%Y-%m-%d %H:%M} "
            f"local, covering {', '.join(dates)}")
    else:
        dates = [for_date or now_local.strftime("%Y-%m-%d")]
        window_start = datetime.fromisoformat(f"{dates[0]}T00:00")
        window_end = datetime.fromisoformat(f"{dates[-1]}T23:59")

    plan_checks = []
    for date_str in dates:
        plan = plan_truck_checks(
            shifts, for_date=date_str, driver_by_ts_id=drivers, vehicle_by_name=vehicles,
            aliases=config["traumasoft"].get("vehicleNameAliases"),
            cluster_hours=float(cfg.get("shiftClusterHours", 6)), log=log,
        )
        result.no_driver += len(plan.unresolved_driver)
        result.no_vehicle += len(plan.unresolved_vehicle)
        plan_checks.extend(plan.checks)

        # Samsara is the record of what was required, but only for shifts that
        # actually produced a check. A shift that produces none is invisible there,
        # and invisible in the flattering direction -- it shrinks the denominator
        # and makes compliance look better than it was. So name them here, while
        # someone can still act on it.
        for c in plan.unresolved_driver:
            result.gaps.append(f"{date_str} {c.vehicle_name} {c.shift_name}: "
                               f"Traumasoft user {c.assignee_user_id} has no linked Samsara driver")
        for c in plan.unresolved_vehicle:
            result.gaps.append(f"{date_str} {c.vehicle_name} {c.shift_name}: "
                               f"no Samsara vehicle matches that truck name")

    if use_lead:
        before = len(plan_checks)
        plan_checks = [c for c in plan_checks
                       if within_creation_window(c.start_time, now_local,
                                                 hours_ahead=ahead, hours_lookback=lookback)]
        result.outside_window = before - len(plan_checks)
        log(f"{result.outside_window} check(s) not due to be created yet.")

    plan = PlanHolder(plan_checks)
    result.planned = len(plan.checks)

    wanted = {t for entry in mapping.values() for t in entry.values()}
    templates = resolve_templates(sam_client.get_form_templates(), wanted)
    missing = sorted(wanted - set(templates))
    if missing:
        log(f"Templates named in config but not found in Samsara: {', '.join(missing)}", level="WARN")

    existing, existing_by_id, all_submissions = _existing_submissions(sam_client, dates[0], tz, offset, log)
    planned_fingerprints: set[str] = set()
    adhoc = adhoc_index(all_submissions)

    for check in plan.checks:
        if not check.samsara_driver_id:
            continue  # already counted as unresolved

        title = choose_template_title(check.vehicle_name, check.district, mapping)
        template = templates.get(title) if title else None
        if template is None:
            label = f"{check.vehicle_name} ({check.district}) -> {title or 'no mapping'}"
            if label not in result.no_template:
                result.no_template.append(label)
            continue

        check.template_title = template.title
        check.due_at = to_utc_rfc3339(
            check.start_time, tz, offset, add_minutes=int(cfg.get("dueMinutesAfterShiftStart", 60))
        )

        by_shift = shift_fingerprint(template.id, check.samsara_vehicle_id, check.due_at)
        planned_fingerprints.add(by_shift)

        # The crew may already have run this check themselves. One rig, one check
        # per shift -- assigning a second one is duplicate work, and leaving it
        # unstarted would read as non-compliance for a rig that was inspected.
        start_utc = datetime.fromisoformat(
            to_utc_rfc3339(check.start_time, tz, offset).replace("Z", "+00:00"))
        end_utc = start_utc + timedelta(hours=24)
        if check.end_time:
            try:
                end_utc = datetime.fromisoformat(
                    to_utc_rfc3339(check.end_time, tz, offset).replace("Z", "+00:00"))
                if end_utc < start_utc:
                    end_utc += timedelta(days=1)
            except ValueError:
                pass
        if adhoc_covers_shift(adhoc, template.id, check.samsara_vehicle_id, start_utc, end_utc):
            result.already_checked += 1
            log(f"  {check.vehicle_name:<9} {check.shift_name[:24]:<24} "
                f"already checked by the crew -- no assignment needed")
            continue
        by_person = submission_fingerprint(template.id, check.samsara_driver_id, check.due_at)
        found = existing.get(by_shift) or existing.get(by_person)

        if found is not None:
            current_driver = str((found.get("assignedTo") or {}).get("id") or "")
            status = str(found.get("status") or "")

            if current_driver == check.samsara_driver_id:
                result.already_exists += 1
                continue

            # The crew changed. Only an untouched check may be moved; if the previous
            # assignee has started or finished it, that work stands.
            if status != "notStarted":
                result.already_exists += 1
                log(f"  {check.vehicle_name}: crew changed but the existing check is "
                    f"'{status}' -- leaving it with the original assignee.", level="WARN")
                continue

            log(f"  REASSIGN {check.vehicle_name:<9} {check.shift_name[:24]:<24} "
                f"-> {check.samsara_driver_name}")
            if dry_run:
                result.reassigned += 1
                continue
            try:
                sam_client.reassign_form_submission(str(found["id"]), check.samsara_driver_id)
                result.reassigned += 1
                found["assignedTo"] = {"id": check.samsara_driver_id, "type": "driver"}
            except Exception as exc:  # noqa: BLE001
                result.failed += 1
                log(f"  FAILED to reassign {check.vehicle_name}: {exc}", level="ERROR")
            time.sleep(0.2)
            continue

        if result.created >= int(cfg.get("maxCreatesPerRun", 250)):
            result.capped += 1
            continue

        body = build_submission_payload(
            check, template, due_at=check.due_at,
            prefill_vehicle=bool(cfg.get("prefillVehicle", True)),
        )

        line = (f"{check.vehicle_name:<9} {check.shift_name[:24]:<24} "
                f"{check.samsara_driver_name[:22]:<22} {template.title[:28]:<28} due {check.due_at[:16]}")
        result.details.append(line)
        log("  " + line)

        if dry_run:
            result.created += 1
            existing[by_shift] = {"id": "dry-run", "assignedTo": {"id": check.samsara_driver_id},
                                  "status": "notStarted"}
            continue

        try:
            created = sam_client.create_form_submission(body)
            result.created += 1
            existing[by_shift] = {"id": created.get("id", ""),
                                  "assignedTo": {"id": check.samsara_driver_id},
                                  "status": "notStarted"}
        except Exception as exc:  # noqa: BLE001 - one bad shift must not stop the run
            result.failed += 1
            log(f"  FAILED {check.vehicle_name} / {check.samsara_driver_name}: {exc}", level="ERROR")

        time.sleep(0.2)

    # --- Cancelled shifts -------------------------------------------------
    # Runs last, so planned_fingerprints is complete. A shift that has vanished
    # from Traumasoft leaves its check sitting on the pending list forever, which
    # is exactly the noise this whole job exists to remove.
    cancel_cfg = cfg.get("cancellation") or {}
    if cancel_cfg.get("enabled"):
        due_shift = timedelta(minutes=int(cfg.get("dueMinutesAfterShiftStart", 60)))
        roster = scoped_vehicle_ids(shifts, vehicles, config["traumasoft"].get("vehicleNameAliases"))

        def _utc(local_dt):
            return datetime.fromisoformat(
                to_utc_rfc3339(local_dt.strftime("%Y-%m-%dT%H:%M"), tz, offset).replace("Z", "+00:00"))

        stale = find_cancelled_submissions(
            list(existing_by_id.values()),
            planned_fingerprints=planned_fingerprints,
            managed_template_ids={t.id for t in templates.values()},
            known_vehicle_ids=roster,
            window_start=_utc(window_start) + due_shift,
            window_end=_utc(window_end) + due_shift,
        )

        cap = int(cancel_cfg.get("maxArchivesPerRun", 10))
        if len(stale) > cap:
            # More than a handful usually means the schedule came back thin, not
            # that a dozen shifts were cancelled at once. Refuse and let a human look.
            result.archive_blocked = len(stale)
            log(f"{len(stale)} check(s) look cancelled, above maxArchivesPerRun={cap}. "
                f"Archiving nothing this run -- check that Traumasoft returned a full "
                f"schedule before raising the cap.", level="WARN")
            stale = []

        for submission in stale:
            veh_id = str((submission.get("asset") or {}).get("id") or "")
            name = next((v.get("name", veh_id) for v in vehicles.values()
                         if str(v["id"]) == veh_id), veh_id)
            log(f"  ARCHIVE {name} due {str(submission.get('dueAtTime'))[:16]} "
                f"-- no matching shift on the schedule")
            if dry_run:
                result.archived += 1
                continue
            try:
                sam_client.archive_form_submission(str(submission["id"]))
                result.archived += 1
            except Exception as exc:  # noqa: BLE001
                result.failed += 1
                log(f"  FAILED to archive {name}: {exc}", level="ERROR")
            time.sleep(0.2)

    if result.gaps:
        log(f"{len(result.gaps)} shift(s) will have NO check at all. Samsara cannot show "
            f"these -- they need fixing today, not at month end:", level="WARN")
        for line in result.gaps:
            log(f"  GAP {line}", level="WARN")

    verb = "would create" if dry_run else "created"
    log(f"{', '.join(dates)}: planned {result.planned}, {verb} {result.created}, "
        f"reassigned {result.reassigned}, archived {result.archived}, "
        f"crew already checked {result.already_checked}, "
        f"already existed {result.already_exists}, "
        f"failed {result.failed}, no linked driver {result.no_driver}, capped {result.capped}")
    return result
