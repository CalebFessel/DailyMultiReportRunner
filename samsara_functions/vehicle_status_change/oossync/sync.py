"""Reconciliation and orchestration."""

from __future__ import annotations

import json
import os
import time
from dataclasses import dataclass, field
from pathlib import Path

from .samsara import WRITERS, SamsaraClient, report_asset_status_drift, write_in_service_tag
from .traumasoft import TraumasoftClient, normalize_vin


class SafetyGuardTripped(RuntimeError):
    """Raised when the plan looks like a bad fetch rather than a real fleet change."""


@dataclass
class Match:
    vin: str
    unit: str
    traumasoft_status: str
    is_out_of_service: bool
    samsara_id: str
    samsara_name: str
    samsara_vehicle: dict


@dataclass
class Plan:
    matched: list[Match] = field(default_factory=list)
    unmatched: list = field(default_factory=list)

    @property
    def oos_list(self) -> list[Match]:
        return [m for m in self.matched if m.is_out_of_service]

    @property
    def in_service_list(self) -> list[Match]:
        return [m for m in self.matched if not m.is_out_of_service]


def load_config(path: str | os.PathLike | None = None) -> dict:
    """Load config.json from the bundle.

    SamsaraFunctionCodePath points at the unpacked bundle at runtime; fall back to
    the directory above this package for local test runs.
    """
    if path is None:
        code_path = os.environ.get("SamsaraFunctionCodePath")
        root = Path(code_path) if code_path else Path(__file__).resolve().parent.parent
        path = root / "config.json"

    with open(path, "r", encoding="utf-8-sig") as handle:
        config = json.load(handle)

    if "REPLACE-ME" in config["traumasoft"]["baseUrl"]:
        raise ValueError("config.json still has the placeholder Traumasoft baseUrl.")
    if config["samsara"]["writeMode"] not in WRITERS:
        raise ValueError(
            f"samsara.writeMode must be one of {sorted(WRITERS)}; "
            f"found '{config['samsara']['writeMode']}'"
        )
    return config


def build_vin_index(samsara_vehicles: list[dict], config: dict, log) -> dict[str, dict]:
    """Map normalized VIN -> Samsara vehicle.

    Samsara allows duplicate VINs across records; keep the first and warn, because
    silently picking one would make the sync non-deterministic.
    """
    normalize = bool(config["sync"].get("normalizeVin", True))
    index: dict[str, dict] = {}
    duplicates: list[str] = []
    no_vin = 0

    for vehicle in samsara_vehicles:
        vin = normalize_vin(vehicle.get("vin"), normalize)
        if not vin:
            no_vin += 1
            continue
        if vin in index:
            duplicates.append(f"{vin} ({index[vin].get('name')} / {vehicle.get('name')})")
            continue
        index[vin] = vehicle

    if no_vin:
        log(f"{no_vin} Samsara vehicle(s) have no VIN and cannot be matched.", level="WARN")
    if duplicates:
        log("Duplicate VINs in Samsara; kept the first record for each: "
            + ", ".join(duplicates[:10]), level="WARN")
    return index


def build_plan(ts_vehicles, vin_index: dict[str, dict]) -> Plan:
    plan = Plan()
    for vehicle in ts_vehicles:
        found = vin_index.get(vehicle.vin)
        if found is None:
            plan.unmatched.append(vehicle)
            continue
        plan.matched.append(
            Match(
                vin=vehicle.vin,
                unit=vehicle.unit,
                traumasoft_status=vehicle.status,
                is_out_of_service=vehicle.is_out_of_service,
                samsara_id=str(found["id"]),
                samsara_name=str(found.get("name", "")),
                samsara_vehicle=found,
            )
        )
    return plan


def check_safety_guards(plan: Plan, config: dict, traumasoft_count: int, log) -> None:
    """Refuse to write when the plan suggests a bad fetch, not a real fleet change.

    Without these, one truncated Traumasoft response could clear OOS fleet-wide.
    """
    sync = config["sync"]
    problems: list[str] = []

    if len(plan.unmatched) > sync["maxUnmatchedBeforeAbort"]:
        problems.append(
            f"{len(plan.unmatched)} Traumasoft vehicle(s) could not be matched to Samsara by VIN, "
            f"exceeding maxUnmatchedBeforeAbort ({sync['maxUnmatchedBeforeAbort']}). "
            f"This usually means a VIN field mapping problem."
        )

    if plan.matched:
        pct = round(len(plan.oos_list) / len(plan.matched) * 100, 1)
        if pct > sync["maxOosPercentBeforeAbort"]:
            problems.append(
                f"{pct}% of matched vehicles are out of service, exceeding "
                f"maxOosPercentBeforeAbort ({sync['maxOosPercentBeforeAbort']}%). "
                f"This usually means a status mapping problem."
            )

    if traumasoft_count == 0:
        problems.append("Traumasoft returned zero usable vehicles; refusing to clear OOS fleet-wide.")

    for problem in problems:
        log(f"SAFETY GUARD: {problem}", level="ERROR")
    if problems:
        raise SafetyGuardTripped("; ".join(problems))


def run_sync(config: dict, secrets: dict, log, dry_run: bool = False,
             samsara_base_url: str | None = None, sleep=time.sleep) -> dict:
    """Full sync. Returns a summary dict suitable for the Function result."""
    started = time.time()

    def need(name: str) -> str:
        value = secrets.get(name)
        if not value:
            raise ValueError(f"Secret '{name}' is not configured on this Function.")
        return value

    log(f"Traumasoft -> Samsara OOS sync starting. "
        f"Mode={config['samsara']['writeMode']} DryRun={dry_run}")

    ts_client = TraumasoftClient(
        config, need("TRAUMASOFT_API_KEY"), need("TRAUMASOFT_API_SECRET"), log=log, sleep=sleep
    )
    ingest = ts_client.get_vehicles()

    sam_client = SamsaraClient(
        config, need("SAMSARA_API_TOKEN"), base_url=samsara_base_url, log=log, sleep=sleep
    )
    samsara_vehicles = sam_client.get_vehicles()

    vin_index = build_vin_index(samsara_vehicles, config, log)
    plan = build_plan(ingest.vehicles, vin_index)

    log(f"Matched {len(plan.matched)} of {len(ingest.vehicles)} Traumasoft vehicle(s) to Samsara by VIN.")
    log(f"Out of service: {len(plan.oos_list)}   In service: {len(plan.in_service_list)}   "
        f"Unmatched: {len(plan.unmatched)}")

    for vehicle in plan.unmatched:
        log(f'  Unmatched: unit "{vehicle.unit}" VIN {vehicle.vin} status "{vehicle.status}" '
            f"-- no Samsara vehicle with this VIN.",
            level="WARN" if vehicle.is_out_of_service else "DEBUG")

    check_safety_guards(plan, config, len(ingest.vehicles), log)

    log(f"Applying changes via {config['samsara']['writeMode']} mode...")
    writer = WRITERS[config["samsara"]["writeMode"]]
    result = writer(plan, config, sam_client, dry_run, log)

    # Optional second write, independent of writeMode: the In Service tag that alerts scope to.
    if config["samsara"].get("inServiceTagName"):
        log(f"Maintaining In Service tag '{config['samsara']['inServiceTagName']}'...")
        tag_result = write_in_service_tag(plan, config, sam_client, dry_run, log)
        result = {k: result.get(k, 0) + tag_result.get(k, 0) for k in ("changed", "failed", "skipped")}

    # In Attribute/Tag modes, show what the maintenance asset status says so the
    # switch to AssetStatus mode can be judged from the logs first.
    drift = {"available": False}
    if config["samsara"]["writeMode"] != "AssetStatus" and (config["samsara"].get("assetStatus") or {}).get("reportDrift", True):
        drift = report_asset_status_drift(plan, config, sam_client, log)

    elapsed = round(time.time() - started, 1)
    log(f"{'DRY RUN' if dry_run else 'Sync'} complete in {elapsed}s. "
        f"Applied {result['changed']} change(s), {result['failed']} failure(s).")

    return {
        "dryRun": dry_run,
        "writeMode": config["samsara"]["writeMode"],
        "traumasoftRows": ingest.total_rows,
        "traumasoftUsable": len(ingest.vehicles),
        "samsaraVehicles": len(samsara_vehicles),
        "matched": len(plan.matched),
        "unmatched": len(plan.unmatched),
        "outOfService": len(plan.oos_list),
        "inService": len(plan.in_service_list),
        "changed": result["changed"],
        "failed": result["failed"],
        "skippedUnmanaged": result.get("skipped", 0),
        "assetStatusDrift": drift.get("drift") if drift.get("available") else None,
        "unmatchedOutOfService": [v.unit for v in plan.unmatched if v.is_out_of_service],
        "elapsedSeconds": elapsed,
    }
