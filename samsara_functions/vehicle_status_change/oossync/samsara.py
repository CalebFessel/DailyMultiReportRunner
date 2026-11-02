"""Samsara API client and the write modes.

Three ways to express "out of service" in Samsara:

* Attribute mode: the custom attribute whose display name is "Asset Status",
  written through the `attributes` array on PATCH /fleet/vehicles/{id}.
* Tag mode: membership of an "Out of Service" vehicle tag.
* AssetStatus mode: Samsara's maintenance asset status (Maintenance Settings ->
  statuses such as Active / In Shop / Out of Service, each with a category of
  operational / down / disposed).  Read through the beta endpoint
  GET /maintenance/asset-statuses, which returns every asset's current status,
  since-time and who last changed it, so only real changes are written.
"""

from __future__ import annotations

import time
from datetime import datetime, timedelta, timezone
from typing import Any

from .http import request

DEFAULT_ASSET_STATUS_LIST_PATH = "/maintenance/asset-statuses"
DEFAULT_ASSET_STATUS_UPDATE = {
    # The beta update endpoint is not in the public SDK yet; this shape follows the
    # field notes on the list endpoint ("On update, the status to move the asset
    # into" / comment "required when the status being entered requires one").
    # Override method/path/body in config.json once the documented shape is known.
    "method": "PATCH",
    "path": "/maintenance/asset-statuses",
    "body": {"assetId": "{assetId}", "statusUuid": "{statusUuid}", "comment": "{comment}"},
}


class SamsaraClient:
    def __init__(self, config, token: str, base_url: str | None = None, log=None, sleep=time.sleep):
        self.cfg = config
        self.sam = config["samsara"]
        self.sync = config["sync"]
        self.base = (base_url or self.sam.get("baseUrl") or "https://api.samsara.com").rstrip("/")
        self.headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
        self.log = log or (lambda *a, **k: None)
        self.sleep = sleep

    def _call(self, method: str, path: str, *, params=None, json_body=None, label="Samsara"):
        return request(
            method,
            self.base + path,
            headers=self.headers,
            params=params,
            json_body=json_body,
            timeout=self.sync["requestTimeoutSeconds"],
            max_retries=self.sync["maxRetries"],
            base_delay=self.sync["retryBaseDelayMs"] / 1000.0,
            label=label,
            log=self.log,
            sleep=self.sleep,
        )

    def _paged(self, path: str, label: str, limit: int = 512, extra_params: dict[str, Any] | None = None):
        after = None
        while True:
            params: dict[str, Any] = {"limit": limit, **(extra_params or {})}
            if after:
                params["after"] = after
            body = self._call("GET", path, params=params, label=label) or {}
            for item in body.get("data") or []:
                yield item
            pagination = body.get("pagination") or {}
            if not pagination.get("hasNextPage"):
                return
            after = pagination.get("endCursor")
            self.sleep(0.2)

    def get_vehicles(self) -> list[dict]:
        vehicles = list(self._paged("/fleet/vehicles", "Samsara vehicles"))
        self.log(f"Samsara returned {len(vehicles)} vehicle(s).")
        return vehicles

    def get_drivers(self, active_only: bool = True) -> list[dict]:
        drivers = list(self._paged("/fleet/drivers", "Samsara drivers"))
        if active_only:
            drivers = [d for d in drivers if str(d.get("driverActivationStatus", "active")) == "active"]
        self.log(f"Samsara returned {len(drivers)} driver(s).")
        return drivers

    # --- Forms -------------------------------------------------------------
    # Templates are resolved by title at run time rather than by a pinned id,
    # because editing a template changes its revisionId and a stale revision would
    # be rejected. Note the list endpoint returns the name under `title`, and
    # GET /form-templates/{id} does not exist -- it 404s.

    def get_form_templates(self) -> list[dict]:
        body = self._call("GET", "/form-templates", params={"limit": 100},
                          label="Samsara form templates") or {}
        return body.get("data") or []

    def get_form_submissions(self, start_time: str, end_time: str | None = None) -> list[dict]:
        """GET /form-submissions/stream over a time window."""
        out: list[dict] = []
        after = None
        while True:
            params: dict[str, Any] = {"startTime": start_time}
            if end_time:
                params["endTime"] = end_time
            if after:
                params["after"] = after
            body = self._call("GET", "/form-submissions/stream", params=params,
                              label="Samsara form submissions") or {}
            out.extend(body.get("data") or [])
            pagination = body.get("pagination") or {}
            if not pagination.get("hasNextPage"):
                return out
            after = pagination.get("endCursor")
            self.sleep(0.2)

    def reassign_form_submission(self, submission_id: str, driver_id: str) -> dict:
        """Move a check to another driver.

        The id goes in the BODY, not the path: there is no /form-submissions/{id}
        route at all -- every verb against it returns a bare "404 page not found"
        from the router. Verified live 2026-08-22, including on an archived
        submission, by reassigning and then reverting.
        """
        return (self._call("PATCH", "/form-submissions",
                           json_body={"id": str(submission_id),
                                      "assignedTo": {"id": str(driver_id), "type": "driver"}},
                           label=f"reassign submission {submission_id}") or {}).get("data") or {}

    def archive_form_submission(self, submission_id: str) -> dict:
        """Archive a check whose shift was cancelled.

        Submissions cannot be deleted; archiving is the only way to take one off
        the pending list. Same collection-path PATCH as reassignment. The writable
        statuses are notStarted, archived, inProgress, changesRequested and
        approved -- note `completed` is readable but NOT writable, so this job
        cannot mark anyone's check done. Verified live 2026-08-22 by unarchiving a
        submission, confirming it went live, and archiving it again.
        """
        return (self._call("PATCH", "/form-submissions",
                           json_body={"id": str(submission_id), "status": "archived"},
                           label=f"archive submission {submission_id}") or {}).get("data") or {}

    def create_form_submission(self, body: dict) -> dict:
        return (self._call("POST", "/form-submissions", json_body=body,
                           label="create form submission") or {}).get("data") or {}

    def get_tag_id(self, name: str) -> str | None:
        for tag in self._paged("/tags", "Samsara tags"):
            if tag.get("name") == name:
                return str(tag["id"])
        return None

    def create_tag(self, name: str) -> str:
        body = self._call("POST", "/tags", json_body={"name": name}, label="create Samsara tag")
        return str(body["data"]["id"])

    def get_tag(self, tag_id: str) -> dict:
        return (self._call("GET", f"/tags/{tag_id}", label="get Samsara tag") or {}).get("data") or {}

    def replace_tag_vehicles(self, tag_id: str, vehicle_ids: list[str]) -> None:
        # PATCH /tags/{id} is RFC 7396 merge-patch: arrays replace, and sending only
        # `vehicles` leaves the tag's drivers/assets/addresses untouched.
        self._call("PATCH", f"/tags/{tag_id}", json_body={"vehicles": vehicle_ids},
                   label="update Samsara tag")

    def patch_vehicle(self, vehicle_id: str, body: dict) -> None:
        self._call("PATCH", f"/fleet/vehicles/{vehicle_id}", json_body=body,
                   label=f"update vehicle {vehicle_id}")

    # --- Maintenance asset status (beta) -----------------------------------

    def get_asset_statuses(self, asset_ids: list[str] | None = None) -> list[dict]:
        """GET /maintenance/asset-statuses (beta): current maintenance status per asset.

        Each item: {asset: {id}, status: {statusUuid, name, category}, statusUuid,
        statusSinceTime, comment, lastChangedBy: {actorId, actorType}}.  Max 200 per
        page; `assetIds` narrows to specific assets and is sent in chunks so the URL
        stays short.  Needs the Read Assets scope on the token.
        """
        path = (self.sam.get("assetStatus") or {}).get("listPath") or DEFAULT_ASSET_STATUS_LIST_PATH
        if not asset_ids:
            return list(self._paged(path, "Samsara asset statuses", limit=200))
        ids = sorted({str(i) for i in asset_ids if i})
        out: list[dict] = []
        for i in range(0, len(ids), 100):
            chunk = ids[i:i + 100]
            out.extend(self._paged(path, "Samsara asset statuses", limit=200,
                                   extra_params={"assetIds": ",".join(chunk)}))
        return out

    def update_asset_status(self, asset_id: str, status_uuid: str, comment: str = "") -> Any:
        """Move one asset into a maintenance status via the configurable update call.

        samsara.assetStatus.update in config.json sets method, path and body; the
        placeholders {assetId}, {statusUuid} and {comment} are substituted in the
        path, in query params and in string body values.  An empty comment is omitted.
        """
        upd = {**DEFAULT_ASSET_STATUS_UPDATE, **((self.sam.get("assetStatus") or {}).get("update") or {})}
        subst = {"assetId": str(asset_id), "statusUuid": str(status_uuid), "comment": comment or ""}

        def fill(value):
            return value.format(**subst) if isinstance(value, str) else value

        path = fill(upd.get("path") or DEFAULT_ASSET_STATUS_UPDATE["path"])
        body = {k: fill(v) for k, v in (upd.get("body") or {}).items()}
        params = {k: fill(v) for k, v in (upd.get("query") or {}).items()} or None
        if not subst["comment"]:
            body = {k: v for k, v in body.items() if not (isinstance(v, str) and v == "")}
        return self._call(str(upd.get("method") or "PATCH").upper(), path, params=params,
                          json_body=body or None, label=f"update asset status {asset_id}")


# --------------------------------------------------------------------------
# Write modes
# --------------------------------------------------------------------------

def write_attribute(plan, config, client: SamsaraClient, dry_run: bool, log) -> dict:
    """Set the Asset Status attribute per vehicle.

    The attributes array is merge-patched wholesale, so every existing attribute
    is read and resent; sending only ours would wipe the others.
    """
    sam = config["samsara"]
    attr_id = str(sam.get("attributeId") or "")
    if not attr_id or "REPLACE" in attr_id:
        raise ValueError(
            "samsara.attributeId must be set for Attribute mode. Read a vehicle from "
            "GET /fleet/vehicles/{id} and copy the id of the 'Asset Status' attribute."
        )

    # Samsara's Asset Status also offers Idle, On Lease, For Sale, Sold and
    # Scrapped, which describe lifecycle states Traumasoft knows nothing about.
    # Overwriting those with "Active" would destroy real information.
    managed = [str(v) for v in (sam.get("attributeManagedValues") or [])]

    changed = failed = skipped = 0
    throttle = config["sync"]["throttleMsBetweenWrites"] / 1000.0

    for match in plan.matched:
        desired = sam["attributeValueOutOfService"] if match.is_out_of_service else sam["attributeValueInService"]

        existing = match.samsara_vehicle.get("attributes") or []
        current = None
        for attr in existing:
            if str(attr.get("id")) == attr_id:
                values = attr.get("stringValues") or []
                current = str(values[0]) if values else None

        if current == desired:
            continue

        # An unset attribute is fine to populate; a value we do not own is not.
        if managed and current and current not in managed:
            skipped += 1
            log(f'  skip {match.samsara_name} ({match.vin}): Samsara status is "{current}", '
                f"which this sync does not manage. Leaving it as is.", level="WARN")
            continue

        payload = []
        for attr in existing:
            if str(attr.get("id")) == attr_id:
                continue
            entry: dict[str, Any] = {"id": str(attr["id"])}
            if attr.get("stringValues"):
                entry["stringValues"] = list(attr["stringValues"])
            if attr.get("numberValues"):
                entry["numberValues"] = list(attr["numberValues"])
            payload.append(entry)
        payload.append({"id": attr_id, "stringValues": [desired]})

        log(f'  {match.samsara_name} ({match.vin}): "{current or ""}" -> "{desired}"')

        if dry_run:
            changed += 1
            continue

        try:
            client.patch_vehicle(match.samsara_id, {"attributes": payload})
            changed += 1
        except Exception as exc:  # noqa: BLE001 - one bad vehicle must not stop the run
            log(f"  Failed on {match.samsara_name}: {exc}", level="ERROR")
            failed += 1

        if throttle:
            client.sleep(throttle)

    if skipped:
        log(f"{skipped} vehicle(s) left untouched because their Samsara status is "
            f"outside attributeManagedValues.")

    return {"changed": changed, "failed": failed, "skipped": skipped}


def _sync_tag_membership(tag_name: str, desired: list[str], names: dict, config, client: SamsaraClient,
                         dry_run: bool, log, add_label: str, remove_label: str) -> dict:
    """Make a vehicle tag's membership exactly `desired`. Shared by the OOS tag and the In Service tag."""
    sam = config["samsara"]

    tag_id = client.get_tag_id(tag_name)
    if tag_id is None:
        if not sam.get("createTagIfMissing"):
            raise ValueError(f"Samsara tag '{tag_name}' does not exist and createTagIfMissing is false.")
        if dry_run:
            log(f"DRY RUN: would create Samsara tag '{tag_name}'.")
            tag_id = None
        else:
            tag_id = client.create_tag(tag_name)

    current: list[str] = []
    if tag_id:
        try:
            tag = client.get_tag(tag_id)
            current = sorted({str(v["id"]) for v in (tag.get("vehicles") or [])})
        except Exception as exc:  # noqa: BLE001
            log(f"Could not read current tag membership; proceeding with a full write. {exc}", level="WARN")

    to_add = [i for i in desired if i not in current]
    to_remove = [i for i in current if i not in desired]

    for vid in to_add:
        log(f"  + {add_label}: {names.get(vid, vid)} ({vid})")
    for vid in to_remove:
        log(f"  - {remove_label}: {names.get(vid, vid)} ({vid})")

    if not to_add and not to_remove:
        log(f"Samsara tag '{tag_name}' already matches Traumasoft; no write needed.")
        return {"changed": 0, "failed": 0, "skipped": 0}

    if dry_run:
        log(f"DRY RUN: would set '{tag_name}' membership to {len(desired)} vehicle(s) "
            f"({len(to_add)} added, {len(to_remove)} removed).")
        return {"changed": len(to_add) + len(to_remove), "failed": 0, "skipped": 0}

    try:
        client.replace_tag_vehicles(tag_id, desired)
        log(f"Samsara tag '{tag_name}' now contains {len(desired)} vehicle(s).")
        return {"changed": len(to_add) + len(to_remove), "failed": 0, "skipped": 0}
    except Exception as exc:  # noqa: BLE001
        log(f"Failed to update tag membership: {exc}", level="ERROR")
        return {"changed": 0, "failed": 1, "skipped": 0}


def write_tag(plan, config, client: SamsaraClient, dry_run: bool, log) -> dict:
    """Set an 'Out of Service' tag's membership to exactly the OOS list."""
    desired = sorted({m.samsara_id for m in plan.oos_list})
    names = {m.samsara_id: m.samsara_name for m in plan.matched}
    return _sync_tag_membership(config["samsara"]["tagName"], desired, names, config, client, dry_run, log,
                                "mark OUT OF SERVICE", "return to service")


def write_in_service_tag(plan, config, client: SamsaraClient, dry_run: bool, log) -> dict:
    """
    Keep an 'In Service' tag equal to every matched vehicle Traumasoft does NOT call out of service.

    Runs alongside whatever writeMode is in use. Its purpose is alert scoping: Samsara alerts can be
    limited to vehicles carrying a tag but cannot exclude a tag, so "sitting at a vendor for 24 hours
    while nobody has marked it down" is expressed as an alert scoped to this tag. Only Traumasoft-matched
    vehicles are members; anything Traumasoft does not know stays out.
    """
    tag_name = config["samsara"].get("inServiceTagName")
    if not tag_name:
        return {"changed": 0, "failed": 0, "skipped": 0}
    oos = {m.samsara_id for m in plan.oos_list}
    desired = sorted({m.samsara_id for m in plan.matched} - oos)
    names = {m.samsara_id: m.samsara_name for m in plan.matched}
    return _sync_tag_membership(tag_name, desired, names, config, client, dry_run, log,
                                "mark IN SERVICE", "drop from In Service")


def build_status_catalog(statuses: list[dict]) -> dict[str, dict]:
    """name (lower-cased) -> {uuid, name, category} from asset-status rows.

    The list endpoint only reveals statuses that at least one asset is in, so a
    status nobody uses right now will be missing; config can supply its uuid.
    """
    catalog: dict[str, dict] = {}
    for row in statuses:
        ref = row.get("status") or {}
        uuid = ref.get("statusUuid") or row.get("statusUuid")
        name = ref.get("name")
        if uuid and name:
            catalog.setdefault(str(name).strip().lower(), {
                "uuid": str(uuid), "name": str(name), "category": ref.get("category") or "unknown",
            })
    return catalog


def resolve_status(cfg: dict, catalog: dict[str, dict], which: str, log) -> tuple[str, str]:
    """(uuid, name) for `which` in ("outOfService", "inService"); config uuid wins over observed name."""
    name = str(cfg.get(f"{which}StatusName") or ("Out of Service" if which == "outOfService" else "Active"))
    configured = str(cfg.get(f"{which}StatusUuid") or "").strip()
    if configured:
        return configured, name
    hit = catalog.get(name.strip().lower())
    if hit:
        return hit["uuid"], hit["name"]
    observed = ", ".join(f'{v["name"]} [{v["category"]}]' for v in catalog.values()) or "none"
    raise ValueError(
        f'Samsara maintenance status "{name}" was not observed on any asset (observed: {observed}). '
        f"Set samsara.assetStatus.{which}StatusUuid to its statusUuid, or correct {which}StatusName."
    )


def _parse_time(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        return None


def write_asset_status(plan, config, client: SamsaraClient, dry_run: bool, log) -> dict:
    """Set each matched vehicle's maintenance asset status from the TraumaSoft plan.

    Reads GET /maintenance/asset-statuses first, so a vehicle already in the
    desired status costs no write at all, a status this sync does not manage
    (Idle, On Lease, For Sale, Sold, Scrapped, ...) is left alone, and a recent
    manual change by a person can be respected for a configurable window.
    """
    cfg = config["samsara"].get("assetStatus") or {}
    throttle = config["sync"]["throttleMsBetweenWrites"] / 1000.0

    # Read the whole org, not just matched vehicles: the status catalog is built
    # from what assets are currently in, and "Out of Service" must resolve even on
    # a day when no matched truck is in it yet.
    statuses = client.get_asset_statuses()
    current = {str((row.get("asset") or {}).get("id") or ""): row for row in statuses}
    catalog = build_status_catalog(statuses)
    log("Samsara asset statuses in use: " + (", ".join(
        f'{v["name"]} [{v["category"]}]' for v in catalog.values()) or "none"))

    oos_uuid, oos_name = resolve_status(cfg, catalog, "outOfService", log)
    in_uuid, in_name = resolve_status(cfg, catalog, "inService", log)
    managed = {str(n).strip().lower() for n in (cfg.get("managedStatusNames") or [oos_name, in_name])}
    respect_hours = float(cfg.get("respectManualChangesHours") or 0)
    comment_tpl = str(cfg.get("comment") or "Synced from TraumaSoft (status: {traumasoftStatus})")
    now = datetime.now(timezone.utc)

    changed = failed = skipped = unchanged = 0
    for match in plan.matched:
        desired_uuid, desired_name = (oos_uuid, oos_name) if match.is_out_of_service else (in_uuid, in_name)
        row = current.get(match.samsara_id) or {}
        ref = row.get("status") or {}
        cur_uuid = str(ref.get("statusUuid") or row.get("statusUuid") or "")
        cur_name = str(ref.get("name") or "")

        if cur_uuid == desired_uuid:
            unchanged += 1
            continue

        if cur_name and managed and cur_name.strip().lower() not in managed:
            skipped += 1
            log(f'  skip {match.samsara_name} ({match.vin}): Samsara status is "{cur_name}" '
                f"[{ref.get('category', '?')}], which this sync does not manage.", level="WARN")
            continue

        if respect_hours and (row.get("lastChangedBy") or {}).get("actorType") == "user":
            since = _parse_time(row.get("statusSinceTime"))
            if since and now - since < timedelta(hours=respect_hours):
                skipped += 1
                log(f'  skip {match.samsara_name} ({match.vin}): a person set "{cur_name}" '
                    f"{(now - since).total_seconds() / 3600:.1f}h ago; respecting it for "
                    f"{respect_hours:g}h.", level="WARN")
                continue

        comment = comment_tpl.format(traumasoftStatus=match.traumasoft_status, unit=match.unit, vin=match.vin)
        log(f'  {match.samsara_name} ({match.vin}): "{cur_name or "(unset)"}" -> "{desired_name}"')

        if dry_run:
            changed += 1
            continue
        try:
            client.update_asset_status(match.samsara_id, desired_uuid, comment)
            changed += 1
        except Exception as exc:  # noqa: BLE001 - one bad vehicle must not stop the run
            log(f"  Failed on {match.samsara_name}: {exc}", level="ERROR")
            failed += 1
        if throttle:
            client.sleep(throttle)

    log(f"Asset status: {unchanged} already correct, {changed} change(s), {skipped} skipped, {failed} failed.")
    return {"changed": changed, "failed": failed, "skipped": skipped}


def report_asset_status_drift(plan, config, client: SamsaraClient, log) -> dict:
    """Read-only comparison of Samsara maintenance status against the TraumaSoft plan.

    Used in Attribute/Tag modes to show what AssetStatus mode would change, and as
    a cheap check that the beta endpoint and the token's Read Assets scope work.
    Never raises: a failure is logged and reported as unavailable.
    """
    cfg = config["samsara"].get("assetStatus") or {}
    oos_name = str(cfg.get("outOfServiceStatusName") or "Out of Service").lower()
    in_name = str(cfg.get("inServiceStatusName") or "Active").lower()
    try:
        statuses = client.get_asset_statuses()
    except Exception as exc:  # noqa: BLE001
        log(f"Asset status drift check unavailable: {exc}", level="WARN")
        return {"available": False}
    current = {str((row.get("asset") or {}).get("id") or ""): row for row in statuses}
    drift: list[str] = []
    for match in plan.matched:
        name = str(((current.get(match.samsara_id) or {}).get("status") or {}).get("name") or "")
        desired = oos_name if match.is_out_of_service else in_name
        if name.lower() != desired:
            drift.append(f'{match.samsara_name}: Samsara "{name or "(unset)"}" vs TraumaSoft "{match.traumasoft_status}"')
    for line in drift[:25]:
        log("  drift: " + line)
    log(f"Asset status drift: {len(drift)} of {len(plan.matched)} matched vehicle(s) differ from TraumaSoft.")
    return {"available": True, "drift": len(drift)}


WRITERS = {"Attribute": write_attribute, "Tag": write_tag, "AssetStatus": write_asset_status}
