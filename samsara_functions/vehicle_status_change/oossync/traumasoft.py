"""Traumasoft ThirdParty API client.

Auth is HMAC-SHA256. Every request carries four headers:

    X-TS-APIKEY         the API key
    X-TS-TIMESTAMP      UNIX seconds, valid for 300s
    X-TS-ID             a fresh random nonce per request
    X-TS-AUTHORIZATION  hash_hmac('sha256', body + timestamp + nonce, secret)

The spec documents an alternate scheme used by GPS Geofence and the legacy
Postman collection: hash_hmac('sha256', apiKey, timestamp + secret + nonce).
Select it with traumasoft.hmacVariant = "alternate".
"""

from __future__ import annotations

from datetime import datetime, timedelta, timezone

import hashlib
import hmac
import random
import re
import time
from dataclasses import dataclass, field
from typing import Any

from .http import request

try:  # Python 3.9+, present in the Functions runtime
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    ZoneInfo = None  # type: ignore[assignment]

_NON_ALNUM = re.compile(r"[^A-Z0-9]")


_LEADING_PAREN = re.compile(r"^\s*\([^)]*\)\s*")


def normalize_vehicle_name(raw: Any, aliases: dict[str, str] | None = None) -> str:
    """Map a Traumasoft shift vehicle_name onto its Samsara vehicle name.

    Traumasoft schedules sometimes carry a station or region prefix in parentheses
    -- "(SC)WC-101" is the same truck Samsara calls "WC-101". Strip a leading
    parenthetical, then apply any explicit alias from config for cases the rule
    cannot reach.
    """
    name = str(raw or "").strip()
    if not name:
        return ""

    name = _LEADING_PAREN.sub("", name).strip()

    if aliases:
        # Case-insensitive lookup so config does not have to match exactly.
        lowered = {str(k).strip().lower(): str(v) for k, v in aliases.items()}
        name = lowered.get(name.lower(), name)

    return name


def normalize_vin(raw: Any, normalize: bool = True) -> str | None:
    """Uppercase and strip separators so '1ftbw3xm5-nka 12345' matches '1FTBW3XM5NKA12345'."""
    if raw is None:
        return None
    value = str(raw).strip()
    if normalize:
        value = _NON_ALNUM.sub("", value.upper())
    return value or None


def build_hmac_headers(
    api_key: str,
    secret: str,
    *,
    request_body: str = "",
    variant: str = "default",
    timestamp: str | None = None,
    nonce: str | None = None,
) -> dict[str, str]:
    """Build the four signed headers.

    timestamp and nonce are injectable so the signature can be tested against a
    known vector; production callers omit them.
    """
    timestamp = timestamp or str(int(time.time()))
    nonce = nonce or str(random.randint(100_000_000, 2_147_483_647))

    if variant == "alternate":
        key = (timestamp + secret + nonce).encode("utf-8")
        message = api_key.encode("utf-8")
    else:
        key = secret.encode("utf-8")
        message = (request_body + timestamp + nonce).encode("utf-8")

    signature = hmac.new(key, message, hashlib.sha256).hexdigest()

    return {
        "X-TS-APIKEY": api_key,
        "X-TS-TIMESTAMP": timestamp,
        "X-TS-ID": nonce,
        "X-TS-AUTHORIZATION": signature,
        "Accept": "application/json",
    }


@dataclass
class TraumasoftVehicle:
    vin: str
    unit: str
    status: str
    is_out_of_service: bool
    is_disabled: bool = False
    traumasoft_id: str = ""


@dataclass
class IngestResult:
    vehicles: list[TraumasoftVehicle] = field(default_factory=list)
    total_rows: int = 0
    skipped_no_vin: int = 0
    skipped_deleted: int = 0
    unknown_statuses: list[str] = field(default_factory=list)


class TraumasoftClient:
    def __init__(self, config, api_key: str, secret: str, log=None, sleep=time.sleep):
        self.cfg = config
        self.ts = config["traumasoft"]
        self.sync = config["sync"]
        self.api_key = api_key
        self.secret = secret
        self.log = log or (lambda *a, **k: None)
        self.sleep = sleep

    def _get(self, path: str, params: dict[str, Any] | None = None, label: str = "Traumasoft"):
        headers = build_hmac_headers(
            self.api_key,
            self.secret,
            request_body="",
            variant=self.ts.get("hmacVariant", "default"),
        )
        url = self.ts["baseUrl"].rstrip("/") + self.ts["apiBasePath"] + path
        return request(
            "GET",
            url,
            headers=headers,
            params=params,
            timeout=self.sync["requestTimeoutSeconds"],
            max_retries=self.sync["maxRetries"],
            base_delay=self.sync["retryBaseDelayMs"] / 1000.0,
            label=label,
            log=self.log,
            sleep=self.sleep,
        )

    def get_custom_statuses(self, vehicles_only: bool = True) -> list[dict]:
        """GET /ThirdParty/Data/Fleet/CustomStatus

        Vehicle statuses are tenant-defined rows in vm_custom_status, not a fixed
        enum. notify_group separates vehicle statuses from equipment/vendor ones.
        """
        body = self._get(self.ts["customStatusEndpoint"], label="Traumasoft custom statuses")
        items = (body or {}).get("custom_statuses") or []

        if vehicles_only:
            filtered = [s for s in items if str(s.get("notify_group", "")) == "vehicles"]
            # Only narrow when the filter matched; tenants that leave notify_group
            # unset would otherwise get nothing back.
            if filtered:
                return filtered
        return items

    def _paged_rows(self, path: str, extra_params: dict[str, Any], noun: str) -> list[dict]:
        """Walk a jqGrid-paginated endpoint.

        Request carries page + rows; the response has rows/page/total/records where
        `total` is the page count and `records` the row count.
        """
        page_size = int(self.ts.get("pageSize", 100))
        if not 1 <= page_size <= 100:
            raise ValueError(
                "traumasoft.pageSize must be between 1 and 100; the API rejects anything else with HTTP 400"
            )

        rows: list[dict] = []
        page = 1
        total_pages = 1
        array_path = self.ts["responseArrayPath"]

        while True:
            params: dict[str, Any] = {"page": page, "rows": page_size, **extra_params}
            body = self._get(path, params=params, label=f"Traumasoft {noun} page {page}") or {}

            page_rows = body.get(array_path)
            if page_rows is None:
                raise ValueError(
                    f"Could not find a {noun} array at responseArrayPath '{array_path}'."
                )
            if not isinstance(page_rows, list):
                page_rows = [page_rows]
            rows.extend(page_rows)

            if page == 1:
                total_pages = int(body.get("total") or 1)
                self.log(
                    f"Traumasoft reports {body.get('records', '?')} {noun} record(s) "
                    f"across {total_pages} page(s)."
                )

            if page >= total_pages or not page_rows:
                break
            page += 1
            # Read limit is ~100/min; pace to stay comfortably under it.
            self.sleep(0.6)

        return rows

    def get_vehicles(self) -> IngestResult:
        """GET /ThirdParty/Data/Fleet/Vehicles."""
        extra: dict[str, Any] = {}
        # An explicit field list skips Traumasoft's live-shift enrichment joins,
        # which this sync does not use and which cost time on large fleets.
        if self.ts.get("requestFields"):
            extra["fields[vehicles]"] = self.ts["requestFields"]
        if self.ts.get("includeDisabled"):
            extra["include_disabled"] = "true"

        return self._classify(self._paged_rows(self.ts["vehiclesEndpoint"], extra, "vehicle"))

    def get_employees(self, include_disabled: bool = False) -> list[dict]:
        """GET /ThirdParty/Data/User/Employees."""
        extra: dict[str, Any] = {}
        if include_disabled:
            extra["include_disabled"] = "true"
        return self._paged_rows("/ThirdParty/Data/User/Employees", extra, "employee")

    def get_shifts(self) -> list[dict]:
        """GET /ThirdParty/Data/Schedule/Shifts.

        Returns a bare array, not a paginated envelope, covering a rolling window of
        roughly four days. The endpoint ignores date parameters -- verified against
        the live tenant with date, start_date and shift_date, all of which returned
        the identical row set -- so callers filter by date themselves.
        """
        body = self._get("/ThirdParty/Data/Schedule/Shifts", label="Traumasoft shifts")
        rows = list(body or [])
        return [self._localise_shift_times(r) for r in rows]

    def _localise_shift_times(self, row: dict) -> dict:
        """Rewrite shift times from UTC into local wall-clock.

        The API returns start_time/end_time in **UTC** while the Traumasoft web UI
        renders them local, so they look local and are not. Established empirically
        on 2026-08-24: crews open their own check within minutes of a shift start,
        and comparing 20 such submissions to the schedule gave a median offset of
        +0.3h when start_time is read as UTC and no match at all when read as local.
        A shift the UI shows as 05:00 comes back as 09:00.

        Converting here keeps every downstream comparison -- due times, the
        lead-time window, the report's shift matching -- working in local time,
        which is what they all assume.
        """
        tz_name = (self.cfg.get("truckCheck") or {}).get("timezone", "America/New_York")
        fallback = int((self.cfg.get("truckCheck") or {}).get("fallbackUtcOffsetHours", -5))

        out = dict(row)
        for field in ("start_time", "end_time"):
            stamp = str(row.get(field) or "").strip()
            if not stamp:
                continue
            if len(stamp) == 16:  # 'YYYY-MM-DDTHH:MM'
                stamp += ":00"
            try:
                utc = datetime.fromisoformat(stamp).replace(tzinfo=timezone.utc)
            except ValueError:
                continue
            if ZoneInfo is not None:
                try:
                    local = utc.astimezone(ZoneInfo(tz_name))
                except Exception:  # noqa: BLE001 - missing tzdata
                    local = utc.astimezone(timezone(timedelta(hours=fallback)))
            else:  # pragma: no cover
                local = utc.astimezone(timezone(timedelta(hours=fallback)))
            out[field] = local.strftime("%Y-%m-%dT%H:%M")
        return out

    def _classify(self, rows: list[dict]) -> IngestResult:
        oos_values = {str(v).strip().lower() for v in self.ts["outOfServiceValues"]}
        in_values = {str(v).strip().lower() for v in self.ts["inServiceValues"]}
        treat_disabled_oos = bool(self.ts.get("treatDisabledAsOutOfService"))
        unknown_policy = self.ts.get("unknownStatusPolicy", "treatAsInService")
        fields = self.ts["fields"]
        normalize = bool(self.sync.get("normalizeVin", True))

        result = IngestResult(total_rows=len(rows))

        for row in rows:
            # Soft-deleted rows are excluded by the API unless include_deleted is
            # set, but guard anyway so a config change cannot silently pull them in.
            if bool(row.get("deleted")):
                result.skipped_deleted += 1
                continue

            is_disabled = bool(row.get("disabled"))
            unit = str(row.get(fields["unit"], "") or "")
            status = str(row.get(fields["status"], "") or "")
            vin = normalize_vin(row.get(fields["vin"]), normalize)
            status_key = status.strip().lower()

            if not vin:
                result.skipped_no_vin += 1
                # Fleet/Vehicles also returns equipment rows (tablets, phones) that
                # legitimately have no VIN. Only warn when a vehicle we would mark
                # out of service is unsyncable; the rest would drown the log.
                level = "WARN" if status_key in oos_values else "DEBUG"
                self.log(
                    f'Traumasoft record without a usable VIN (unit "{unit}", status "{status}") -- skipped.',
                    level=level,
                )
                continue

            if status_key in oos_values:
                is_oos = True
            elif status_key in in_values:
                is_oos = False
            else:
                result.unknown_statuses.append(f'unit "{unit}" status "{status}"')
                is_oos = unknown_policy == "treatAsOutOfService"

            # A disabled vehicle is out of service regardless of its custom status.
            if treat_disabled_oos and is_disabled:
                is_oos = True

            result.vehicles.append(
                TraumasoftVehicle(
                    vin=vin,
                    unit=unit,
                    status=status,
                    is_out_of_service=is_oos,
                    is_disabled=is_disabled,
                    traumasoft_id=str(row.get("id", "")),
                )
            )

        if result.skipped_deleted:
            self.log(f"{result.skipped_deleted} deleted Traumasoft vehicle(s) ignored.", level="DEBUG")
        if result.skipped_no_vin:
            self.log(
                f"{result.skipped_no_vin} Traumasoft record(s) had no usable VIN and were skipped "
                f"(mostly equipment rows such as tablets and phones)."
            )
        if result.unknown_statuses:
            sample = "; ".join(result.unknown_statuses[:10])
            self.log(
                f"{len(result.unknown_statuses)} Traumasoft vehicle(s) had a status not listed in "
                f"outOfServiceValues or inServiceValues. Policy={unknown_policy}. Sample: {sample}",
                level="WARN",
            )

        oos_count = sum(1 for v in result.vehicles if v.is_out_of_service)
        self.log(
            f"Traumasoft returned {result.total_rows} row(s); "
            f"{len(result.vehicles)} usable, {oos_count} out of service."
        )
        return result
