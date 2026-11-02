"""Tests for the AssetStatus write mode (beta GET /maintenance/asset-statuses)."""
import json
import os
import sys
import unittest
from datetime import datetime, timedelta, timezone
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from oossync import samsara as sam  # noqa: E402
from oossync.sync import Match, Plan, load_config  # noqa: E402


def status_row(asset_id, name, uuid, category="operational", actor="apiToken", since=None):
    return {
        "asset": {"id": str(asset_id)},
        "status": {"statusUuid": uuid, "name": name, "category": category},
        "statusUuid": uuid,
        "statusSinceTime": since or "2026-01-01T00:00:00Z",
        "lastChangedBy": {"actorId": "x", "actorType": actor},
    }


def match(asset_id, oos, name="M-1", ts_status=None):
    return Match(vin=f"VIN{asset_id}", unit=name, traumasoft_status=ts_status or ("Out of Service" if oos else "In Service"),
                 is_out_of_service=oos, samsara_id=str(asset_id), samsara_name=name, samsara_vehicle={"id": str(asset_id)})


class FakeClient:
    """Stands in for SamsaraClient: records update calls, serves canned statuses."""

    def __init__(self, statuses):
        self.statuses = statuses
        self.updates = []
        self.fail_ids = set()
        self.sleep = lambda s: None

    def get_asset_statuses(self, asset_ids=None):
        if asset_ids is None:
            return list(self.statuses)
        wanted = {str(i) for i in asset_ids}
        return [s for s in self.statuses if s["asset"]["id"] in wanted]

    def update_asset_status(self, asset_id, status_uuid, comment=""):
        if asset_id in self.fail_ids:
            raise RuntimeError("boom")
        self.updates.append((asset_id, status_uuid, comment))


OOS, ACT, SHOP = "uuid-oos", "uuid-active", "uuid-shop"


def base_config():
    cfg = load_config(os.path.join(ROOT, "config.json"))
    cfg["samsara"]["writeMode"] = "AssetStatus"
    return cfg


class CatalogTests(unittest.TestCase):
    def test_catalog_and_resolution(self):
        rows = [status_row(1, "Active", ACT), status_row(2, "Out of Service", OOS, "down"), status_row(3, "Active", ACT)]
        cat = sam.build_status_catalog(rows)
        self.assertEqual(set(cat), {"active", "out of service"})
        self.assertEqual(cat["out of service"]["category"], "down")
        cfg = base_config()["samsara"]["assetStatus"]
        self.assertEqual(sam.resolve_status(cfg, cat, "outOfService", lambda *a, **k: None), (OOS, "Out of Service"))
        self.assertEqual(sam.resolve_status(cfg, cat, "inService", lambda *a, **k: None), (ACT, "Active"))

    def test_unobserved_status_needs_configured_uuid(self):
        cat = sam.build_status_catalog([status_row(1, "Active", ACT)])
        cfg = dict(base_config()["samsara"]["assetStatus"])
        with self.assertRaises(ValueError) as ctx:
            sam.resolve_status(cfg, cat, "outOfService", lambda *a, **k: None)
        self.assertIn("Out of Service", str(ctx.exception))
        cfg["outOfServiceStatusUuid"] = "uuid-from-config"
        self.assertEqual(sam.resolve_status(cfg, cat, "outOfService", lambda *a, **k: None)[0], "uuid-from-config")


class WriterTests(unittest.TestCase):
    def setUp(self):
        self.logs = []
        self.log = lambda msg, level="INFO": self.logs.append((level, str(msg)))
        self.cfg = base_config()

    def test_only_real_changes_are_written(self):
        client = FakeClient([
            status_row(1, "Active", ACT),                 # TS says OOS -> change
            status_row(2, "Out of Service", OOS, "down"),  # TS says OOS -> already right
            status_row(3, "Out of Service", OOS, "down"),  # TS says in service -> change
            status_row(4, "In Shop", SHOP, "down"),        # unmanaged -> skip
        ])
        plan = Plan(matched=[match(1, True), match(2, True), match(3, False), match(4, False)])
        result = sam.write_asset_status(plan, self.cfg, client, False, self.log)
        self.assertEqual(result, {"changed": 2, "failed": 0, "skipped": 1})
        self.assertEqual([(a, u) for a, u, _ in client.updates], [("1", OOS), ("3", ACT)])
        self.assertIn("Synced from TraumaSoft (status: Out of Service)", client.updates[0][2])
        self.assertTrue(any("does not manage" in m for _, m in self.logs))

    def test_asset_missing_from_list_is_written(self):
        client = FakeClient([status_row(9, "Active", ACT), status_row(8, "Out of Service", OOS, "down")])
        plan = Plan(matched=[match(1, True), match(9, False)])  # asset 1 has no status row
        result = sam.write_asset_status(plan, self.cfg, client, False, self.log)
        self.assertEqual(result["changed"], 1)
        self.assertEqual(client.updates[0][0], "1")

    def test_dry_run_writes_nothing(self):
        client = FakeClient([status_row(1, "Active", ACT), status_row(2, "Out of Service", OOS, "down")])
        plan = Plan(matched=[match(1, True), match(2, True)])
        result = sam.write_asset_status(plan, self.cfg, client, True, self.log)
        self.assertEqual(result["changed"], 1)
        self.assertEqual(client.updates, [])

    def test_recent_manual_change_is_respected(self):
        recent = (datetime.now(timezone.utc) - timedelta(hours=2)).strftime("%Y-%m-%dT%H:%M:%SZ")
        old = (datetime.now(timezone.utc) - timedelta(hours=30)).strftime("%Y-%m-%dT%H:%M:%SZ")
        client = FakeClient([
            status_row(1, "Active", ACT, actor="user", since=recent),
            status_row(2, "Active", ACT, actor="user", since=old),
            status_row(3, "Out of Service", OOS, "down"),
        ])
        self.cfg["samsara"]["assetStatus"]["respectManualChangesHours"] = 24
        plan = Plan(matched=[match(1, True), match(2, True)])
        result = sam.write_asset_status(plan, self.cfg, client, False, self.log)
        self.assertEqual(result, {"changed": 1, "failed": 0, "skipped": 1})
        self.assertEqual(client.updates[0][0], "2")

    def test_failure_is_counted_not_raised(self):
        client = FakeClient([status_row(1, "Active", ACT), status_row(2, "Active", ACT), status_row(3, "Out of Service", OOS, "down")])
        client.fail_ids = {"1"}
        plan = Plan(matched=[match(1, True), match(2, True)])
        result = sam.write_asset_status(plan, self.cfg, client, False, self.log)
        self.assertEqual(result, {"changed": 1, "failed": 1, "skipped": 0})

    def test_drift_report_counts_mismatches_and_never_raises(self):
        client = FakeClient([status_row(1, "Active", ACT), status_row(2, "Out of Service", OOS, "down")])
        plan = Plan(matched=[match(1, True), match(2, True), match(3, False)])
        self.assertEqual(sam.report_asset_status_drift(plan, self.cfg, client, self.log), {"available": True, "drift": 2})
        client.get_asset_statuses = lambda ids=None: (_ for _ in ()).throw(RuntimeError("403 scope"))
        self.assertEqual(sam.report_asset_status_drift(plan, self.cfg, client, self.log), {"available": False})


class ClientTests(unittest.TestCase):
    """Exercise the real SamsaraClient against a fake `request`."""

    def setUp(self):
        self.cfg = base_config()
        self.calls = []

        def fake_request(method, url, *, headers=None, params=None, json_body=None, **kw):
            self.calls.append((method, url, dict(params or {}), json_body))
            if url.endswith("/maintenance/asset-statuses") and method == "GET":
                page = params.get("after")
                if page is None:
                    return {"data": [status_row(1, "Active", ACT)], "pagination": {"hasNextPage": True, "endCursor": "c1"}}
                return {"data": [status_row(2, "Out of Service", OOS, "down")], "pagination": {"hasNextPage": False, "endCursor": ""}}
            return {"data": {"ok": True}}
        self.patcher = mock.patch.object(sam, "request", fake_request)
        self.patcher.start()
        self.client = sam.SamsaraClient(self.cfg, "tok", base_url="https://api.samsara.com", sleep=lambda s: None)

    def tearDown(self):
        self.patcher.stop()

    def test_list_pages_and_filters_by_asset_ids_in_chunks(self):
        rows = self.client.get_asset_statuses([str(i) for i in range(1, 151)])
        self.assertEqual(len(rows), 4)  # 2 chunks x 2 pages
        first = self.calls[0]
        self.assertEqual(first[2]["limit"], 200)
        self.assertEqual(len(first[2]["assetIds"].split(",")), 100)
        self.assertEqual(self.calls[1][2]["after"], "c1")

    def test_update_uses_configurable_template(self):
        self.client.update_asset_status("42", OOS, "Synced")
        method, url, params, body = self.calls[-1]
        self.assertEqual((method, url), ("PATCH", "https://api.samsara.com/maintenance/asset-statuses"))
        self.assertEqual(body, {"assetId": "42", "statusUuid": OOS, "comment": "Synced"})

        self.cfg["samsara"]["assetStatus"]["update"] = {
            "method": "PUT", "path": "/beta/assets/{assetId}/status", "body": {"statusUuid": "{statusUuid}", "comment": "{comment}"}}
        self.client.update_asset_status("42", OOS, "")
        method, url, params, body = self.calls[-1]
        self.assertEqual((method, url), ("PUT", "https://api.samsara.com/beta/assets/42/status"))
        self.assertEqual(body, {"statusUuid": OOS})  # empty comment dropped


class ConfigTests(unittest.TestCase):
    def test_bundle_config_is_valid_and_mode_registered(self):
        cfg = load_config(os.path.join(ROOT, "config.json"))
        self.assertIn("AssetStatus", sam.WRITERS)
        self.assertEqual(cfg["samsara"]["assetStatus"]["listPath"], "/maintenance/asset-statuses")
        self.assertEqual(cfg["samsara"]["writeMode"], "Attribute")  # unchanged until the update endpoint is confirmed


if __name__ == "__main__":
    unittest.main()
