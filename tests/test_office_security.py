#!/usr/bin/env python3
"""Regression tests for Daytrader Phase 1 security, fail-closed risk, and SQLite idempotency."""

import http.client
import json
import os
import re
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import office_app as day_office
from trader.db import TradingDB


class TestDaytraderPhase1Security(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.port = 8780
        cls.server = day_office.ThreadingHTTPServer(("127.0.0.1", cls.port), day_office.DayTraderOfficeHandler)
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()
        time.sleep(0.25)

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def test_evaluate_risk_doc_fail_closed(self):
        self.assertEqual(day_office.evaluate_risk_doc(None), "BLOCK")
        self.assertEqual(day_office.evaluate_risk_doc({}), "BLOCK")
        self.assertEqual(day_office.evaluate_risk_doc({"pass": 0, "block": 0}), "BLOCK")
        self.assertEqual(day_office.evaluate_risk_doc({"pass": 1, "block": 1}), "BLOCK")
        self.assertEqual(day_office.evaluate_risk_doc({"pass": 1, "block": 0}), "PASS")
        self.assertEqual(day_office.evaluate_risk_doc({"overall": "BLOCK"}), "BLOCK")
        self.assertEqual(day_office.evaluate_risk_doc({"overall": "PASS"}), "PASS")

    def test_evaluate_entry_triggered_contract(self):
        self.assertTrue(day_office.evaluate_entry_triggered({"status": "triggered"}))
        self.assertFalse(day_office.evaluate_entry_triggered({"status": "waiting"}))
        self.assertTrue(day_office.evaluate_entry_triggered({"is_triggered": True}))
        self.assertFalse(day_office.evaluate_entry_triggered({}))

    def test_csrf_token_injection_and_post_enforcement(self):
        prev_state = day_office.engine.is_running
        try:
            conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
            conn.request("GET", "/")
            resp = conn.getresponse()
            self.assertEqual(resp.status, 200)
            html_body = resp.read().decode("utf-8")
            match = re.search(r'<meta name="csrf-token" content="([^"]+)"', html_body)
            self.assertIsNotNone(match, "Expected CSRF meta token in HTML response")
            csrf_token = match.group(1)

            # Without token -> 403
            conn.request("POST", "/api/toggle-autonomous", body=b"{}", headers={"Content-Type": "application/json"})
            r_unauth = conn.getresponse()
            r_unauth.read()
            self.assertEqual(r_unauth.status, 403)

            # Disallowed foreign Origin -> 403 even with token
            conn.request(
                "POST",
                "/api/toggle-autonomous",
                body=b"{}",
                headers={"Content-Type": "application/json", "Origin": "https://evil.example", "X-CSRF-Token": csrf_token},
            )
            r_origin = conn.getresponse()
            r_origin.read()
            self.assertEqual(r_origin.status, 403)

            # Valid CSRF token -> 200
            conn.request(
                "POST",
                "/api/toggle-autonomous",
                body=json.dumps({"enable": False}).encode("utf-8"),
                headers={"Content-Type": "application/json", "X-CSRF-Token": csrf_token},
            )
            r_ok = conn.getresponse()
            payload = json.loads(r_ok.read().decode("utf-8"))
            self.assertEqual(r_ok.status, 200)
            self.assertTrue(payload.get("ok"))
            self.assertFalse(payload.get("autonomous"))

            # Removed /api/execute-paper -> 404 when authenticated
            conn.request(
                "POST",
                "/api/execute-paper",
                body=b"{}",
                headers={"Content-Type": "application/json", "X-CSRF-Token": csrf_token},
            )
            r_removed = conn.getresponse()
            r_removed.read()
            self.assertEqual(r_removed.status, 404)
            conn.close()
        finally:
            day_office.engine.is_running = prev_state

    def test_status_redacts_secrets(self):
        from unittest.mock import patch
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=10)
        with patch.object(day_office, "check_alpaca_connectivity", return_value=(False, None)), \
             patch.object(day_office, "fetch_stock_tickers", return_value=[]):
            conn.request("GET", "/api/status")
            resp = conn.getresponse()
            self.assertEqual(resp.status, 200)
            data = json.loads(resp.read().decode("utf-8"))
        cfg = data.get("config", {})
        self.assertNotIn("alpaca_key_id", cfg)
        self.assertNotIn("alpaca_secret_key", cfg)
        conn.close()

    def test_trading_db_idempotent_import_daytrader_schema(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            history_path = tmp / "trade_history.json"
            history_path.write_text(
                json.dumps(
                    [
                        {
                            "created_at": "9:55 AM",
                            "symbol": "META",
                            "side": "BUY",
                            "qty": 5.0,
                            "entry": 635.67,
                            "stop": 629.97,
                            "target": 641.37,
                            "status": "FILLED (PAPER)",
                        },
                        {
                            "created_at": "2026-11-13T19:44:55Z",
                            "symbol": "AAP",
                            "side": "BUY",
                            "qty": 1.0,
                            "entry": 45.9,
                            "stop": 45.4,
                            "target": 46.4,
                            "status": "PROPOSED (PAPER)",
                        },
                    ]
                ),
                encoding="utf-8",
            )
            db = TradingDB(tmp / "test_day.db")
            try:
                p1 = db.import_from_json(history_path=history_path)
                p2 = db.import_from_json(history_path=history_path)
                self.assertEqual(p1["history"], 2)
                self.assertEqual(p2["history"], 0)
                self.assertEqual(db.get_portfolio_summary()["total_trades"], 2)
            finally:
                db.close_all()

    def test_parallel_yahoo_tickers_order_and_zero_mock_fallback(self):
        from unittest.mock import patch
        with day_office._TICKER_LOCK:
            day_office._TICKER_CACHE["timestamp"] = 0
            day_office._TICKER_CACHE["data"] = []

        def fake_fetch(sym):
            if sym == "FAIL":
                return None
            return {"symbol": sym, "price": 100.0, "change_pct": 1.5, "volume": 1000}

        with patch.object(day_office, "_fetch_single_yahoo_ticker", side_effect=fake_fetch):
            res = day_office.fetch_stock_tickers(["AAPL", "FAIL", "NVDA"])
            self.assertEqual([t["symbol"] for t in res], ["AAPL", "NVDA"])

        with day_office._TICKER_LOCK:
            day_office._TICKER_CACHE["timestamp"] = 0
            day_office._TICKER_CACHE["data"] = []

        with patch.object(day_office, "_fetch_single_yahoo_ticker", return_value=None):
            res_offline = day_office.fetch_stock_tickers(["AAPL", "NVDA"])
            self.assertEqual(res_offline, [])


if __name__ == "__main__":
    unittest.main()
