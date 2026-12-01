#!/usr/bin/env python3
"""Regression and integration tests for Daytrader Excel export (report.py + office_app.py)."""

import http.client
import json
import os
import re
import shutil
import sys
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from _load import ROOT, load

if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import office_app as day_office

report_mod = load("trader-reporter", "report")


class TestDaytraderReporterAndExport(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.trader_dir = os.path.join(self.tmpdir, "trader")
        os.makedirs(os.path.join(self.trader_dir, "state"), exist_ok=True)
        self.history_path = os.path.join(self.trader_dir, "trade_history.json")
        self.excel_path = os.path.join(self.trader_dir, "Resumen_Ejecutivo_Trading.xlsx")

        with open(os.path.join(self.trader_dir, "config.json"), "w", encoding="utf-8") as fh:
            json.dump({"budget": 100.0, "paper": True}, fh)
        with open(os.path.join(self.trader_dir, "portfolio.json"), "w", encoding="utf-8") as fh:
            json.dump({"cash": 100.0, "portfolio_value": 100.0, "positions": []}, fh)
        with open(os.path.join(self.trader_dir, "orders.json"), "w", encoding="utf-8") as fh:
            json.dump(
                {
                    "orders": [
                        {
                            "symbol": "AAPL",
                            "side": "buy",
                            "qty": 1,
                            "type": "market",
                            "plan": {"entry": 180.0, "stop": 178.0, "target": 184.0, "max_loss": 2.0, "setup": "orb"},
                            "why": "Breakout test",
                        }
                    ]
                },
                fh,
            )

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_generate_excel_succeeds_from_default_paths(self):
        with patch.object(report_mod, "TRADER_DIR", self.trader_dir), \
             patch.object(report_mod, "DEFAULT_HISTORY_PATH", self.history_path, create=True), \
             patch.object(report_mod, "DEFAULT_EXCEL_PATH", self.excel_path):
            written = report_mod.generate_excel(self.excel_path)

        self.assertTrue(os.path.exists(written))
        wb = load_workbook(written)
        self.assertIn("Resumen Ejecutivo", wb.sheetnames)
        self.assertIn("Bitacora de Operaciones", wb.sheetnames)

    def test_generate_excel_handles_null_setup_and_bare_filename(self):
        with open(self.history_path, "w", encoding="utf-8") as fh:
            json.dump(
                [
                    {
                        "created_at": "2026-11-29T10:00:00Z",
                        "symbol": "NVDA",
                        "side": "BUY",
                        "qty": 1.0,
                        "entry": 140.0,
                        "stop": 138.0,
                        "target": 144.0,
                        "risk_usd": 2.0,
                        "setup": None,
                        "status": None,
                        "mode": None,
                        "notes": None,
                    }
                ],
                fh,
            )
        with open(os.path.join(self.trader_dir, "orders.json"), "w", encoding="utf-8") as fh:
            json.dump({"orders": []}, fh)

        old_cwd = os.getcwd()
        try:
            os.chdir(self.tmpdir)
            with patch.object(report_mod, "TRADER_DIR", self.trader_dir), \
                 patch.object(report_mod, "DEFAULT_HISTORY_PATH", self.history_path, create=True):
                written = report_mod.generate_excel("bare_report.xlsx")
            self.assertTrue(os.path.exists(os.path.join(self.tmpdir, "bare_report.xlsx")))
            self.assertTrue(os.path.exists(written))
        finally:
            os.chdir(old_cwd)

    def test_generate_excel_locked_target_writes_timestamped_copy(self):
        real_replace = os.replace

        def fail_target_replace(src, dst):
            if os.path.abspath(dst) == os.path.abspath(self.excel_path):
                raise PermissionError(13, "Permission denied", dst)
            return real_replace(src, dst)

        with patch.object(report_mod, "TRADER_DIR", self.trader_dir), \
             patch.object(report_mod, "DEFAULT_HISTORY_PATH", self.history_path, create=True), \
             patch.object(report_mod.os, "replace", side_effect=fail_target_replace):
            written = report_mod.generate_excel(self.excel_path)

        self.assertTrue(os.path.exists(written))
        self.assertNotEqual(os.path.abspath(written), os.path.abspath(self.excel_path))
        wb = load_workbook(written)
        self.assertIn("Resumen Ejecutivo", wb.sheetnames)

    def test_open_excel_and_export_excel_http_endpoints(self):
        server = day_office.ThreadingHTTPServer(("127.0.0.1", 0), day_office.DayTraderOfficeHandler)
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        opened = []

        def fake_startfile(path):
            opened.append(path)

        try:
            with patch.object(day_office, "TRADER_DIR", self.trader_dir), \
                 patch.object(day_office, "EXCEL_PATH", self.excel_path), \
                 patch.object(day_office, "is_interactive_desktop", return_value=True, create=True), \
                 patch.object(day_office.os, "startfile", side_effect=fake_startfile, create=True):
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
                conn.request("GET", "/")
                r_home = conn.getresponse()
                html = r_home.read().decode("utf-8")
                self.assertEqual(r_home.status, 200)
                token = re.search(r'<meta name="csrf-token" content="([^"]+)"', html).group(1)

                conn.request(
                    "POST",
                    "/api/open-excel",
                    body=b"{}",
                    headers={"Content-Type": "application/json", "X-CSRF-Token": token},
                )
                r_open = conn.getresponse()
                data = json.loads(r_open.read().decode("utf-8"))
                self.assertEqual(r_open.status, 200)
                self.assertTrue(data.get("ok"), f"Expected open-excel ok=True, got: {data}")
                self.assertTrue(data.get("opened_locally"), f"Expected opened_locally=True, got: {data}")
                self.assertTrue(opened, "Expected os.startfile to be called on generated workbook")
                self.assertTrue(opened[0].endswith(".xlsx"))
                self.assertTrue(os.path.exists(opened[0]))

                # Also test direct download endpoint
                conn.request("GET", "/api/export-excel")
                r_dl = conn.getresponse()
                body = r_dl.read()
                self.assertEqual(r_dl.status, 200)
                self.assertIn("spreadsheetml.sheet", r_dl.getheader("Content-Type", ""))
                self.assertTrue(body.startswith(b"PK"), "Expected valid .xlsx ZIP stream")
                conn.close()
        finally:
            server.shutdown()
            server.server_close()

    def test_open_excel_isolated_desktop_skips_startfile_and_downloads_exact_file(self):
        from trader import common as day_common

        self.assertTrue(
            hasattr(day_common, "is_interactive_desktop"),
            "Expected trader.common.is_interactive_desktop helper",
        )
        with patch.object(day_common, "get_windows_desktop_info", return_value=("WinSta0", "Default")):
            self.assertTrue(day_common.is_interactive_desktop())
        with patch.object(day_common, "get_windows_desktop_info", return_value=("WinSta0", "exebox-HIDDEN")):
            self.assertFalse(day_common.is_interactive_desktop())

        server = day_office.ThreadingHTTPServer(("127.0.0.1", 0), day_office.DayTraderOfficeHandler)
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        opened = []

        try:
            with patch.object(day_office, "TRADER_DIR", self.trader_dir), \
                 patch.object(day_office, "EXCEL_PATH", self.excel_path), \
                 patch.object(day_office, "is_interactive_desktop", return_value=False, create=True), \
                 patch.object(day_office.os, "startfile", side_effect=opened.append, create=True):
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
                conn.request("GET", "/")
                html = conn.getresponse().read().decode("utf-8")
                token = re.search(r'<meta name="csrf-token" content="([^"]+)"', html).group(1)

                conn.request(
                    "POST",
                    "/api/open-excel",
                    body=b"{}",
                    headers={"Content-Type": "application/json", "X-CSRF-Token": token},
                )
                r_open = conn.getresponse()
                data = json.loads(r_open.read().decode("utf-8"))
                self.assertEqual(r_open.status, 200)
                self.assertTrue(data.get("ok"), f"Expected ok=True, got: {data}")
                self.assertIs(data.get("opened_locally"), False, f"Expected opened_locally=False, got: {data}")
                self.assertEqual(opened, [], "os.startfile MUST NOT run inside isolated/hidden desktops")
                dl_url = data.get("download_url", "")
                self.assertTrue(dl_url.startswith("/api/export-excel?file="), f"Expected file download URL, got: {dl_url}")

                conn.request("GET", dl_url)
                r_dl = conn.getresponse()
                body = r_dl.read()
                self.assertEqual(r_dl.status, 200)
                self.assertIn("spreadsheetml.sheet", r_dl.getheader("Content-Type", ""))
                self.assertTrue(body.startswith(b"PK"))

                conn.request("GET", "/api/export-excel?file=..\\config.json")
                r_bad = conn.getresponse()
                r_bad.read()
                self.assertEqual(r_bad.status, 400)
                conn.close()
        finally:
            server.shutdown()
            server.server_close()


if __name__ == "__main__":
    unittest.main()
