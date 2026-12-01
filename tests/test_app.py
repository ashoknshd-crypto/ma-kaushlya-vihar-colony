import base64
import io
import json
import os
import shutil
import tempfile
import threading
import unittest
from http.server import ThreadingHTTPServer
from urllib.error import HTTPError
from urllib.request import Request, urlopen

import openpyxl

from app import db
from app.excel_sync import export_flats_to_excel, load_workspace_excels, parse_excel_workbook
from app.server import ColonyRequestHandler

WORKSPACE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class ColonySheetTests(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="colonysheet_test_")
        self.db_path = os.path.join(self.tmp_dir, "test_colony.db")
        self.orig_db_path = None

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_load_all_9_excel_blocks(self):
        records = load_workspace_excels(WORKSPACE_DIR, default_amount=500, billing_month="2026-11")
        self.assertEqual(len(records), 512)

        by_flat = {r["flat_no"]: r for r in records}
        # Block A standard column mapping
        self.assertEqual(by_flat["A-101"]["flat_owner"], "DINESH AGRAWAL")
        self.assertEqual(by_flat["A-101"]["renter_family"], "LALIT KUMAR")
        self.assertEqual(by_flat["A-101"]["no_of_family"], 4)
        self.assertEqual(by_flat["A-101"]["family_mobile"], "8319504075")
        self.assertEqual(by_flat["A-101"]["occupancy_type"], "RENTER_FAMILY")

        # Block D & A swapped columns (MOBILE NO. vs NO. OF FAMLY) normalized cleanly
        for r in records:
            self.assertLessEqual(r["no_of_family"], 30, f"Bad family count on {r['flat_no']}")
            if r["family_mobile"] and r["family_mobile"] != "?":
                self.assertGreater(len(r["family_mobile"]), 5, f"Bad family mobile on {r['flat_no']}: {r['family_mobile']}")
        self.assertEqual(by_flat["D-501"]["family_mobile"], "9479110000")
        self.assertEqual(by_flat["D-501"]["no_of_family"], 3)
        self.assertEqual(by_flat["A-206"]["family_mobile"], "9977546922")
        self.assertEqual(by_flat["A-206"]["no_of_family"], 2)

        # Vacant flat in Block A
        self.assertEqual(by_flat["A-102"]["occupancy_type"], "VACANT")
        self.assertEqual(by_flat["A-102"]["maintenance_status"], "EXEMPT")

        # Note with Hindi text preserved in Block C
        self.assertIn("खाली", by_flat["C-105"]["remarks"])

        # Maintenance last 6 months pending detection in Block E
        self.assertEqual(by_flat["E-106"]["pending_months"], 6)

    def test_db_and_http_api_roundtrip(self):
        from app import server as srv

        count = db.init_db(self.db_path, WORKSPACE_DIR)
        self.assertEqual(count, 512)

        prev_db = srv.DB_PATH
        srv.DB_PATH = self.db_path
        httpd = ThreadingHTTPServer(("127.0.0.1", 0), ColonyRequestHandler)
        port = httpd.server_address[1]
        thread = threading.Thread(target=httpd.serve_forever, daemon=True)
        thread.start()
        try:
            base = f"http://127.0.0.1:{port}"

            # Bootstrap check
            with urlopen(f"{base}/api/bootstrap?block=ALL") as resp:
                boot = json.loads(resp.read().decode("utf-8"))
            self.assertEqual(len(boot["flats"]), 512)
            self.assertEqual(boot["summaries"]["overall"]["total"], 512)

            # Unauthenticated PATCH blocked
            a101 = next(f for f in boot["flats"] if f["flat_no"] == "A-101")
            req_unauth = Request(
                f"{base}/api/flats/{a101['id']}",
                data=json.dumps({"maintenance_status": "PAID"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="PATCH",
            )
            with self.assertRaises(HTTPError) as ctx:
                urlopen(req_unauth)
            self.assertEqual(ctx.exception.code, 403)

            # Authenticated PATCH succeeds and updates audit + summary
            req_auth = Request(
                f"{base}/api/flats/{a101['id']}",
                data=json.dumps({"maintenance_status": "PAID", "payment_mode": "UPI"}).encode("utf-8"),
                headers={"Content-Type": "application/json", "X-Admin-Pin": "1234"},
                method="PATCH",
            )
            with urlopen(req_auth) as resp:
                patched = json.loads(resp.read().decode("utf-8"))
            self.assertEqual(patched["flat"]["maintenance_status"], "PAID")
            self.assertEqual(patched["flat"]["pending_months"], 0)
            self.assertEqual(patched["summaries"]["overall"]["maint_paid_count"], 1)

            # Export Excel and re-parse it cleanly
            with urlopen(f"{base}/api/export/excel?block=A") as resp:
                xlsx_bytes = resp.read()
            wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
            self.assertEqual(wb.sheetnames, ["BLOCK-A"])
            reparsed = parse_excel_workbook(io.BytesIO(xlsx_bytes), block_hint="A")
            self.assertEqual(len(reparsed), 64)
            ra101 = next(r for r in reparsed if r["flat_no"] == "A-101")
            self.assertEqual(ra101["maintenance_status"], "PAID")

            # Upload Excel import API
            b64 = base64.b64encode(xlsx_bytes).decode("ascii")
            req_imp = Request(
                f"{base}/api/import/excel",
                data=json.dumps(
                    {"filename": "BLOCK-A.xlsx", "content_base64": b64, "block_hint": "A"}
                ).encode("utf-8"),
                headers={"Content-Type": "application/json", "X-Admin-Pin": "1234"},
                method="POST",
            )
            with urlopen(req_imp) as resp:
                imp_res = json.loads(resp.read().decode("utf-8"))
            self.assertEqual(imp_res["parsed"], 64)
            self.assertEqual(imp_res["stats"]["updated"], 64)
        finally:
            httpd.shutdown()
            httpd.server_close()
            srv.DB_PATH = prev_db

    def test_live_excel_database_sync(self):
        db.init_db(self.db_path, WORKSPACE_DIR)
        sync_dir = os.path.join(self.tmp_dir, "excel_db")
        os.makedirs(sync_dir, exist_ok=True)
        try:
            status = db.configure_excel_sync(self.db_path, sync_dir)
            self.assertTrue(status["ok"])
            master_path = os.path.join(sync_dir, "Colony_Master_Database.xlsx")
            self.assertTrue(os.path.isfile(master_path))
            self.assertTrue(os.path.isfile(os.path.join(sync_dir, "Synced_Block_Excels", "BLOCK-A.xlsx")))

            wb = openpyxl.load_workbook(master_path)
            self.assertIn("SUMMARY", wb.sheetnames)
            self.assertIn("BLOCK-A", wb.sheetnames)
            wb.close()

            # Modify A-101 in DB and force sync -> verify master Excel updates cleanly
            flats = db.list_flats(self.db_path, "A")
            a101 = next(f for f in flats if f["flat_no"] == "A-101")
            db.update_flat(self.db_path, a101["id"], {"maintenance_status": "PAID", "remarks": "Synced OK"})
            db.sync_excel_now(self.db_path, sync_dir, "A")

            parsed = parse_excel_workbook(master_path)
            self.assertEqual(len(parsed), 512)
            p_a101 = next(r for r in parsed if r["flat_no"] == "A-101")
            self.assertEqual(p_a101["maintenance_status"], "PAID")
            self.assertEqual(p_a101["remarks"], "Synced OK")

            # Edit master Excel directly and reload back into DB (2-way sync)
            wb2 = openpyxl.load_workbook(master_path)
            ws_a = wb2["BLOCK-A"]
            for r in range(3, ws_a.max_row + 1):
                if ws_a.cell(r, 2).value == "A-101":
                    ws_a.cell(r, 22, "Edited in Excel")
                    break
            wb2.save(master_path)
            wb2.close()

            rel = db.reload_master_excel(self.db_path, sync_dir)
            self.assertEqual(rel["parsed"], 512)
            a101_after = next(f for f in db.list_flats(self.db_path, "A") if f["flat_no"] == "A-101")
            self.assertEqual(a101_after["remarks"], "Edited in Excel")
        finally:
            db.disable_excel_sync(self.db_path)


if __name__ == "__main__":
    unittest.main()
