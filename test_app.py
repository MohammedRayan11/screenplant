import io
import os
import shutil
import sys
import unittest
import zipfile

from PIL import Image

sys.path.insert(0, os.path.dirname(__file__))
import app as screenplant


class ScreenPlantApiTests(unittest.TestCase):
    def setUp(self):
        self.tmp = os.path.join(os.path.dirname(__file__), "_test_runtime")
        shutil.rmtree(self.tmp, ignore_errors=True)
        os.makedirs(self.tmp, exist_ok=True)
        base = self.tmp
        screenplant.SQLITE_FILE = os.path.join(base, "test.sqlite3")
        screenplant.DB_FILE = os.path.join(base, "missing.json")
        screenplant.UPLOADS_DIR = os.path.join(base, "uploads")
        screenplant.GENERATED_DIR = os.path.join(base, "generated")
        screenplant.TEMPLATES_DIR = os.path.join(base, "templates")
        screenplant.BACKUPS_DIR = os.path.join(base, "backups")
        for path in [screenplant.UPLOADS_DIR, screenplant.GENERATED_DIR, screenplant.TEMPLATES_DIR, screenplant.BACKUPS_DIR]:
            os.makedirs(path, exist_ok=True)
        screenplant.rate_bucket.clear()
        screenplant.app.config.update(TESTING=True, SECRET_KEY="test-secret")
        self.client = screenplant.app.test_client()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def login(self):
        rv = self.client.post("/api/auth/login", json={"username": "admin", "password": "admin123"})
        self.assertEqual(rv.status_code, 200)
        return rv.get_json()["csrf_token"]

    def create_school(self, token):
        rv = self.client.post(
            "/api/schools",
            json={"name": "LTM", "type": "Company"},
            headers={"X-CSRF-Token": token},
        )
        self.assertEqual(rv.status_code, 201)
        return rv.get_json()["id"]

    def tiny_png(self):
        img = Image.new("RGB", (8, 8), "white")
        buf = io.BytesIO()
        img.save(buf, "PNG")
        buf.seek(0)
        return buf

    def test_admin_api_requires_login(self):
        rv = self.client.get("/api/submissions")
        self.assertEqual(rv.status_code, 401)

    def test_custom_field_is_not_forced_into_name(self):
        token = self.login()
        school_id = self.create_school(token)
        rv = self.client.post("/api/submissions", data={"school_id": school_id, "Text": "mohammed rayan"})
        self.assertEqual(rv.status_code, 201)
        rv = self.client.get("/api/submissions", headers={"X-CSRF-Token": token})
        self.assertEqual(rv.status_code, 200)
        sub = rv.get_json()[0]
        self.assertEqual(sub["name"], "")
        self.assertEqual(sub["extra_fields"], {"Text": "mohammed rayan"})
        self.assertEqual(sub["unique_id"], "mohammed rayan")

    def test_bad_image_upload_is_rejected(self):
        token = self.login()
        school_id = self.create_school(token)
        rv = self.client.post(
            "/api/submissions",
            data={
                "school_id": school_id,
                "Name": "Rayan",
                "photo": (io.BytesIO(b"not-an-image"), "photo.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(rv.status_code, 400)

    def test_delete_and_restore_submission(self):
        token = self.login()
        school_id = self.create_school(token)
        rv = self.client.post("/api/submissions", data={"school_id": school_id, "Text": "restore me"})
        sub_id = rv.get_json()["id"]
        rv = self.client.delete(f"/api/submissions/{sub_id}", headers={"X-CSRF-Token": token})
        self.assertEqual(rv.status_code, 200)
        deleted = self.client.get("/api/deleted", headers={"X-CSRF-Token": token}).get_json()
        self.assertEqual(len(deleted), 1)
        rv = self.client.post(f"/api/deleted/{deleted[0]['id']}/restore", json={}, headers={"X-CSRF-Token": token})
        self.assertEqual(rv.status_code, 200)
        subs = self.client.get("/api/submissions", headers={"X-CSRF-Token": token}).get_json()
        self.assertEqual(len(subs), 1)
        self.assertEqual(subs[0]["id"], sub_id)

    @unittest.skipUnless(screenplant.OPENPYXL_OK, "openpyxl is required for school bundle export")
    def test_school_bundle_contains_excel_and_photos_folder(self):
        token = self.login()
        school_id = self.create_school(token)
        rv = self.client.post(
            "/api/submissions",
            data={
                "school_id": school_id,
                "Name": "Rayan",
                "Roll No": "A001",
                "photo": (self.tiny_png(), "rayan.png"),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(rv.status_code, 201)

        rv = self.client.get(f"/api/export/school-bundle?school_id={school_id}")
        self.assertEqual(rv.status_code, 200)
        self.assertEqual(rv.mimetype, "application/zip")

        with zipfile.ZipFile(io.BytesIO(rv.data)) as zf:
            names = zf.namelist()
        self.assertIn("LTM/data.xlsx", names)
        self.assertIn("LTM/README.txt", names)
        self.assertTrue(any(name.startswith("LTM/photos/") and name.endswith(".png") for name in names))


if __name__ == "__main__":
    unittest.main()
