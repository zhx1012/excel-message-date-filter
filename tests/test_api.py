import unittest

from fastapi.testclient import TestClient

from main import app


class ApiTests(unittest.TestCase):
    def test_app_serves_local_processing_assets_with_restrictive_policy(self) -> None:
        with TestClient(app) as client:
            page_response = client.get("/")
            worker_response = client.get("/static/processor-worker.js")
            library_response = client.get("/static/vendor/xlsx.full.min.js")

        self.assertEqual(page_response.status_code, 200)
        self.assertIn("本地处理", page_response.text)
        self.assertEqual(worker_response.status_code, 200)
        self.assertEqual(library_response.status_code, 200)
        self.assertIn("connect-src 'none'", page_response.headers["content-security-policy"])

    def test_server_has_no_workbook_upload_or_result_routes(self) -> None:
        with TestClient(app) as client:
            inspect_response = client.post("/api/inspect")
            filter_response = client.post("/api/filter")
            result_response = client.get("/api/results/test/download")

        self.assertEqual(inspect_response.status_code, 404)
        self.assertEqual(filter_response.status_code, 404)
        self.assertEqual(result_response.status_code, 404)

    def test_health_endpoint_remains_available(self) -> None:
        with TestClient(app) as client:
            response = client.get("/api/health")

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json(), {"status": "ok"})


if __name__ == "__main__":
    unittest.main()
