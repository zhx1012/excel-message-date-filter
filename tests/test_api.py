import io
import json
import unittest
from datetime import datetime

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from main import app


def make_excel(rows: list[list[object]]) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "留言"
    for row in rows:
        worksheet.append(row)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


class ApiTests(unittest.TestCase):
    def test_public_page_and_health_endpoint_need_no_credentials(self) -> None:
        with TestClient(app) as client:
            page_response = client.get("/")
            health_response = client.get("/api/health")

        self.assertEqual(page_response.status_code, 200)
        self.assertIn("text/html", page_response.headers["content-type"])
        self.assertEqual(health_response.status_code, 200)
        self.assertEqual(health_response.json(), {"status": "ok"})

    def test_multiple_files_return_separate_downloads(self) -> None:
        first_workbook = make_excel(
            [
                ["留言时间", "留言内容"],
                [datetime(2024, 12, 1, 9, 0), "第一份，首日"],
                [datetime(2024, 12, 8, 9, 0), "第一份，范围外"],
            ]
        )
        second_workbook = make_excel(
            [
                ["留言时间", "留言内容"],
                [datetime(2024, 12, 7, 23, 59), "第二份，末日"],
                [datetime(2024, 11, 30, 23, 59), "第二份，范围外"],
            ]
        )
        selections = [
            [{"sheet_index": 0, "header_row": 1, "date_column_index": 0}],
            [{"sheet_index": 0, "header_row": 1, "date_column_index": 0}],
        ]

        with TestClient(app) as client:
            inspect_response = client.post(
                "/api/inspect",
                files=[
                    ("files", ("第一份.xlsx", first_workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                    ("files", ("第二份.xlsx", second_workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                ],
            )
            self.assertEqual(inspect_response.status_code, 200)
            self.assertEqual(len(inspect_response.json()["files"]), 2)

            filter_response = client.post(
                "/api/filter",
                data={
                    "start_date": "2024-12-01T09:00:00",
                    "end_date": "2024-12-07T23:59:00",
                    "selections": json.dumps(selections, ensure_ascii=False),
                },
                files=[
                    ("files", ("第一份.xlsx", first_workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                    ("files", ("第二份.xlsx", second_workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                ],
            )
            self.assertEqual(filter_response.status_code, 200)
            results = filter_response.json()["results"]
            self.assertEqual(len(results), 2)
            self.assertEqual([result["record_count"] for result in results], [1, 1])
            self.assertNotEqual(results[0]["download_url"], results[1]["download_url"])

            for result, expected_message in zip(results, ("第一份，首日", "第二份，末日")):
                download_response = client.get(result["download_url"])
                self.assertEqual(download_response.status_code, 200)
                self.assertTrue(result["download_filename"].endswith("_筛选结果.xlsx"))
                output = load_workbook(io.BytesIO(download_response.content), data_only=True)
                self.assertEqual(output.active.cell(row=2, column=2).value, expected_message)
                self.assertEqual(output.active.max_row, 2)

    def test_filter_endpoint_accepts_exact_datetime_boundaries(self) -> None:
        workbook = make_excel(
            [
                ["留言时间", "留言内容"],
                [datetime(2024, 12, 1, 9, 59, 59), "开始前一秒"],
                [datetime(2024, 12, 1, 10, 0, 0), "开始时刻"],
                [datetime(2024, 12, 1, 11, 30, 0), "结束时刻"],
                [datetime(2024, 12, 1, 11, 30, 1), "结束后一秒"],
            ]
        )
        selections = [{"sheet_index": 0, "header_row": 1, "date_column_index": 0}]

        with TestClient(app) as client:
            response = client.post(
                "/api/filter",
                data={
                    "start_date": "2024-12-01T10:00:00",
                    "end_date": "2024-12-01T11:30:00",
                    "selections": json.dumps([selections]),
                },
                files=[
                    (
                        "files",
                        ("时刻范围.xlsx", workbook, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                    )
                ],
            )
            self.assertEqual(response.status_code, 200)
            result = response.json()["results"][0]
            self.assertEqual(result["record_count"], 2)
            download_response = client.get(result["download_url"])

        output = load_workbook(io.BytesIO(download_response.content), data_only=True)
        self.assertEqual(output.active.cell(row=2, column=2).value, "开始时刻")
        self.assertEqual(output.active.cell(row=3, column=2).value, "结束时刻")


if __name__ == "__main__":
    unittest.main()
