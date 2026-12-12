from __future__ import annotations

import asyncio
import json
import re
import secrets
import shutil
import tempfile
import threading
import time
from contextlib import asynccontextmanager, suppress
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from excel_processor import (
    ExcelProcessingError,
    filter_workbook,
    inspect_workbook,
    read_workbook,
)


MAX_FILES_PER_REQUEST = 20
MAX_UPLOAD_BYTES = 25 * 1024 * 1024
RESULT_TTL_SECONDS = 60 * 60
RESULTS_ROOT = Path(tempfile.gettempdir()) / "ai-lead-filter" / "results"
STATIC_ROOT = Path(__file__).parent / "static"


@dataclass
class SavedResult:
    path: Path
    filename: str
    created_at: float


saved_results: dict[str, SavedResult] = {}
results_lock = threading.Lock()


def _remove_expired_results() -> None:
    now = time.time()
    expired: list[SavedResult] = []
    with results_lock:
        for token, result in list(saved_results.items()):
            if now - result.created_at >= RESULT_TTL_SECONDS:
                expired.append(result)
                del saved_results[token]

    for result in expired:
        shutil.rmtree(result.path.parent, ignore_errors=True)


async def _cleanup_loop() -> None:
    while True:
        await asyncio.to_thread(_remove_expired_results)
        await asyncio.sleep(300)


def _clear_result_storage() -> None:
    RESULTS_ROOT.mkdir(parents=True, exist_ok=True)
    for entry in RESULTS_ROOT.iterdir():
        if entry.is_dir():
            shutil.rmtree(entry, ignore_errors=True)
        else:
            entry.unlink(missing_ok=True)
    with results_lock:
        saved_results.clear()


@asynccontextmanager
async def lifespan(_: FastAPI):
    _clear_result_storage()
    cleanup_task = asyncio.create_task(_cleanup_loop())
    try:
        yield
    finally:
        cleanup_task.cancel()
        with suppress(asyncio.CancelledError):
            await cleanup_task
        await asyncio.to_thread(_clear_result_storage)


app = FastAPI(
    title="留言日期筛选台",
    description="按日期范围筛选 Excel 留言，并逐个下载筛选结果。",
    version="1.0.0",
    lifespan=lifespan,
)
app.mount("/static", StaticFiles(directory=STATIC_ROOT), name="static")


@app.get("/")
def home() -> FileResponse:
    return FileResponse(STATIC_ROOT / "index.html")


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/inspect")
def inspect_files(
    files: list[UploadFile] = File(...),
) -> dict[str, Any]:
    _validate_file_count(files)
    inspected_files: list[dict[str, Any]] = []

    for file_index, upload in enumerate(files):
        filename = _safe_input_filename(upload.filename)
        try:
            content = _read_upload(upload)
            workbook = read_workbook(filename, content)
            inspected_files.append(
                {
                    "file_index": file_index,
                    "filename": filename,
                    "sheets": inspect_workbook(workbook),
                }
            )
        except ExcelProcessingError as error:
            inspected_files.append(
                {
                    "file_index": file_index,
                    "filename": filename,
                    "error": str(error),
                }
            )
    return {"files": inspected_files}


@app.post("/api/filter")
def filter_files(
    files: list[UploadFile] = File(...),
    start_date: datetime = Form(...),
    end_date: datetime = Form(...),
    selections: str = Form(...),
) -> dict[str, Any]:
    _validate_file_count(files)
    if start_date > end_date:
        raise HTTPException(status_code=422, detail="开始时间不能晚于结束时间。")

    try:
        selection_by_file = json.loads(selections)
    except json.JSONDecodeError as error:
        raise HTTPException(status_code=400, detail="工作表设置格式无效。") from error
    if not isinstance(selection_by_file, list) or len(selection_by_file) != len(files):
        raise HTTPException(status_code=400, detail="工作表设置与上传文件不匹配。")

    _remove_expired_results()
    results: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []

    for file_index, upload in enumerate(files):
        filename = _safe_input_filename(upload.filename)
        try:
            content = _read_upload(upload)
            workbook = read_workbook(filename, content)
            selected_sheets = _parse_selections(
                selection_by_file[file_index], len(workbook.sheets)
            )
            result_bytes, summary = filter_workbook(
                workbook, selected_sheets, start_date, end_date
            )
            result_filename = _result_filename(filename)
            token = _save_result(result_bytes, result_filename)
            results.append(
                {
                    "file_index": file_index,
                    "source_filename": filename,
                    "download_filename": result_filename,
                    "download_url": f"/api/results/{token}/download",
                    **summary,
                }
            )
        except ExcelProcessingError as error:
            errors.append(
                {
                    "file_index": file_index,
                    "filename": filename,
                    "message": str(error),
                }
            )

    return {"results": results, "errors": errors}


@app.get("/api/results/{token}/download")
def download_result(
    token: str,
) -> FileResponse:
    _remove_expired_results()
    with results_lock:
        result = saved_results.get(token)
    if result is None or not result.path.is_file():
        raise HTTPException(status_code=404, detail="文件已过期，请重新筛选。")

    return FileResponse(
        result.path,
        filename=result.filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Cache-Control": "no-store"},
    )


def _validate_file_count(files: list[UploadFile]) -> None:
    if not files:
        raise HTTPException(status_code=422, detail="请先选择 Excel 文件。")
    if len(files) > MAX_FILES_PER_REQUEST:
        raise HTTPException(
            status_code=413,
            detail=f"一次最多上传 {MAX_FILES_PER_REQUEST} 个文件。",
        )


def _read_upload(upload: UploadFile) -> bytes:
    content = upload.file.read(MAX_UPLOAD_BYTES + 1)
    if len(content) > MAX_UPLOAD_BYTES:
        raise ExcelProcessingError("单个文件不能超过 25 MB。")
    if not content:
        raise ExcelProcessingError("文件内容为空。")
    return content


def _safe_input_filename(filename: str | None) -> str:
    original = (filename or "未命名文件").replace("\\", "/").split("/")[-1]
    return original or "未命名文件"


def _result_filename(source_filename: str) -> str:
    stem = Path(source_filename).stem
    safe_stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem).strip(" .")
    safe_stem = safe_stem[:100] or "留言表格"
    return f"{safe_stem}_筛选结果.xlsx"


def _save_result(content: bytes, filename: str) -> str:
    token = secrets.token_urlsafe(32)
    result_directory = RESULTS_ROOT / token
    result_directory.mkdir(parents=True, exist_ok=False)
    result_path = result_directory / "result.xlsx"
    temporary_path = result_directory / "result.tmp"
    temporary_path.write_bytes(content)
    temporary_path.replace(result_path)
    with results_lock:
        saved_results[token] = SavedResult(
            path=result_path,
            filename=filename,
            created_at=time.time(),
        )
    return token


def _parse_selections(value: Any, sheet_count: int) -> list[dict[str, Any]]:
    if not isinstance(value, list):
        raise ExcelProcessingError("工作表设置无效，请重新检查文件后再试。")
    if not value:
        raise ExcelProcessingError("请至少选择一个工作表进行筛选。")

    normalized: list[dict[str, Any]] = []
    seen_sheet_indexes: set[int] = set()
    for selection in value:
        if not isinstance(selection, dict):
            raise ExcelProcessingError("工作表设置无效，请重新检查文件后再试。")
        sheet_index = selection.get("sheet_index")
        if (
            isinstance(sheet_index, bool)
            or not isinstance(sheet_index, int)
            or sheet_index < 0
            or sheet_index >= sheet_count
            or sheet_index in seen_sheet_indexes
        ):
            raise ExcelProcessingError("工作表选择无效，请重新检查文件后再试。")
        seen_sheet_indexes.add(sheet_index)
        normalized.append(
            {
                "sheet_index": sheet_index,
                "header_row": selection.get("header_row"),
                "date_column_index": selection.get("date_column_index"),
            }
        )
    return normalized
