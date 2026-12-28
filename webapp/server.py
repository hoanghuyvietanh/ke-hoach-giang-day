"""Starlette web application server for Ivy Nordic Weekly Teaching Plan Generator."""

from __future__ import annotations

import io
import os
import re
import urllib.parse
import zipfile
from pathlib import Path
from typing import Any

import uvicorn
from starlette.applications import Starlette
from starlette.requests import Request
from starlette.responses import FileResponse, JSONResponse, Response
from starlette.routing import Mount, Route
from starlette.staticfiles import StaticFiles

from excel_exporter import generate_multi_week_xlsx, generate_single_week_xlsx
from parsers import (
    DEFAULT_GSHEET_URL,
    DEFAULT_PORI_DIR,
    SUBJECT_CATALOG,
    build_default_week_plan,
    fetch_gsheet_bytes,
    parse_gsheet_workbook,
    parse_uploaded_curriculum_files,
    scan_local_pori_dir,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"


def _safe_filename(name: str, ext: str = ".xlsx") -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]+', "-", (name or "KeHoachGiangDay").strip())
    cleaned = re.sub(r"\s+", "-", cleaned).strip("-")
    if not cleaned:
        cleaned = "KeHoachGiangDay"
    if not cleaned.lower().endswith(ext):
        cleaned += ext
    return cleaned


def _download_headers(filename: str) -> dict[str, str]:
    ascii_fallback = re.sub(r"[^\x20-\x7E]", "_", filename)
    encoded = urllib.parse.quote(filename)
    return {
        "Content-Disposition": (
            f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}'
        )
    }


async def index(request: Request) -> FileResponse:
    return FileResponse(STATIC_DIR / "index.html")


async def api_defaults(request: Request) -> JSONResponse:
    return JSONResponse(
        {
            "default_gsheet_url": DEFAULT_GSHEET_URL,
            "default_pori_dir": DEFAULT_PORI_DIR if os.path.isdir(DEFAULT_PORI_DIR) else "",
            "subject_catalog": SUBJECT_CATALOG,
        }
    )


async def api_gsheet_fetch(request: Request) -> JSONResponse:
    try:
        body = await request.json()
        url = body.get("url", "").strip()
        raw = fetch_gsheet_bytes(url)
        parsed = parse_gsheet_workbook(raw)
        return JSONResponse({"ok": True, "source": url, "data": parsed})
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_gsheet_upload(request: Request) -> JSONResponse:
    try:
        form = await request.form()
        upload = form.get("file")
        if upload is None:
            return JSONResponse({"ok": False, "error": "Chưa chọn file Excel (.xlsx)."}, status_code=400)
        raw = await upload.read()
        parsed = parse_gsheet_workbook(raw)
        return JSONResponse({"ok": True, "source": upload.filename, "data": parsed})
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_pori_scan(request: Request) -> JSONResponse:
    try:
        body = await request.json()
        dir_path = (body.get("dir_path") or "").strip()
        if not dir_path:
            return JSONResponse({"ok": False, "error": "Vui lòng nhập đường dẫn thư mục."}, status_code=400)
        themes = scan_local_pori_dir(dir_path)
        if not themes:
            return JSONResponse(
                {"ok": False, "error": f"Không tìm thấy file .docx nào trong thư mục: {dir_path}"},
                status_code=404,
            )
        return JSONResponse({"ok": True, "source": dir_path, "themes": themes})
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_pori_upload(request: Request) -> JSONResponse:
    try:
        form = await request.form()
        uploads = form.getlist("files")
        if not uploads:
            return JSONResponse(
                {"ok": False, "error": "Chưa chọn file .docx hoặc .zip nào."},
                status_code=400,
            )
        file_tuples: list[tuple[str, bytes]] = []
        rel_paths = form.getlist("relative_paths")
        for idx, up in enumerate(uploads):
            rel = str(rel_paths[idx]) if idx < len(rel_paths) and rel_paths[idx] else (up.filename or "file.docx")
            data = await up.read()
            file_tuples.append((rel, data))
        themes = parse_uploaded_curriculum_files(file_tuples)
        if not themes:
            return JSONResponse(
                {"ok": False, "error": "Không tìm thấy file .docx hợp lệ trong các tệp đã tải lên."},
                status_code=400,
            )
        return JSONResponse(
            {
                "ok": True,
                "source": f"Đã tải lên {len(file_tuples)} tệp",
                "themes": themes,
            }
        )
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_plan_build(request: Request) -> JSONResponse:
    try:
        body: dict[str, Any] = await request.json()
        plan = build_default_week_plan(
            theme=body.get("theme"),
            ece_week=body.get("ece_week"),
            week_number=int(body.get("week_number", 1)),
            class_name=body.get("class_name", "Pori"),
            teachers=body.get(
                "teachers", "1. Hoàng Nhật Hà\n2. Hoàng Thị Nam\n3. Lừu Thị Trà"
            ),
            ece_vn_header=body.get("ece_vn_header", "ECE class with Ms. Quỳnh"),
            ece_foreign_header=body.get("ece_foreign_header", "ECE class with Mr. Max"),
            ece_practice_header=body.get("ece_practice_header", "ECE Practice"),
        )
        return JSONResponse({"ok": True, "plan": plan})
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_export_xlsx(request: Request) -> Response:
    try:
        body = await request.json()
        plan = body.get("plan")
        if not isinstance(plan, dict):
            return JSONResponse({"ok": False, "error": "Thiếu dữ liệu kế hoạch tuần."}, status_code=400)
        xlsx_bytes = generate_single_week_xlsx(plan)
        default_name = (
            f"{plan.get('class_name', 'Pori')}-Tuan{plan.get('week_number', 1)}-"
            f"{plan.get('theme_abbrev', 'KHGD')}.xlsx"
        )
        filename = _safe_filename(body.get("filename") or default_name, ".xlsx")
        return Response(
            content=xlsx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=_download_headers(filename),
        )
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_export_multi_xlsx(request: Request) -> Response:
    try:
        body = await request.json()
        plans = body.get("plans")
        if not isinstance(plans, list) or not plans:
            return JSONResponse({"ok": False, "error": "Thiếu danh sách kế hoạch tuần."}, status_code=400)
        xlsx_bytes = generate_multi_week_xlsx(plans)
        first = plans[0]
        default_name = (
            f"{first.get('class_name', 'Pori')}-4Tuan-{first.get('theme_abbrev', 'KHGD')}.xlsx"
        )
        filename = _safe_filename(body.get("filename") or default_name, ".xlsx")
        return Response(
            content=xlsx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=_download_headers(filename),
        )
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


async def api_export_zip(request: Request) -> Response:
    try:
        body = await request.json()
        plans = body.get("plans")
        if not isinstance(plans, list) or not plans:
            return JSONResponse({"ok": False, "error": "Thiếu danh sách kế hoạch tuần."}, status_code=400)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for idx, plan in enumerate(plans):
                xlsx_bytes = generate_single_week_xlsx(plan)
                fn = _safe_filename(
                    f"{plan.get('class_name', 'Pori')}-Tuan{plan.get('week_number', idx + 1)}-"
                    f"{plan.get('theme_abbrev', 'KHGD')}.xlsx",
                    ".xlsx",
                )
                zf.writestr(fn, xlsx_bytes)
        first = plans[0]
        zip_name = _safe_filename(
            body.get("filename")
            or f"{first.get('class_name', 'Pori')}-4Tuan-{first.get('theme_abbrev', 'KHGD')}.zip",
            ".zip",
        )
        return Response(
            content=buf.getvalue(),
            media_type="application/zip",
            headers=_download_headers(zip_name),
        )
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)


routes = [
    Route("/", index),
    Route("/api/defaults", api_defaults, methods=["GET"]),
    Route("/api/gsheet/fetch", api_gsheet_fetch, methods=["POST"]),
    Route("/api/gsheet/upload", api_gsheet_upload, methods=["POST"]),
    Route("/api/pori/scan", api_pori_scan, methods=["POST"]),
    Route("/api/pori/upload", api_pori_upload, methods=["POST"]),
    Route("/api/plan/build", api_plan_build, methods=["POST"]),
    Route("/api/export/xlsx", api_export_xlsx, methods=["POST"]),
    Route("/api/export/multi-xlsx", api_export_multi_xlsx, methods=["POST"]),
    Route("/api/export/zip", api_export_zip, methods=["POST"]),
    Mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static"),
]

app = Starlette(routes=routes)

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8080"))
    host = os.environ.get("HOST", "127.0.0.1")
    print(f"Kế Hoạch Giảng Dạy Web App running at http://{host}:{port}")
    uvicorn.run(app, host=host, port=port, log_level="info")
