from __future__ import annotations

import base64
import json
import os
import traceback
from typing import Any

from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, JSONResponse
from starlette.datastructures import UploadFile

import perform_display as dashboard


MAX_UPLOAD_BYTES = 800 * 1024 * 1024

app = FastAPI(title="组合净值与策略回测", version="1.0.0")


@app.get("/", response_class=HTMLResponse)
async def index() -> str:
    return dashboard.HTML


@app.get("/health")
async def health() -> dict[str, bool]:
    return {"ok": True}


@app.post("/api/analyze")
async def analyze(request: Request) -> JSONResponse:
    try:
        length = int(request.headers.get("content-length", "0"))
        if length > MAX_UPLOAD_BYTES:
            raise dashboard.AppError("上传文件过大，请控制在 800MB 以内。")

        payload = await request_payload(request)
        result = dashboard.analyze_payload(payload)
        return JSONResponse(result)
    except dashboard.AppError as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
    except Exception as exc:
        traceback.print_exc()
        return JSONResponse({"ok": False, "error": f"服务端异常：{exc}"}, status_code=500)


async def request_payload(request: Request) -> dict[str, Any]:
    content_type = request.headers.get("content-type", "").lower()
    if "application/json" in content_type:
        data = await request.json()
        if not isinstance(data, dict):
            raise dashboard.AppError("请求内容格式不正确。")
        return data

    if "multipart/form-data" in content_type:
        form = await request.form()
        options_text = str(form.get("options") or "{}")
        try:
            options = json.loads(options_text)
        except json.JSONDecodeError as exc:
            raise dashboard.AppError("options 不是合法 JSON。") from exc
        if not isinstance(options, dict):
            raise dashboard.AppError("options 必须是 JSON 对象。")

        file = form.get("file")
        if not isinstance(file, UploadFile):
            raise dashboard.AppError("请上传资金量表格。")

        strategy_file = form.get("strategyFile")
        payload: dict[str, Any] = {
            "fileName": file.filename or "",
            "fileBase64": await upload_to_base64(file),
            "strategyFileName": "",
            "strategyFileBase64": "",
            "options": options,
        }
        if isinstance(strategy_file, UploadFile) and strategy_file.filename:
            payload["strategyFileName"] = strategy_file.filename
            payload["strategyFileBase64"] = await upload_to_base64(strategy_file)
        return payload

    raise dashboard.AppError("请求 Content-Type 需要是 application/json 或 multipart/form-data。")


async def upload_to_base64(file: UploadFile) -> str:
    raw = await file.read()
    if len(raw) > MAX_UPLOAD_BYTES:
        raise dashboard.AppError("上传文件过大，请控制在 800MB 以内。")
    return base64.b64encode(raw).decode("ascii")


if __name__ == "__main__":
    import uvicorn

    host = os.environ.get("HOST", "0.0.0.0")
    port = int(os.environ.get("PORT", "8501"))
    uvicorn.run("app:app", host=host, port=port, reload=False)
