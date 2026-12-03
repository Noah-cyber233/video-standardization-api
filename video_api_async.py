"""MP4 metadata async task API (local integration prototype).

Start on Ubuntu: python -m uvicorn video_api_async:app --host 127.0.0.1 --port 8001
"""
from __future__ import annotations

import json
import os
import shutil
import threading
import uuid
import zipfile
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path, PurePosixPath
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, UploadFile, Response
from fastapi.responses import FileResponse

from video_metadata import HEADERS, VIDEO_EXTENSIONS, parse_filename, parse_folders, write_xlsx

app = FastAPI(title="MP4视频元数据异步标准化接口", version="2.2.0")
WORK_ROOT = Path(os.environ.get("VIDEO_API_WORK_ROOT", str(Path.home() / "video_standardization" / "tasks"))).expanduser().resolve()
# Only permit server-side directory mode inside this explicitly configured path.
ALLOWED_INPUT_ROOT = Path(os.environ.get("VIDEO_API_ALLOWED_ROOT", str(Path.home() / "video_standardization" / "data"))).expanduser().resolve()
WORK_ROOT.mkdir(parents=True, exist_ok=True)
MAX_UPLOAD_BYTES = 2 * 1024 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 5 * 1024 * 1024 * 1024
MAX_FILES = 50000
WORKERS = ThreadPoolExecutor(max_workers=2)
TASKS: dict[str, dict] = {}
LOCK = threading.Lock()


class TaskCancelled(Exception):
    """Cooperative cancellation at safe checkpoints."""


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def task_public(t: dict) -> dict:
    return {k: v for k, v in t.items() if not k.startswith("_")}


def public_task(task_id: str) -> dict:
    with LOCK:
        t = TASKS.get(task_id)
        if t is None:
            raise HTTPException(status_code=404, detail="任务不存在或服务已经重启")
        return task_public(t)


def check_cancel(task_id: str) -> None:
    with LOCK:
        if TASKS[task_id]["_cancel_event"].is_set():
            raise TaskCancelled()


def mark_cancelled(task_id: str) -> None:
    with LOCK:
        task = TASKS[task_id]
        task.update(status="cancelled", summary=None, error=None, downloadUrl=None,
                    updatedAt=utc_now())
    # The uploaded input is kept for diagnosis; any result is removed.
    job_root = WORK_ROOT / task_id
    (job_root / "视频数据标准化结果.zip").unlink(missing_ok=True)
    shutil.rmtree(job_root / "output", ignore_errors=True)


def extract_zip_safely(zip_path: Path, dest: Path, task_id: str) -> None:
    """Validate archive and extract with cancellation checks during file copying."""
    with zipfile.ZipFile(zip_path) as z:
        infos = z.infolist()
        if len(infos) > MAX_FILES:
            raise ValueError("ZIP 内条目数量超过限制")
        if sum(i.file_size for i in infos) > MAX_UNCOMPRESSED_BYTES:
            raise ValueError("ZIP 解压后大小超过限制")
        for info in infos:
            check_cancel(task_id)
            raw = info.filename.replace("\\", "/")
            p = PurePosixPath(raw)
            if p.is_absolute() or ".." in p.parts or not raw or ":" in raw.split("/")[0]:
                raise ValueError("ZIP 包含非法路径")
            if (info.external_attr >> 16) & 0o170000 == 0o120000:
                raise ValueError("ZIP 不允许符号链接")
            target = dest.joinpath(*p.parts).resolve()
            if not target.is_relative_to(dest.resolve()):
                raise ValueError("ZIP 包含越界路径")
        for info in infos:
            check_cancel(task_id)
            p = PurePosixPath(info.filename.replace("\\", "/"))
            target = dest.joinpath(*p.parts)
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with z.open(info) as src, target.open("wb") as out:
                while True:
                    check_cancel(task_id)
                    chunk = src.read(1024 * 1024)
                    if not chunk:
                        break
                    out.write(chunk)


def build_records_cancellable(root: Path, task_id: str) -> list[dict]:
    """Same field extraction and duplicate-ID rules as video_metadata.build_records."""
    files = []
    for path in root.rglob("*"):
        check_cancel(task_id)
        if path.is_file() and path.suffix.lower() in VIDEO_EXTENSIONS:
            files.append(path)
    check_cancel(task_id)
    files.sort(key=lambda p: str(p.relative_to(root)).casefold())
    counts = defaultdict(int)
    records = []
    for file in files:
        check_cancel(task_id)
        relative = file.relative_to(root)
        folders = parse_folders(relative.parts[:-1])
        source_id, start, end, ok = parse_filename(file)
        if source_id != "未知":
            suffix_no = counts[source_id]
            video_id = source_id if suffix_no == 0 else f"{source_id}_{suffix_no:03d}"
            counts[source_id] += 1
        else:
            video_id = f"UNKNOWN_{len(records)+1:06d}"
        status = "完整" if ok and all(v != "未知" for v in folders.values()) else "信息缺失或异常"
        records.append({
            "video_id": video_id,
            "source_id": source_id,
            **folders,
            "start_time": start,
            "end_time": end,
            "file_name": file.name,
            "relative_path": str(relative),
            "video_path": str(file.resolve()),
            "status": status,
            "video_link": str(file.resolve()),
        })
    return records


def process_task(task_id: str) -> None:
    try:
        with LOCK:
            task = TASKS[task_id]
            if task["_cancel_event"].is_set():
                raise TaskCancelled()
            task.update(status="running", updatedAt=utc_now())
            info = dict(task)
        job_root = Path(info["_job_root"])
        root = Path(info["_root_dir"]) if info["_mode"] == "directory" else job_root / "input"
        if info["_mode"] == "zip":
            root.mkdir(exist_ok=True)
            extract_zip_safely(Path(info["_upload_path"]), root, task_id)
            children = list(root.iterdir())
            if len(children) == 1 and children[0].is_dir():
                root = children[0]
        check_cancel(task_id)
        if not root.is_dir():
            raise FileNotFoundError("视频根目录不存在")
        records = build_records_cancellable(root, task_id)
        check_cancel(task_id)
        if info["_mode"] == "zip":
            for r in records:
                r["video_link"] = "未知"
        counts = Counter(r["source_id"] for r in records if r["source_id"] != "未知")
        summary = {
            "total_videos": len(records),
            "complete_videos": sum(r["status"] == "完整" for r in records),
            "incomplete_videos": sum(r["status"] != "完整" for r in records),
            "duplicate_source_ids": sum(v - 1 for v in counts.values() if v > 1),
            "input_mode": info["_mode"],
            "video_links_available": info["_mode"] == "directory",
        }
        data = {
            "tableHeader": dict(HEADERS),
            "summary": summary,
            "records": [{key: r.get(key, "未知") for key, _ in HEADERS} for r in records],
            "note": "每条记录对应 ZIP 或目录中的一个视频文件名条目；空占位文件仅用于目录索引联调，不能计为真实视频。ZIP 模式的链接设为未知。",
        }
        out = job_root / "output"
        out.mkdir(exist_ok=True)
        excel = out / "视频数据汇总.xlsx"
        js = out / "视频数据汇总.json"
        # write_xlsx() is not interruptible internally; cancellation is checked immediately after.
        check_cancel(task_id)
        write_xlsx(records, excel)
        check_cancel(task_id)
        js.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        check_cancel(task_id)
        bundle = job_root / "视频数据标准化结果.zip"
        with zipfile.ZipFile(bundle, "w", compression=zipfile.ZIP_STORED) as z:
            for f in (js, excel):
                check_cancel(task_id)
                z.write(f, arcname=f.name)
        # Atomic decision: never publish a result after cancellation was requested.
        with LOCK:
            t = TASKS[task_id]
            if t["_cancel_event"].is_set():
                raise TaskCancelled()
            t.update(status="completed", summary=summary, error=None,
                     downloadUrl=f"/api/v1/video/result/{task_id}", updatedAt=utc_now())
    except TaskCancelled:
        mark_cancelled(task_id)
    except Exception as exc:
        with LOCK:
            cancelled = TASKS[task_id]["_cancel_event"].is_set()
            if not cancelled:
                TASKS[task_id].update(status="failed", error=f"{type(exc).__name__}: {str(exc)[:300]}",
                                      updatedAt=utc_now())
        if cancelled:
            mark_cancelled(task_id)


@app.post("/api/v1/video/extract", status_code=202)
async def submit_task(
    file: Optional[UploadFile] = File(None, description="输入 ZIP 文件，file 与 rootDir 二选一"),
    rootDir: Optional[str] = Form(None, description="Ubuntu 服务器目录；须位于 VIDEO_API_ALLOWED_ROOT 内，仅用于联调"),
    requestIdentifier: Optional[str] = Form(None),
):
    if bool(file) == bool(rootDir and rootDir.strip()):
        raise HTTPException(status_code=400, detail="必须且只能提供 file（ZIP）或 rootDir（本地目录）")
    if file and not (file.filename or "").lower().endswith(".zip"):
        raise HTTPException(status_code=400, detail="仅支持 ZIP 上传")
    if rootDir:
        candidate = Path(rootDir).expanduser()
        if not candidate.is_absolute() or not candidate.is_dir():
            raise HTTPException(status_code=400, detail="rootDir 必须是 Ubuntu 上存在的绝对目录")
        if not candidate.resolve().is_relative_to(ALLOWED_INPUT_ROOT):
            raise HTTPException(status_code=403, detail="rootDir 不在服务器允许访问的数据目录内")
    task_id = uuid.uuid4().hex
    job_root = WORK_ROOT / task_id
    job_root.mkdir(parents=True, exist_ok=False)
    mode = "zip" if file else "directory"
    upload_path = None
    if file:
        upload_path = job_root / "upload.zip"
        n = 0
        try:
            with upload_path.open("wb") as target:
                while chunk := await file.read(1024 * 1024):
                    n += len(chunk)
                    if n > MAX_UPLOAD_BYTES:
                        raise HTTPException(status_code=413, detail="上传 ZIP 超出演示大小限制")
                    target.write(chunk)
        except Exception:
            shutil.rmtree(job_root, ignore_errors=True)
            raise
        finally:
            await file.close()
    event = threading.Event()
    with LOCK:
        TASKS[task_id] = {
            "taskId": task_id, "requestIdentifier": requestIdentifier or task_id,
            "status": "pending", "createdAt": utc_now(), "updatedAt": utc_now(),
            "summary": None, "error": None, "downloadUrl": None,
            "_job_root": str(job_root), "_upload_path": str(upload_path) if upload_path else None,
            "_root_dir": str(Path(rootDir).resolve()) if rootDir else None, "_mode": mode,
            "_cancel_event": event, "_future": None,
        }
    future = WORKERS.submit(process_task, task_id)
    with LOCK:
        TASKS[task_id]["_future"] = future
    return {"code": 202, "message": "Task accepted", "data": public_task(task_id)}


@app.get("/api/v1/video/task/{task_id}")
def get_task(task_id: str):
    return {"code": 200, "message": "Task status", "data": public_task(task_id)}


@app.delete("/api/v1/video/task/{task_id}")
def cancel_task(task_id: str, response: Response):
    with LOCK:
        task = TASKS.get(task_id)
        if task is None:
            raise HTTPException(status_code=404, detail="任务不存在或服务已经重启")
        status = task["status"]
        if status == "cancelled":
            return {"code": 200, "message": "Task already cancelled", "data": task_public(task)}
        if status in ("completed", "failed"):
            raise HTTPException(status_code=409, detail=f"任务已处于 {status} 状态，无法取消")
        task["_cancel_event"].set()
        future = task.get("_future")
        stopped_before_start = bool(future is not None and future.cancel())
        task["status"] = "cancelled" if stopped_before_start else "cancelling"
        task["updatedAt"] = utc_now()
        payload = task_public(task)
    if stopped_before_start:
        mark_cancelled(task_id)
        payload = public_task(task_id)
    response.status_code = 200 if stopped_before_start else 202
    return {"code": response.status_code,
            "message": "Task cancelled" if stopped_before_start else "Cancellation requested",
            "data": payload}


@app.get("/api/v1/video/result/{task_id}")
def get_result(task_id: str):
    t = public_task(task_id)
    if t["status"] == "cancelled" or t["status"] == "cancelling":
        raise HTTPException(status_code=409, detail="任务已取消或正在取消，无法下载结果")
    if t["status"] != "completed":
        raise HTTPException(status_code=409, detail="结果尚未生成，请先查询任务状态")
    bundle = WORK_ROOT / task_id / "视频数据标准化结果.zip"
    if not bundle.is_file():
        raise HTTPException(status_code=404, detail="结果文件不存在")
    return FileResponse(bundle, media_type="application/zip", filename="视频数据标准化结果.zip")
