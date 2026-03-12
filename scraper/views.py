import os
import json
import queue
import threading
import time
from pathlib import Path
from django.shortcuts import render
from django.http import StreamingHttpResponse, JsonResponse, FileResponse, Http404
from django.conf import settings
from django.views.decorators.csrf import csrf_exempt
from .core import run_scraper

JOBS = {}


def index(request):
    exports_dir = Path(settings.MEDIA_ROOT) / "exports"
    exports_dir.mkdir(parents=True, exist_ok=True)
    files = []
    for f in sorted(exports_dir.glob("leadpulse_*.xlsx"), key=os.path.getmtime, reverse=True):
        files.append({
            "name":     f.name,
            "size":     f"{f.stat().st_size / 1024:.1f} KB",
            "modified": time.strftime("%d %b %Y, %H:%M", time.localtime(f.stat().st_mtime)),
        })
    return render(request, "scraper/index.html", {"files": files})


@csrf_exempt
def start_scrape(request):
    if request.method != "POST":
        return JsonResponse({"error": "POST required"}, status=405)

    data      = json.loads(request.body)
    category  = data.get("category", "").strip()
    city      = data.get("city", "").strip()
    max_pages = int(data.get("max_pages", 5))

    if not category or not city:
        return JsonResponse({"error": "Category and city are required."}, status=400)

    safe_cat    = "".join(c if c.isalnum() else "_" for c in category)
    safe_city   = "".join(c if c.isalnum() else "_" for c in city)
    exports_dir = Path(settings.MEDIA_ROOT) / "exports"
    exports_dir.mkdir(parents=True, exist_ok=True)
    filename    = f"leadpulse_{safe_cat}_{safe_city}.xlsx"
    output_path = str(exports_dir / filename)

    job_id       = f"{safe_cat}_{safe_city}_{int(time.time())}"
    log_queue    = queue.Queue()
    cancel_event = threading.Event()

    JOBS[job_id] = {
        "queue":    log_queue,
        "status":   "running",
        "filepath": output_path,
        "filename": filename,
        "cancel":   cancel_event,
    }

    t = threading.Thread(
        target=run_scraper,
        args=(category, city, max_pages, output_path, log_queue, cancel_event),
        daemon=True,
    )
    t.start()
    return JsonResponse({"job_id": job_id})


@csrf_exempt
def cancel_scrape(request, job_id):
    if job_id not in JOBS:
        return JsonResponse({"error": "Job not found"}, status=404)
    job = JOBS[job_id]
    job["cancel"].set()
    job["status"] = "cancelled"
    job["queue"].put(("LOG", "⚠  Cancellation requested — stopping after current request..."))
    job["queue"].put(("CANCELLED", ""))
    return JsonResponse({"ok": True})


def stream_logs(request, job_id):
    if job_id not in JOBS:
        def err():
            yield f"data: {json.dumps({'type':'error','text':'Job not found'})}\n\n"
        resp = StreamingHttpResponse(err(), content_type="text/event-stream")
        resp["Cache-Control"] = "no-cache"
        resp["X-Accel-Buffering"] = "no"
        return resp

    def event_stream():
        job = JOBS[job_id]
        q   = job["queue"]
        # Immediate first event so browser knows it's connected
        yield f"data: {json.dumps({'type':'connected'})}\n\n"

        while True:
            try:
                msg_type, msg = q.get(timeout=20)
                if msg_type == "LOG":
                    yield f"data: {json.dumps({'type':'log','text':msg})}\n\n"
                elif msg_type == "DONE":
                    yield f"data: {json.dumps({'type':'done','filename':job['filename']})}\n\n"
                    job["status"] = "done"
                    break
                elif msg_type == "ERROR":
                    yield f"data: {json.dumps({'type':'error','text':msg})}\n\n"
                    job["status"] = "error"
                    break
                elif msg_type == "CANCELLED":
                    yield f"data: {json.dumps({'type':'cancelled'})}\n\n"
                    break
            except queue.Empty:
                # Heartbeat — keeps the SSE connection alive without hop-by-hop headers
                yield f"data: {json.dumps({'type':'ping'})}\n\n"

    # NOTE: Do NOT add 'Connection' header — it's hop-by-hop and crashes Django's WSGI dev server
    resp = StreamingHttpResponse(event_stream(), content_type="text/event-stream")
    resp["Cache-Control"]     = "no-cache"
    resp["X-Accel-Buffering"] = "no"
    return resp


def download_file(request, filename):
    exports_dir = Path(settings.MEDIA_ROOT) / "exports"
    filepath    = exports_dir / filename
    if not filepath.exists():
        raise Http404("File not found")
    return FileResponse(
        open(filepath, "rb"),
        as_attachment=True,
        filename=filename,
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
