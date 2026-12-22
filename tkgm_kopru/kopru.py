"""Chrome'daki açık TKGM oturumuna yerel sorgu köprüsü.

Kullanım:
    from tkgm_kopru import sorgula
    sonuc = sorgula(mahalle_id=153952, ada="", parsel=2620)

GUI uygulamalarında sorgula() fonksiyonunu arka plan iş parçacığında çağırın.
Bearer bilgisi bu Python modülüne aktarılmaz.
"""
from __future__ import annotations

import json
import queue
import threading
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Callable

_HOST = "127.0.0.1"
_PORT = 8765
_jobs: queue.Queue[dict[str, Any]] = queue.Queue()
_waiters: dict[str, dict[str, Any]] = {}
_lock = threading.Lock()
_server: ThreadingHTTPServer | None = None
_server_thread: threading.Thread | None = None


class _Handler(BaseHTTPRequestHandler):
    def log_message(self, *_: Any) -> None:
        return

    def _send(self, code: int, data: dict[str, Any]) -> None:
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Vary", "Origin")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        requested_headers = self.headers.get("Access-Control-Request-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Headers", requested_headers)
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Max-Age", "600")
        self.send_header("Vary", "Origin, Access-Control-Request-Headers, Access-Control-Request-Private-Network")
        self.end_headers()

    def do_GET(self) -> None:
        if self.path.startswith("/durum"):
            self._send(200, {"ok": True, "service": "TKGM local bridge"})
            return
        if self.path.startswith("/bekleyen"):
            try:
                job = _jobs.get(timeout=20)
            except queue.Empty:
                self._send(200, {"ok": True, "job": None})
                return
            self._send(200, {"ok": True, "job": job})
            return
        self._send(404, {"ok": False, "error": "Not found"})

    def do_POST(self) -> None:
        if self.path.split("?", 1)[0] != "/sonuc":
            self._send(404, {"ok": False, "error": "Not found"})
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            job_id = str(payload.get("jobId", ""))
            with _lock:
                waiter = _waiters.pop(job_id, None)
            if waiter is None:
                self._send(404, {"ok": False, "error": "Bekleyen sorgu bulunamadı"})
                return
            waiter["result"] = payload.get("result")
            waiter["event"].set()
            self._send(200, {"ok": True})
        except Exception as exc:
            self._send(400, {"ok": False, "error": str(exc)})


def _start_server() -> None:
    global _server, _server_thread
    if _server is not None:
        return
    server = ThreadingHTTPServer((_HOST, _PORT), _Handler)
    server.daemon_threads = True
    _server = server
    _server_thread = threading.Thread(target=server.serve_forever, name="TKGM-Kopru", daemon=True)
    _server_thread.start()


class TkgmKopru:
    def __init__(self, timeout: float = 90.0) -> None:
        self.timeout = timeout
        _start_server()

    def sorgula(self, mahalle_id: int | str, ada: int | str | None, parsel: int | str) -> dict[str, Any]:
        _start_server()
        job_id = str(uuid.uuid4())
        waiter = {"event": threading.Event(), "result": None}
        with _lock:
            _waiters[job_id] = waiter
        _jobs.put({
            "jobId": job_id,
            "mahalleId": str(mahalle_id).strip(),
            "ada": "" if ada is None else str(ada).strip(),
            "parsel": str(parsel).strip()
        })
        if not waiter["event"].wait(self.timeout):
            with _lock:
                _waiters.pop(job_id, None)
            raise TimeoutError(
                "TKGM sorgusu zaman aşımına uğradı. Chrome'da TKGM sekmesinin açık "
                "olduğunu ve eklentinin etkin olduğunu kontrol edin."
            )
        result = waiter["result"]
        if not isinstance(result, dict):
            raise RuntimeError("Eklentiden geçersiz yanıt alındı.")
        if not result.get("ok"):
            raise RuntimeError(result.get("error", "TKGM sorgusu başarısız."))
        return result.get("data", result)

    def sorgula_async(
        self,
        mahalle_id: int | str,
        ada: int | str | None,
        parsel: int | str,
        callback: Callable[[dict[str, Any] | None, Exception | None], None]
    ) -> threading.Thread:
        def run() -> None:
            try:
                callback(self.sorgula(mahalle_id, ada, parsel), None)
            except Exception as exc:
                callback(None, exc)
        thread = threading.Thread(target=run, name="TKGM-Sorgu", daemon=True)
        thread.start()
        return thread


_default = TkgmKopru()


def sorgula(mahalle_id: int | str, ada: int | str | None, parsel: int | str, timeout: float = 90.0) -> dict[str, Any]:
    return TkgmKopru(timeout=timeout).sorgula(mahalle_id, ada, parsel)


def sorgula_async(
    mahalle_id: int | str,
    ada: int | str | None,
    parsel: int | str,
    callback: Callable[[dict[str, Any] | None, Exception | None], None],
    timeout: float = 90.0
) -> threading.Thread:
    return TkgmKopru(timeout=timeout).sorgula_async(mahalle_id, ada, parsel, callback)
