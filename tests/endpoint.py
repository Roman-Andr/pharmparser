"""A real HTTP server standing in for the tabletka.by price API.

Tests used to fake the network with ``aioresponses``, which works by reaching into
aiohttp's internals — so it broke outright on aiohttp 3.14 with no released fix.
Serving real HTTP on localhost instead costs a few milliseconds per test and
exercises the client the way production does: real sockets, real status codes,
real headers.

It serves the two routes the client uses, with the live API's contract:

* ``POST /api/drug-availability/drugs-by-pharmacy/`` — a JSON body naming
  ``pharmacyId``, ``pageNumber`` and ``limitRows``; answers ``countAll`` and that
  page's slice of ``data``.
* ``GET /api/pharmacy/display/<slug>`` — the pharmacy's details, ``id`` included.

Like the live API, both answer 403 to a request without an ``Origin`` header.
Responses are chosen from the request's own fields rather than from a queue, so
the fan-out's concurrency cannot make a test flaky.
"""

from __future__ import annotations

import json
import threading
from collections.abc import Iterator, Mapping
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any

from pydantic import BaseModel, ConfigDict

PRICES_PATH = "/api/drug-availability/drugs-by-pharmacy/"
LOOKUP_PATH = "/api/pharmacy/display/"


class ReceivedRequest(BaseModel):
    """One request the endpoint was sent."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    method: str
    path: str
    headers: Mapping[str, str]
    body: Mapping[str, Any]

    @property
    def pharmacy_id(self) -> str:
        return str(self.body.get("pharmacyId", ""))

    @property
    def page(self) -> int:
        return int(self.body.get("pageNumber", 0))


class _PriceList(BaseModel):
    model_config = ConfigDict(extra="forbid")

    items: list[dict[str, Any]]
    count_all: int | None = None


class FakeEndpoint:
    """Serves the price API's contract over real HTTP."""

    def __init__(self) -> None:
        self.requests: list[ReceivedRequest] = []
        self._lists: dict[str, _PriceList] = {}
        self._default: _PriceList | None = None
        self._slugs: dict[str, int] = {}
        self._status: int | None = None
        self._transient: list[int] = []
        self._lock = threading.Lock()
        self._server: ThreadingHTTPServer | None = None

    # -- configuring -----------------------------------------------------------

    def serve(self, pharmacy_id: str, items: list[dict[str, Any]], count_all: int | None = None) -> None:
        """Answer requests for one pharmacy with ``items``.

        ``count_all`` overrides the reported total, to exercise pagination without
        building thousands of items.
        """
        self._lists[pharmacy_id] = _PriceList(items=items, count_all=count_all)

    def serve_all(self, items: list[dict[str, Any]], count_all: int | None = None) -> None:
        """Answer every pharmacy the same way."""
        self._default = _PriceList(items=items, count_all=count_all)

    def slug(self, slug: str, pharmacy_id: int) -> None:
        """Let ``slug`` resolve to ``pharmacy_id``."""
        self._slugs[slug] = pharmacy_id

    def fail(self, status: int = 500) -> None:
        """Answer everything with ``status`` from now on."""
        self._status = status

    def fail_next(self, status: int, times: int = 1) -> None:
        """Fail the next ``times`` requests, then behave normally again."""
        self._transient.extend([status] * times)

    # -- running ---------------------------------------------------------------

    @property
    def origin(self) -> str:
        assert self._server is not None, "the endpoint is not running"
        host, port = self._server.server_address[:2]
        return f"http://{host!s}:{port}"

    @property
    def url(self) -> str:
        return self.origin + PRICES_PATH

    @property
    def price_requests(self) -> list[ReceivedRequest]:
        return [request for request in self.requests if request.path == PRICES_PATH]

    def _handle(self, request: ReceivedRequest) -> tuple[int, Any]:
        with self._lock:
            self.requests.append(request)
            if self._transient:
                return self._transient.pop(0), {"error": "transient"}
            if self._status is not None:
                return self._status, {"error": "configured failure"}

        if "Origin" not in request.headers:
            return 403, {"success": False, "error": "Forbidden"}

        if request.method == "GET" and request.path.startswith(LOOKUP_PATH):
            key = request.path.removeprefix(LOOKUP_PATH).strip("/")
            pharmacy_id = int(key) if key.isdigit() else self._slugs.get(key)
            if pharmacy_id is None:
                return 404, f"Аптека с идентификатором '{key}' не найдена"
            return 200, {"id": pharmacy_id, "name": f"Аптека {pharmacy_id}", "slug": key}

        if request.method == "POST" and request.path == PRICES_PATH:
            price_list = self._lists.get(request.pharmacy_id, self._default)
            if price_list is None:
                # What the live API does for an unknown id.
                return 200, {"countAll": 0, "data": [], "countInPage": 0}
            size = int(request.body.get("limitRows", 10))
            start = (request.page - 1) * size
            data = price_list.items[start : start + size]
            count = len(price_list.items) if price_list.count_all is None else price_list.count_all
            return 200, {"countAll": count, "data": data, "countInPage": len(data)}

        return 404, {"error": "no such route"}


class _Handler(BaseHTTPRequestHandler):
    endpoint: FakeEndpoint

    protocol_version = "HTTP/1.1"

    def _dispatch(self, method: str) -> None:
        length = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(length).decode("utf-8") if length else ""
        body = json.loads(raw) if raw else {}
        status, payload = self.endpoint._handle(
            ReceivedRequest(method=method, path=self.path, headers=dict(self.headers.items()), body=body)
        )
        encoded = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def do_GET(self) -> None:
        self._dispatch("GET")

    def do_POST(self) -> None:
        self._dispatch("POST")

    def log_message(self, *args: object) -> None:
        """Silence the default stderr access log."""


def running_endpoint() -> Iterator[FakeEndpoint]:
    """Start a :class:`FakeEndpoint` on a free port for the duration of a test."""
    endpoint = FakeEndpoint()
    handler = type("BoundHandler", (_Handler,), {"endpoint": endpoint})
    with ThreadingHTTPServer(("127.0.0.1", 0), handler) as server:
        endpoint._server = server
        # serve_forever polls at 0.5s by default, which each test would pay on teardown.
        thread = threading.Thread(target=server.serve_forever, kwargs={"poll_interval": 0.01}, daemon=True)
        thread.start()
        try:
            yield endpoint
        finally:
            server.shutdown()
            thread.join(timeout=5)
