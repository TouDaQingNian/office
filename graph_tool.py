#!/usr/bin/env python3
"""Small, dependency-free helpers for calling Microsoft Graph.

The module deliberately keeps transport separate from request construction so
applications can test their Graph integration without making network calls.
"""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import dataclass
from typing import Any, Iterator, Mapping, Protocol, Sequence
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen


GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


class GraphError(RuntimeError):
    """Base class for Graph client errors."""


class GraphAPIError(GraphError):
    """An HTTP or Graph JSON error response."""

    def __init__(self, status: int, message: str, code: str | None = None):
        self.status = status
        self.code = code
        super().__init__(f"Microsoft Graph returned HTTP {status}: {message}")


@dataclass(frozen=True)
class GraphResponse:
    """The useful parts of a Graph response, including pagination metadata."""

    status: int
    data: Any
    next_link: str | None = None


class ResponseLike(Protocol):
    status: int

    def read(self) -> bytes: ...

    def __enter__(self) -> "ResponseLike": ...

    def __exit__(self, *args: Any) -> None: ...


def build_request(
    path: str,
    access_token: str,
    *,
    method: str = "GET",
    query: Mapping[str, str] | None = None,
    body: Mapping[str, Any] | Sequence[Any] | None = None,
) -> Request:
    """Build an authenticated Graph request without sending it.

    ``path`` may be a relative Graph path such as ``/me`` or an absolute
    ``https://graph.microsoft.com/...`` URL (useful for ``@odata.nextLink``).
    """

    if not access_token.strip():
        raise ValueError("access_token must not be empty")
    if path.startswith("http://") or path.startswith("https://"):
        url = path
    else:
        url = f"{GRAPH_BASE_URL}/{path.lstrip('/')}"

    if query:
        from urllib.parse import urlencode

        separator = "&" if "?" in url else "?"
        url = f"{url}{separator}{urlencode(query)}"

    payload = None
    headers = {
        "Accept": "application/json",
        "Authorization": f"Bearer {access_token}",
    }
    if body is not None:
        payload = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    return Request(url, data=payload, headers=headers, method=method.upper())


def parse_response(status: int, raw_body: bytes | str) -> GraphResponse:
    """Parse a Graph JSON response and raise a useful error for Graph errors."""

    text = raw_body.decode("utf-8") if isinstance(raw_body, bytes) else raw_body
    try:
        data = json.loads(text) if text else None
    except json.JSONDecodeError as exc:
        raise GraphError("Microsoft Graph returned invalid JSON") from exc

    if status >= 400:
        error = data.get("error", {}) if isinstance(data, dict) else {}
        message = error.get("message", "unknown error")
        code = error.get("code")
        raise GraphAPIError(status, message, code)

    next_link = data.get("@odata.nextLink") if isinstance(data, dict) else None
    return GraphResponse(status=status, data=data, next_link=next_link)


def send(request: Request, *, timeout: float = 30.0) -> GraphResponse:
    """Send one request using the standard library and parse its response."""

    try:
        with urlopen(request, timeout=timeout) as response:
            return parse_response(response.status, response.read())
    except HTTPError as exc:
        return parse_response(exc.code, exc.read())
    except URLError as exc:
        raise GraphError(f"could not reach Microsoft Graph: {exc.reason}") from exc


def paginate(
    path: str,
    access_token: str,
    *,
    query: Mapping[str, str] | None = None,
    timeout: float = 30.0,
    max_pages: int | None = None,
) -> Iterator[GraphResponse]:
    """Yield every page from a Graph collection response.

    Graph returns the next page in ``@odata.nextLink``. The URL is treated as
    opaque and followed exactly as returned by Graph. ``max_pages`` is an
    optional safety limit; repeated next links always raise ``GraphError``.
    """

    if max_pages is not None and max_pages < 1:
        raise ValueError("max_pages must be at least 1")

    request = build_request(path, access_token, query=query)
    visited: set[str] = set()
    page_count = 0
    while True:
        if request.full_url in visited:
            raise GraphError(f"Microsoft Graph returned a repeated nextLink: {request.full_url}")
        visited.add(request.full_url)
        response = send(request, timeout=timeout)
        page_count += 1
        yield response

        if not response.next_link:
            return
        if max_pages is not None and page_count >= max_pages:
            return
        request = build_request(response.next_link, access_token)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Make one Microsoft Graph request")
    parser.add_argument("path", help="Graph path, for example /me or /users")
    parser.add_argument("--token", required=True, help="OAuth 2.0 access token")
    parser.add_argument("--method", default="GET", help="HTTP method (default: GET)")
    args = parser.parse_args(argv)
    try:
        response = send(build_request(args.path, args.token, method=args.method))
    except GraphError as exc:
        print(str(exc), file=sys.stderr)
        return 1
    print(json.dumps(response.data, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
