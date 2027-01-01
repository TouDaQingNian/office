#!/usr/bin/env python3
"""Small, dependency-free helpers for calling Microsoft Graph.

The module deliberately keeps transport separate from request construction so
applications can test their Graph integration without making network calls.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import sys
import time
from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Callable, Iterator, Mapping, Protocol, Sequence
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlencode, urlsplit
from urllib.request import Request, urlopen


GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
RETRYABLE_STATUS_CODES = frozenset({408, 429, 500, 502, 503, 504})
MAX_BATCH_REQUESTS = 20
UPLOAD_FRAGMENT_ALIGNMENT = 320 * 1024
MAX_UPLOAD_FRAGMENT_SIZE = 60 * 1024 * 1024
_BATCH_METHODS = frozenset({"DELETE", "GET", "HEAD", "PATCH", "POST", "PUT"})
_SUBSCRIPTION_CHANGE_TYPES = frozenset({"created", "updated", "deleted"})


class ErrorCategory(str, Enum):
    """Action-oriented categories for Microsoft Graph failures."""

    AUTHENTICATION = "authentication"
    AUTHORIZATION = "authorization"
    VALIDATION = "validation"
    NOT_FOUND = "not_found"
    CONFLICT = "conflict"
    RATE_LIMITED = "rate_limited"
    SERVER = "server"
    TRANSIENT = "transient"
    UNKNOWN = "unknown"


@dataclass(frozen=True)
class OAuthConfig:
    """Non-secret Microsoft Entra settings used to construct token requests."""

    tenant: str
    client_id: str
    scopes: tuple[str, ...] = ("https://graph.microsoft.com/.default",)
    authority_host: str = "https://login.microsoftonline.com"
    client_secret: str | None = None

    def token_url(self) -> str:
        if not self.tenant.strip() or any(char in self.tenant for char in "/\\?#\r\n"):
            raise ValueError("tenant must be a non-empty tenant name without URL separators")
        if not self.client_id.strip():
            raise ValueError("client_id must not be empty")
        authority = urlsplit(self.authority_host)
        if authority.scheme != "https" or not authority.netloc or authority.path not in ("", "/"):
            raise ValueError("authority_host must be an HTTPS origin")
        if not self.scopes or any(not scope.strip() for scope in self.scopes):
            raise ValueError("scopes must contain at least one non-empty value")
        return f"{self.authority_host.rstrip('/')}/{self.tenant}/oauth2/v2.0/token"


@dataclass(frozen=True)
class TokenResponse:
    """Validated fields from an Entra OAuth token response."""

    access_token: str
    token_type: str
    expires_in: int
    refresh_token: str | None = None
    scope: str | None = None


@dataclass(frozen=True)
class UploadSession:
    """The upload URL and server progress returned by OneDrive."""

    upload_url: str
    expiration_date_time: str
    next_expected_ranges: tuple[tuple[int, int | None], ...]

    @property
    def next_offset(self) -> int:
        return self.next_expected_ranges[0][0] if self.next_expected_ranges else 0


@dataclass(frozen=True)
class UploadProgress:
    """The result of uploading one fragment."""

    status: int
    next_expected_ranges: tuple[tuple[int, int | None], ...] = ()
    item: Mapping[str, Any] | None = None


def _token_form(config: OAuthConfig, grant_type: str, **extra: str) -> bytes:
    fields = {
        "client_id": config.client_id,
        "grant_type": grant_type,
        "scope": " ".join(config.scopes),
        **extra,
    }
    if config.client_secret is not None:
        fields["client_secret"] = config.client_secret
    return urlencode(fields).encode("utf-8")


def build_client_credentials_request(config: OAuthConfig) -> Request:
    """Build a form-encoded client credentials request for Entra ID."""

    if not config.client_secret:
        raise ValueError("client_secret is required for client credentials")
    return Request(
        config.token_url(),
        data=_token_form(config, "client_credentials"),
        headers={"Accept": "application/json", "Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )


def build_refresh_token_request(config: OAuthConfig, refresh_token: str) -> Request:
    """Build a form-encoded refresh token request for Entra ID."""

    if not refresh_token.strip():
        raise ValueError("refresh_token must not be empty")
    return Request(
        config.token_url(),
        data=_token_form(config, "refresh_token", refresh_token=refresh_token),
        headers={"Accept": "application/json", "Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )


def parse_token_response(status: int, raw_body: bytes | str) -> TokenResponse:
    """Parse a successful Entra token response or raise a safe OAuth error."""

    text = raw_body.decode("utf-8") if isinstance(raw_body, bytes) else raw_body
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise GraphError("Microsoft Entra token response is invalid JSON") from exc
    if status >= 400:
        if isinstance(data, dict) and isinstance(data.get("error"), str):
            raise OAuthTokenError(data["error"], data.get("error_description"))
        raise OAuthTokenError("http_error")
    if not isinstance(data, dict):
        raise GraphError("Microsoft Entra token response must be an object")
    access_token = data.get("access_token")
    token_type = data.get("token_type")
    expires_in = data.get("expires_in")
    if not isinstance(access_token, str) or not access_token:
        raise GraphError("Microsoft Entra token response is missing access_token")
    if not isinstance(token_type, str) or not token_type:
        raise GraphError("Microsoft Entra token response is missing token_type")
    if isinstance(expires_in, bool) or not isinstance(expires_in, int) or expires_in <= 0:
        raise GraphError("Microsoft Entra token response has invalid expires_in")
    return TokenResponse(
        access_token=access_token,
        token_type=token_type,
        expires_in=expires_in,
        refresh_token=data.get("refresh_token"),
        scope=data.get("scope"),
    )


def build_upload_session_request(
    access_token: str,
    resource_path: str,
    *,
    conflict_behavior: str = "replace",
    defer_commit: bool = False,
) -> Request:
    """Build a OneDrive ``createUploadSession`` request."""

    if not resource_path.startswith("/") or resource_path.startswith("//"):
        raise ValueError("resource_path must be a relative Graph path")
    if conflict_behavior not in {"fail", "replace", "rename"}:
        raise ValueError("conflict_behavior must be fail, replace, or rename")
    body = {
        "item": {"@microsoft.graph.conflictBehavior": conflict_behavior},
        "deferCommit": defer_commit,
    }
    return build_request(
        f"{resource_path.rstrip('/')}/createUploadSession",
        access_token,
        method="POST",
        body=body,
    )


def _parse_upload_ranges(value: Any) -> tuple[tuple[int, int | None], ...]:
    if not isinstance(value, list):
        raise GraphError("upload response nextExpectedRanges must be an array")
    ranges: list[tuple[int, int | None]] = []
    for text in value:
        if not isinstance(text, str) or "-" not in text:
            raise GraphError("upload response contains an invalid byte range")
        start_text, end_text = text.split("-", 1)
        try:
            start = int(start_text)
            end = int(end_text) if end_text else None
        except ValueError as exc:
            raise GraphError("upload response contains an invalid byte range") from exc
        if start < 0 or (end is not None and end < start):
            raise GraphError("upload response contains an invalid byte range")
        ranges.append((start, end))
    return tuple(ranges)


def parse_upload_session_response(status: int, raw_body: bytes | str) -> UploadSession:
    """Parse the response returned by ``createUploadSession``."""

    response = parse_response(status, raw_body)
    data = response.data
    if not isinstance(data, dict):
        raise GraphError("upload session response must be an object")
    upload_url = data.get("uploadUrl")
    expiration = data.get("expirationDateTime")
    if not isinstance(upload_url, str) or not upload_url.startswith("https://"):
        raise GraphError("upload session response is missing an HTTPS uploadUrl")
    if not isinstance(expiration, str) or not expiration:
        raise GraphError("upload session response is missing expirationDateTime")
    return UploadSession(upload_url, expiration, _parse_upload_ranges(data.get("nextExpectedRanges", [])))


def build_upload_chunk_request(
    upload_url: str,
    chunk: bytes,
    start: int,
    total_size: int,
    *,
    content_type: str = "application/octet-stream",
) -> Request:
    """Build one aligned PUT fragment request for a pre-authenticated upload URL."""

    if not upload_url.startswith("https://"):
        raise ValueError("upload_url must be an HTTPS URL")
    if not isinstance(chunk, bytes) or not chunk:
        raise ValueError("chunk must be non-empty bytes")
    if start < 0 or total_size <= 0 or start >= total_size:
        raise ValueError("start and total_size must describe a non-empty file range")
    end = start + len(chunk) - 1
    if end >= total_size:
        raise ValueError("chunk exceeds total_size")
    if start % UPLOAD_FRAGMENT_ALIGNMENT != 0:
        raise ValueError("chunk start must be aligned to 320 KiB")
    if len(chunk) > MAX_UPLOAD_FRAGMENT_SIZE:
        raise ValueError("chunk exceeds the 60 MiB maximum")
    is_final = end == total_size - 1
    if not is_final and len(chunk) % UPLOAD_FRAGMENT_ALIGNMENT != 0:
        raise ValueError("non-final chunks must be multiples of 320 KiB")
    return Request(
        upload_url,
        data=chunk,
        headers={
            "Content-Length": str(len(chunk)),
            "Content-Range": f"bytes {start}-{end}/{total_size}",
            "Content-Type": content_type,
        },
        method="PUT",
    )


def parse_upload_progress_response(status: int, raw_body: bytes | str) -> UploadProgress:
    """Parse an intermediate 202 or final 200/201 upload response."""

    response = parse_response(status, raw_body)
    if status == 202:
        if not isinstance(response.data, dict):
            raise GraphError("intermediate upload response must be an object")
        return UploadProgress(status, _parse_upload_ranges(response.data.get("nextExpectedRanges")))
    if status in {200, 201}:
        if not isinstance(response.data, dict):
            raise GraphError("completed upload response must be an object")
        return UploadProgress(status, item=response.data)
    raise GraphError(f"unexpected upload response status: {status}")


def classify_graph_error(status: int, code: str | None = None) -> ErrorCategory:
    """Classify an HTTP/Graph error without requiring a live Graph call."""

    normalized_code = (code or "").lower()
    if status == 401 or normalized_code in {"invalidauthenticationtoken", "authenticationerror"}:
        return ErrorCategory.AUTHENTICATION
    if status == 403 or normalized_code in {"accessdenied", "authorization_requestdenied", "insufficientprivileges"}:
        return ErrorCategory.AUTHORIZATION
    if status == 404:
        return ErrorCategory.NOT_FOUND
    if status in {409, 412}:
        return ErrorCategory.CONFLICT
    if status == 429:
        return ErrorCategory.RATE_LIMITED
    if status in {408, 502, 503, 504}:
        return ErrorCategory.TRANSIENT
    if 500 <= status <= 599:
        return ErrorCategory.SERVER
    if 400 <= status <= 499:
        return ErrorCategory.VALIDATION
    return ErrorCategory.UNKNOWN


class GraphError(RuntimeError):
    """Base class for Graph client errors."""


class OAuthTokenError(GraphError):
    """An error returned by the Entra token endpoint."""

    def __init__(self, error: str, description: str | None = None):
        self.error = error
        self.description = description
        message = f"Microsoft Entra token request failed: {error}"
        if description:
            message += f" ({description})"
        super().__init__(message)


class GraphAPIError(GraphError):
    """An HTTP or Graph JSON error response."""

    def __init__(
        self,
        status: int,
        message: str,
        code: str | None = None,
        *,
        headers: Mapping[str, str] | None = None,
    ):
        self.status = status
        self.code = code
        self.headers = dict(headers or {})
        super().__init__(f"Microsoft Graph returned HTTP {status}: {message}")

    @property
    def request_id(self) -> str | None:
        """Return Graph's request-id header, case-insensitively, when present."""

        return _header_value(self.headers, "request-id")

    @property
    def category(self) -> ErrorCategory:
        return classify_graph_error(self.status, self.code)

    @property
    def retryable(self) -> bool:
        return self.status in RETRYABLE_STATUS_CODES


@dataclass(frozen=True)
class GraphResponse:
    """The useful parts of a Graph response, including pagination metadata."""

    status: int
    data: Any
    next_link: str | None = None
    headers: Mapping[str, str] = field(default_factory=dict)

    @property
    def request_id(self) -> str | None:
        """Return Graph's request-id header, case-insensitively, when present."""

        return _header_value(self.headers, "request-id")

    @property
    def client_request_id(self) -> str | None:
        """Return the echoed client-request-id, when Graph provides it."""

        return _header_value(self.headers, "client-request-id")


@dataclass(frozen=True)
class RequestSummary:
    """Structured, token-safe information about one completed Graph request."""

    method: str
    url: str
    status: int | None
    attempts: int
    elapsed_ms: int
    response_bytes: int
    error: str | None = None
    request_id: str | None = None

    def to_dict(self) -> dict[str, Any]:
        """Return JSON-ready fields for a logger or telemetry sink."""

        return {
            "method": self.method,
            "url": self.url,
            "status": self.status,
            "attempts": self.attempts,
            "elapsed_ms": self.elapsed_ms,
            "response_bytes": self.response_bytes,
            "error": self.error,
            "request_id": self.request_id,
        }


@dataclass(frozen=True)
class BatchItem:
    """One relative request inside a Microsoft Graph JSON batch."""

    id: str
    method: str
    url: str
    headers: Mapping[str, str] = field(default_factory=dict)
    body: Any = None

    def to_dict(self) -> dict[str, Any]:
        """Return the Graph `$batch` wire representation."""

        if not self.id.strip():
            raise ValueError("batch request id must not be empty")
        method = self.method.upper()
        if method not in _BATCH_METHODS:
            raise ValueError(f"unsupported batch method: {self.method}")
        if not self.url.startswith("/") or self.url.startswith("//"):
            raise ValueError("batch request url must be a relative Graph path")
        if any("\r" in value or "\n" in value for value in self.headers.values()):
            raise ValueError("batch request headers must not contain newlines")

        item: dict[str, Any] = {"id": self.id, "method": method, "url": self.url}
        if self.headers:
            item["headers"] = dict(self.headers)
        if self.body is not None:
            item["body"] = self.body
        return item


@dataclass(frozen=True)
class BatchResponse:
    """One response returned inside a Microsoft Graph batch response."""

    id: str
    status: int
    headers: Mapping[str, str]
    body: Any = None

    @property
    def category(self) -> ErrorCategory | None:
        return None if 200 <= self.status < 400 else classify_graph_error(self.status)

    @property
    def retryable(self) -> bool:
        return self.status in RETRYABLE_STATUS_CODES


@dataclass(frozen=True)
class DeltaPage:
    """One page from a Microsoft Graph delta query."""

    items: tuple[Any, ...]
    next_link: str | None = None
    delta_link: str | None = None

    @property
    def complete(self) -> bool:
        """Whether this page contains the checkpoint for the next sync."""

        return self.delta_link is not None


@dataclass(frozen=True)
class SubscriptionSpec:
    """Validated inputs for creating a Microsoft Graph subscription."""

    resource: str
    change_type: str | Sequence[str]
    notification_url: str
    expiration_date_time: dt.datetime | str
    client_state: str | None = None

    def to_dict(self) -> dict[str, Any]:
        if not self.resource.startswith("/") or self.resource.startswith("//"):
            raise ValueError("subscription resource must be a relative Graph path")
        change_types = _normalize_change_types(self.change_type)
        notification = urlsplit(self.notification_url)
        if notification.scheme != "https" or not notification.netloc:
            raise ValueError("notification_url must be an HTTPS URL")
        expiration = _format_expiration(self.expiration_date_time)
        if self.client_state is not None and not self.client_state:
            raise ValueError("client_state must not be empty")
        payload: dict[str, Any] = {
            "changeType": ",".join(change_types),
            "notificationUrl": self.notification_url,
            "resource": self.resource,
            "expirationDateTime": expiration,
        }
        if self.client_state is not None:
            payload["clientState"] = self.client_state
        return payload


@dataclass(frozen=True)
class Subscription:
    """A subscription returned by Microsoft Graph."""

    id: str
    resource: str
    change_type: tuple[str, ...]
    notification_url: str
    expiration_date_time: str
    client_state: str | None = None


@dataclass(frozen=True)
class ChangeNotification:
    """One resource or lifecycle notification delivered by Graph."""

    subscription_id: str
    change_type: str | None
    resource: str | None
    client_state: str | None
    resource_data: Mapping[str, Any] | None = None
    lifecycle_event: str | None = None


def _normalize_change_types(change_type: str | Sequence[str]) -> tuple[str, ...]:
    values = change_type.split(",") if isinstance(change_type, str) else change_type
    normalized = tuple(value.strip().lower() for value in values if value.strip())
    if not normalized or any(value not in _SUBSCRIPTION_CHANGE_TYPES for value in normalized):
        allowed = ", ".join(sorted(_SUBSCRIPTION_CHANGE_TYPES))
        raise ValueError(f"change_type must contain only: {allowed}")
    if len(set(normalized)) != len(normalized):
        raise ValueError("change_type values must be unique")
    return normalized


def _format_expiration(value: dt.datetime | str) -> str:
    if isinstance(value, dt.datetime):
        if value.tzinfo is None or value.utcoffset() is None:
            raise ValueError("expiration_date_time must include a timezone")
        return value.astimezone(dt.timezone.utc).isoformat().replace("+00:00", "Z")
    if not isinstance(value, str) or not value.strip():
        raise ValueError("expiration_date_time must be a non-empty ISO 8601 string")
    return value


def build_subscription_request(access_token: str, subscription: SubscriptionSpec) -> Request:
    """Build a POST request for ``/subscriptions``."""

    return build_request(
        "/subscriptions",
        access_token,
        method="POST",
        body=subscription.to_dict(),
    )


def _parse_subscription_data(data: Any) -> Subscription:
    required = ("id", "resource", "changeType", "notificationUrl", "expirationDateTime")
    if not isinstance(data, dict) or any(not isinstance(data.get(key), str) or not data[key] for key in required):
        raise GraphError("Microsoft Graph subscription response is missing required fields")
    return Subscription(
        id=data["id"],
        resource=data["resource"],
        change_type=_normalize_change_types(data["changeType"]),
        notification_url=data["notificationUrl"],
        expiration_date_time=data["expirationDateTime"],
        client_state=data.get("clientState"),
    )


def parse_subscription_response(
    status: int,
    raw_body: bytes | str,
    headers: Mapping[str, str] | None = None,
) -> Subscription:
    """Parse a subscription creation/read response."""

    response = parse_response(status, raw_body, headers)
    return _parse_subscription_data(response.data)


def build_validation_response(validation_token: str) -> tuple[int, dict[str, str], str]:
    """Return the plain-text HTTP response required for Graph validation."""

    if not validation_token:
        raise ValueError("validation_token must not be empty")
    return 200, {"Content-Type": "text/plain"}, validation_token


def parse_change_notifications(
    raw_body: bytes | str,
    *,
    expected_client_state: str | None = None,
) -> tuple[ChangeNotification, ...]:
    """Parse Graph webhook notifications and optionally verify clientState."""

    text = raw_body.decode("utf-8") if isinstance(raw_body, bytes) else raw_body
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise GraphError("Microsoft Graph notification body is invalid JSON") from exc
    if not isinstance(data, dict) or not isinstance(data.get("value"), list):
        raise GraphError("Microsoft Graph notification body must contain a value array")

    notifications: list[ChangeNotification] = []
    for item in data["value"]:
        if not isinstance(item, dict) or not isinstance(item.get("subscriptionId"), str):
            raise GraphError("Graph notification is missing subscriptionId")
        client_state = item.get("clientState")
        if expected_client_state is not None and client_state != expected_client_state:
            raise GraphError("Graph notification clientState does not match")
        resource_data = item.get("resourceData")
        if resource_data is not None and not isinstance(resource_data, dict):
            raise GraphError("Graph notification resourceData must be an object")
        notifications.append(
            ChangeNotification(
                subscription_id=item["subscriptionId"],
                change_type=item.get("changeType"),
                resource=item.get("resource"),
                client_state=client_state,
                resource_data=resource_data,
                lifecycle_event=item.get("lifecycleEvent"),
            )
        )
    return tuple(notifications)


def build_delta_request(
    path: str,
    access_token: str,
    *,
    delta_token: str | None = None,
    query: Mapping[str, str] | None = None,
    delta_link: str | None = None,
) -> Request:
    """Build an initial or resumed request for a Graph delta query.

    A delta link is opaque and therefore followed exactly. When only a token
    is available, it is encoded as the ``$deltatoken`` query parameter.
    """

    if delta_link is not None:
        if delta_token is not None or query:
            raise ValueError("delta_link cannot be combined with delta_token or query")
        return build_request(delta_link, access_token)
    if delta_token is not None and not delta_token:
        raise ValueError("delta_token must not be empty")
    params = dict(query or {})
    if delta_token is not None:
        if "$deltatoken" in params:
            raise ValueError("query already contains $deltatoken")
        params["$deltatoken"] = delta_token
    return build_request(path, access_token, query=params or None)


def _parse_delta_data(data: Any) -> DeltaPage:
    if not isinstance(data, dict) or not isinstance(data.get("value"), list):
        raise GraphError("Microsoft Graph delta response must contain a value array")
    next_link = data.get("@odata.nextLink")
    delta_link = data.get("@odata.deltaLink")
    if next_link is not None and not isinstance(next_link, str):
        raise GraphError("Microsoft Graph delta nextLink must be a string")
    if delta_link is not None and not isinstance(delta_link, str):
        raise GraphError("Microsoft Graph delta deltaLink must be a string")
    if next_link and delta_link:
        raise GraphError("Microsoft Graph delta response cannot contain both nextLink and deltaLink")
    return DeltaPage(tuple(data["value"]), next_link=next_link, delta_link=delta_link)


def parse_delta_response(
    status: int,
    raw_body: bytes | str,
    headers: Mapping[str, str] | None = None,
) -> DeltaPage:
    """Parse a delta response and expose its items and synchronization link."""

    response = parse_response(status, raw_body, headers)
    return _parse_delta_data(response.data)


def _batch_payload(items: Sequence[BatchItem]) -> dict[str, list[dict[str, Any]]]:
    if not items:
        raise ValueError("a Graph batch must contain at least one request")
    if len(items) > MAX_BATCH_REQUESTS:
        raise ValueError(f"a Graph batch cannot contain more than {MAX_BATCH_REQUESTS} requests")
    ids = [item.id for item in items]
    if len(set(ids)) != len(ids):
        raise ValueError("batch request ids must be unique")
    return {"requests": [item.to_dict() for item in items]}


def build_batch_request(access_token: str, items: Sequence[BatchItem]) -> Request:
    """Build a POST request for Microsoft Graph's ``/$batch`` endpoint."""

    return build_request("/$batch", access_token, method="POST", body=_batch_payload(items))


def _parse_batch_data(data: Any) -> tuple[BatchResponse, ...]:
    if not isinstance(data, dict) or not isinstance(data.get("responses"), list):
        raise GraphError("Microsoft Graph batch response must contain a responses array")

    parsed: list[BatchResponse] = []
    ids: set[str] = set()
    for item in data["responses"]:
        if not isinstance(item, dict):
            raise GraphError("Microsoft Graph batch response item must be an object")
        item_id = item.get("id")
        status = item.get("status")
        if not isinstance(item_id, str) or not item_id or item_id in ids:
            raise GraphError("Microsoft Graph batch response ids must be unique and non-empty")
        if not isinstance(status, int):
            raise GraphError("Microsoft Graph batch response status must be an integer")
        headers = item.get("headers", {})
        if not isinstance(headers, dict):
            raise GraphError("Microsoft Graph batch response headers must be an object")
        ids.add(item_id)
        parsed.append(BatchResponse(item_id, status, dict(headers), item.get("body")))
    return tuple(parsed)


def parse_batch_response(
    status: int,
    raw_body: bytes | str,
    headers: Mapping[str, str] | None = None,
) -> tuple[BatchResponse, ...]:
    """Parse a Graph batch response while preserving per-request statuses."""

    response = parse_response(status, raw_body, headers)
    return _parse_batch_data(response.data)


def _header_value(headers: Mapping[str, str], name: str) -> str | None:
    for key, value in headers.items():
        if key.lower() == name.lower():
            return value
    return None


def _safe_request_url(request: Request) -> str:
    """Return a URL without query parameters or fragments for telemetry."""

    parts = urlsplit(request.full_url)
    return f"{parts.scheme}://{parts.netloc}{parts.path}"


class ResponseLike(Protocol):
    status: int
    headers: Mapping[str, str]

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
    raw_body: bytes | None = None,
    content_type: str | None = None,
) -> Request:
    """Build an authenticated Graph request without sending it.

    ``path`` may be a relative Graph path such as ``/me`` or an absolute
    ``https://graph.microsoft.com/...`` URL (useful for ``@odata.nextLink``).
    Use ``raw_body`` with an explicit ``content_type`` for binary endpoints
    such as OneDrive ``/content`` uploads; use ``body`` for JSON requests.
    """

    if not access_token.strip():
        raise ValueError("access_token must not be empty")
    if not path.strip():
        raise ValueError("path must not be empty")
    if body is not None and raw_body is not None:
        raise ValueError("body and raw_body are mutually exclusive")
    if content_type is not None and (not content_type.strip() or "\r" in content_type or "\n" in content_type):
        raise ValueError("content_type must be a non-empty header-safe value")
    if path.startswith("http://") or path.startswith("https://"):
        parts = urlsplit(path)
        if parts.scheme != "https" or parts.hostname != "graph.microsoft.com":
            raise ValueError("absolute path must use https://graph.microsoft.com")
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
        headers["Content-Type"] = content_type or "application/json"
    elif raw_body is not None:
        payload = raw_body
        headers["Content-Type"] = content_type or "application/octet-stream"
    elif content_type is not None:
        raise ValueError("content_type requires body or raw_body")
    return Request(url, data=payload, headers=headers, method=method.upper())


def parse_response(
    status: int,
    raw_body: bytes | str,
    headers: Mapping[str, str] | None = None,
) -> GraphResponse:
    """Parse a Graph JSON response and raise a useful error for Graph errors."""

    response_headers = dict(headers or {})
    text = raw_body.decode("utf-8") if isinstance(raw_body, bytes) else raw_body
    try:
        data = json.loads(text) if text else None
    except json.JSONDecodeError as exc:
        raise GraphError("Microsoft Graph returned invalid JSON") from exc

    if status >= 400:
        error = data.get("error", {}) if isinstance(data, dict) else {}
        message = error.get("message", "unknown error")
        code = error.get("code")
        raise GraphAPIError(status, message, code, headers=response_headers)

    next_link = data.get("@odata.nextLink") if isinstance(data, dict) else None
    return GraphResponse(status=status, data=data, next_link=next_link, headers=response_headers)


def _retry_delay(error: HTTPError, attempt: int, backoff_factor: float) -> float:
    """Return Retry-After seconds when supplied, otherwise exponential backoff."""

    retry_after = error.headers.get("Retry-After") if error.headers else None
    if retry_after:
        try:
            return max(0.0, float(retry_after))
        except ValueError:
            pass
    return backoff_factor * (2**attempt)


def send(
    request: Request,
    *,
    timeout: float = 30.0,
    max_retries: int = 0,
    backoff_factor: float = 0.5,
    sleep: Callable[[float], None] | None = None,
    on_summary: Callable[[RequestSummary], None] | None = None,
) -> GraphResponse:
    """Send a request with optional retries for transient failures.

    Retries are limited to HTTP 429 and common 5xx responses, plus temporary
    URL errors. ``Retry-After`` takes precedence over exponential backoff.
    ``max_retries`` counts retries after the initial request, not total calls.
    """

    if max_retries < 0:
        raise ValueError("max_retries must not be negative")
    if backoff_factor < 0:
        raise ValueError("backoff_factor must not be negative")
    sleep_fn = sleep or time.sleep
    started = time.monotonic()
    attempts = 0
    safe_url = _safe_request_url(request)

    def emit_summary(
        *,
        status: int | None,
        response_bytes: int,
        error: str | None = None,
        request_id: str | None = None,
    ) -> None:
        if on_summary is not None:
            on_summary(
                RequestSummary(
                    method=request.get_method(),
                    url=safe_url,
                    status=status,
                    attempts=attempts,
                    elapsed_ms=round((time.monotonic() - started) * 1000),
                    response_bytes=response_bytes,
                    error=error,
                    request_id=request_id,
                )
            )

    for attempt in range(max_retries + 1):
        attempts += 1
        try:
            with urlopen(request, timeout=timeout) as response:
                raw_body = response.read()
                try:
                    parsed = parse_response(
                        response.status,
                        raw_body,
                        getattr(response, "headers", None),
                    )
                except GraphError as exc:
                    emit_summary(
                        status=response.status,
                        response_bytes=len(raw_body),
                        error=str(exc),
                        request_id=getattr(exc, "request_id", None),
                    )
                    raise
                emit_summary(
                    status=parsed.status,
                    response_bytes=len(raw_body),
                    request_id=parsed.request_id,
                )
                return parsed
        except HTTPError as exc:
            body = exc.read()
            if exc.code not in RETRYABLE_STATUS_CODES or attempt == max_retries:
                try:
                    parsed = parse_response(exc.code, body, exc.headers)
                except GraphError as graph_error:
                    emit_summary(
                        status=exc.code,
                        response_bytes=len(body),
                        error=str(graph_error),
                        request_id=getattr(graph_error, "request_id", None),
                    )
                    raise
                emit_summary(
                    status=parsed.status,
                    response_bytes=len(body),
                    request_id=parsed.request_id,
                )
                return parsed
            sleep_fn(_retry_delay(exc, attempt, backoff_factor))
        except URLError as exc:
            if attempt == max_retries:
                graph_error = GraphError(f"could not reach Microsoft Graph: {exc.reason}")
                emit_summary(status=None, response_bytes=0, error=str(graph_error))
                raise graph_error from exc
            sleep_fn(backoff_factor * (2**attempt))

    raise AssertionError("retry loop completed without returning or raising")


def send_batch(
    access_token: str,
    items: Sequence[BatchItem],
    *,
    timeout: float = 30.0,
    max_retries: int = 0,
    backoff_factor: float = 0.5,
    sleep: Callable[[float], None] | None = None,
    on_summary: Callable[[RequestSummary], None] | None = None,
) -> tuple[BatchResponse, ...]:
    """Send one Graph batch and return each sub-request response."""

    response = send(
        build_batch_request(access_token, items),
        timeout=timeout,
        max_retries=max_retries,
        backoff_factor=backoff_factor,
        sleep=sleep,
        on_summary=on_summary,
    )
    return _parse_batch_data(response.data)


def iter_delta(
    path: str,
    access_token: str,
    *,
    delta_token: str | None = None,
    query: Mapping[str, str] | None = None,
    max_pages: int | None = None,
    timeout: float = 30.0,
    max_retries: int = 0,
    backoff_factor: float = 0.5,
    sleep: Callable[[float], None] | None = None,
    on_summary: Callable[[RequestSummary], None] | None = None,
) -> Iterator[DeltaPage]:
    """Yield delta pages until Graph returns the final synchronization link."""

    if max_pages is not None and max_pages < 1:
        raise ValueError("max_pages must be at least 1")
    request = build_delta_request(path, access_token, delta_token=delta_token, query=query)
    visited: set[str] = set()
    page_count = 0
    while True:
        if request.full_url in visited:
            raise GraphError(f"Microsoft Graph returned a repeated delta link: {request.full_url}")
        visited.add(request.full_url)
        response = send(
            request,
            timeout=timeout,
            max_retries=max_retries,
            backoff_factor=backoff_factor,
            sleep=sleep,
            on_summary=on_summary,
        )
        page = _parse_delta_data(response.data)
        page_count += 1
        yield page
        if page.complete or not page.next_link:
            return
        if max_pages is not None and page_count >= max_pages:
            return
        request = build_delta_request(page.next_link, access_token, delta_link=page.next_link)


def paginate(
    path: str,
    access_token: str,
    *,
    query: Mapping[str, str] | None = None,
    timeout: float = 30.0,
    max_pages: int | None = None,
    max_retries: int = 0,
    backoff_factor: float = 0.5,
    sleep: Callable[[float], None] | None = None,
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
        response = send(
            request,
            timeout=timeout,
            max_retries=max_retries,
            backoff_factor=backoff_factor,
            sleep=sleep,
        )
        page_count += 1
        yield response

        if not response.next_link:
            return
        if max_pages is not None and page_count >= max_pages:
            return
        request = build_request(response.next_link, access_token)


def _positive_float(value: str) -> float:
    parsed = float(value)
    if parsed <= 0:
        raise argparse.ArgumentTypeError("must be greater than zero")
    return parsed


def _nonnegative_float(value: str) -> float:
    parsed = float(value)
    if parsed < 0:
        raise argparse.ArgumentTypeError("must not be negative")
    return parsed


def _nonnegative_int(value: str) -> int:
    parsed = int(value)
    if parsed < 0:
        raise argparse.ArgumentTypeError("must not be negative")
    return parsed


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Make one Microsoft Graph request")
    parser.add_argument("path", help="Graph path, for example /me or /users")
    token_group = parser.add_mutually_exclusive_group(required=True)
    token_group.add_argument("--token", help="OAuth 2.0 access token")
    token_group.add_argument(
        "--token-env",
        metavar="NAME",
        help="read the OAuth 2.0 access token from environment variable NAME",
    )
    parser.add_argument("--method", default="GET", help="HTTP method (default: GET)")
    parser.add_argument(
        "--timeout",
        type=_positive_float,
        default=30.0,
        help="request timeout in seconds (default: 30)",
    )
    parser.add_argument(
        "--max-retries",
        type=_nonnegative_int,
        default=0,
        help="retries after the initial request (default: 0)",
    )
    parser.add_argument(
        "--backoff-factor",
        type=_nonnegative_float,
        default=0.5,
        help="base seconds for exponential retry backoff (default: 0.5)",
    )
    parser.add_argument(
        "--compact",
        action="store_true",
        help="write compact JSON suitable for scripts instead of indented JSON",
    )
    parser.add_argument(
        "--summary",
        action="store_true",
        help="write a token-safe JSON request summary to stderr",
    )
    args = parser.parse_args(argv)
    token = args.token
    if args.token_env:
        token = os.environ.get(args.token_env)
        if not token:
            parser.error(f"environment variable {args.token_env!r} is not set")
    send_options = {
        "timeout": args.timeout,
        "max_retries": args.max_retries,
        "backoff_factor": args.backoff_factor,
    }
    if args.summary:
        def write_summary(summary: RequestSummary) -> None:
            print(
                json.dumps(
                    {"event": "graph_request", **summary.to_dict()},
                    ensure_ascii=False,
                    separators=(",", ":"),
                ),
                file=sys.stderr,
            )

        send_options["on_summary"] = write_summary
    try:
        response = send(
            build_request(args.path, token, method=args.method),
            **send_options,
        )
    except GraphError as exc:
        print(str(exc), file=sys.stderr)
        return 1
    if args.compact:
        print(json.dumps(response.data, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(response.data, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
