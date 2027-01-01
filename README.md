# Microsoft Graph request helper

This is a small, dependency-free Python example for making Microsoft Graph
requests safely and testing the integration locally. It uses only the Python
standard library and keeps request construction, transport, JSON response
parsing, and pagination separate.

## Requirements

- Python 3.10 or newer
- A Microsoft Entra ID OAuth 2.0 access token with permissions for the Graph
  endpoint you want to call

The project does not contain credentials and tests never contact Microsoft.
For a real call, acquire a token using your application's approved Entra ID
flow and pass it to the CLI. Do not commit tokens to this repository.

## Run the tests

```bash
python3 -m unittest -v
```

The tests use local fake responses and verify request headers, JSON bodies,
response request IDs, pagination traversal, pagination safety limits, Graph
error payloads, and invalid JSON handling. A passing test run is not evidence
that a real tenant or token works.

## Make a real Graph request

```bash
python3 graph_tool.py /me --token "$GRAPH_ACCESS_TOKEN"
```

The default API base is `https://graph.microsoft.com/v1.0`. The token is sent
as a Bearer token. The CLI prints the parsed JSON response and returns a
non-zero exit status for HTTP, JSON, or network errors.

For automation, the token can be read from a named environment variable and
the network policy can be configured without changing code:

```bash
python3 graph_tool.py /me \
  --token-env GRAPH_ACCESS_TOKEN \
  --timeout 10 \
  --max-retries 2 \
  --backoff-factor 0.5 \
  --compact
```

`--compact` emits one-line JSON. `--timeout` is the per-request timeout in
seconds; it must be greater than zero. `--max-retries` and `--backoff-factor`
control the existing transient-error retry policy. The CLI returns exit code
1 for a Graph or transport error and never prints the access token. Add
`--summary` to write a single structured JSON event to stderr, which keeps
the response on stdout usable as a pipeline input:

```bash
python3 graph_tool.py /me --token-env GRAPH_ACCESS_TOKEN --compact --summary
```

The summary includes the method, URL path without query parameters, status,
attempt count, elapsed milliseconds, response size, and error/request ID when
available. It intentionally excludes the Authorization header and query
string.

The Python API can also be imported by another application:

```python
from graph_tool import build_request, send

request = build_request("/users", token, query={"$top": "10"})
response = send(request)
print(response.data)
print(response.next_link)  # the next page, if one exists
print(response.request_id)  # useful when contacting an administrator
```

JSON bodies default to `application/json`. For Graph endpoints that accept
file bytes, such as a OneDrive item's `/content` endpoint, pass `raw_body` and
an explicit MIME type; the helper does not JSON-encode binary data:

```python
from graph_tool import build_request, send

request = build_request(
    "/drives/drive-id/items/item-id/content",
    token,
    method="PUT",
    raw_body=document_bytes,
    content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
)
response = send(request)
```

Request construction rejects empty paths, unsafe absolute URLs, simultaneous
JSON and binary bodies, and header values containing newlines. Absolute URLs
must remain on `https://graph.microsoft.com`; relative paths are resolved
against the v1.0 endpoint.

## Error classification

`GraphAPIError.category` maps common failures to action-oriented categories:
`authentication`, `authorization`, `validation`, `not_found`, `conflict`,
`rate_limited`, `transient`, `server`, or `unknown`. Its `retryable` property
is true only for transient HTTP statuses such as 408, 429, and 5xx responses:

```python
try:
    send(build_request("/users", token))
except GraphAPIError as error:
    if error.category is ErrorCategory.AUTHORIZATION:
        request_admin_consent()
    elif error.retryable:
        schedule_retry()
```

Batch subresponses expose the same `category` and `retryable` properties, so a
single failed item can be handled without retrying unrelated successful items.

## Microsoft Entra token requests

`OAuthConfig` and the token request builders create form-encoded requests for
the Microsoft identity platform without making a network call. Keep the
client secret and refresh token in a secret store or environment variable:

```python
from graph_tool import OAuthConfig, build_client_credentials_request

config = OAuthConfig(
    tenant="contoso.onmicrosoft.com",
    client_id=client_id,
    client_secret=client_secret,
)
request = build_client_credentials_request(config)
```

Use `build_refresh_token_request(config, refresh_token)` for a refresh flow.
`parse_token_response` validates the access token, token type, and positive
expiry; token endpoint errors become `OAuthTokenError` without embedding
secret values. These helpers only construct and parse requests—the tests use
local fixtures and do not contact the Microsoft identity platform.

## OneDrive upload sessions

For large files, create an upload session and send aligned fragments to the
pre-authenticated `uploadUrl` returned by Graph:

```python
from graph_tool import (
    UPLOAD_FRAGMENT_ALIGNMENT,
    build_upload_chunk_request,
    build_upload_session_request,
    parse_upload_session_response,
)

session_request = build_upload_session_request(
    token,
    "/me/drive/root:/reports/annual.xlsx:",
    conflict_behavior="rename",
)
# Send session_request with the normal transport, then parse its JSON body.
session = parse_upload_session_response(status, body)
offset = session.next_offset
chunk = file_bytes[offset : offset + UPLOAD_FRAGMENT_ALIGNMENT]
chunk_request = build_upload_chunk_request(
    session.upload_url, chunk, offset, len(file_bytes)
)
```

Non-final fragments must start on a 320 KiB boundary and have a size that is
a multiple of 320 KiB; the final fragment may be smaller. Each chunk request
uses `Content-Range` and the pre-authenticated upload URL without adding a
Graph Bearer token. `parse_upload_progress_response` handles intermediate
202 responses and completed 200/201 responses.

## Graph JSON batches

Use `BatchItem` and `send_batch` when up to 20 independent Graph operations
should share one HTTP request. Each item keeps its own status and body, so a
404 for one item does not hide a successful response for another item:

```python
from graph_tool import BatchItem, send_batch

responses = send_batch(
    token,
    [
        BatchItem("profile", "GET", "/me"),
        BatchItem("manager", "GET", "/me/manager"),
    ],
)
for response in responses:
    print(response.id, response.status, response.body)
```

Batch IDs must be unique, methods must be supported HTTP verbs, and URLs must
be relative Graph paths such as `/me`. The helper enforces Graph's 20-request
limit. `parse_batch_response` is available for local fixtures or custom
transports and preserves per-item failures for the caller to handle.

## Delta synchronization

Delta queries return changes and an opaque checkpoint. Intermediate pages use
`@odata.nextLink`; the final page supplies `@odata.deltaLink`, which should be
stored for the next synchronization cycle:

```python
from graph_tool import iter_delta

pages = iter_delta("/users/delta", token, query={"$select": "id,displayName"})
for page in pages:
    for user in page.items:
        print(user)
    if page.complete:
        save_checkpoint(page.delta_link)
```

To resume from a saved token, pass `delta_token`. To resume from a complete
opaque URL, use `build_delta_request(..., delta_link=stored_link)`. The
iterator follows next links, stops at the final delta link, detects repeated
links, and retains the existing timeout/retry options.

## Webhook subscriptions

Create a Graph subscription with `SubscriptionSpec`. The notification URL must
be HTTPS, and the expiration is normalized to UTC when a timezone-aware
`datetime` is supplied:

```python
import datetime as dt
from graph_tool import SubscriptionSpec, build_subscription_request

spec = SubscriptionSpec(
    resource="/users",
    change_type=("created", "updated"),
    notification_url="https://hooks.example.test/graph",
    expiration_date_time=dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=1),
    client_state="secret-state",
)
request = build_subscription_request(token, spec)
```

When Graph calls the notification endpoint with a `validationToken` query
parameter, return the token as plain text with HTTP 200 and
`Content-Type: text/plain`; `build_validation_response` creates that response
tuple. For change notifications, `parse_change_notifications` parses the
`value` array and can reject notifications whose `clientState` does not match
the expected value. Tests use local JSON fixtures and never create a real
subscription.

`GraphResponse.headers` retains the response headers, and `request_id` and
`client_request_id` provide case-insensitive access to Graph's diagnostic
identifiers. `GraphAPIError` also retains headers and exposes `request_id`, so
failed calls can be correlated with Microsoft support or server-side logs
without logging the access token.

Transient failures can be retried with exponential backoff. HTTP 429 and
common 5xx responses honor the server's numeric `Retry-After` header when it
is present; temporary URL errors also use the backoff policy:

```python
from graph_tool import build_request, send

response = send(
    build_request("/me", token),
    max_retries=3,
    backoff_factor=0.5,
)
```

`max_retries` is the number of attempts after the initial request. The
default is zero, so existing callers do not retry unexpectedly. Production
applications should choose limits appropriate for their workload and avoid
retrying non-idempotent operations unless they have an explicit idempotency
strategy.

Library callers can receive the same structured result through the
`on_summary` callback:

```python
from graph_tool import build_request, send

send(build_request("/me", token), on_summary=lambda summary: logger.info(
    "graph_request", extra=summary.to_dict()
))
```

To follow all pages from a collection, use `paginate`. It follows the opaque
`@odata.nextLink` returned by Graph and can enforce a page limit:

```python
from graph_tool import paginate

for page in paginate("/users", token, query={"$top": "10"}, max_pages=20):
    for user in page.data.get("value", []):
        print(user["displayName"])
```

Pagination stops when Graph omits `@odata.nextLink`, or when `max_pages` is
reached. A repeated next link raises an error instead of looping forever.

For production use, add application-specific logging redaction, pagination
policy, and token acquisition rather than hard-coding credentials.
