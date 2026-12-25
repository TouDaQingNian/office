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
pagination traversal, pagination safety limits, Graph error payloads, and
invalid JSON handling. A passing test run is not evidence that a real tenant
or token works.

## Make a real Graph request

```bash
python3 graph_tool.py /me --token "$GRAPH_ACCESS_TOKEN"
```

The default API base is `https://graph.microsoft.com/v1.0`. The token is sent
as a Bearer token. The CLI prints the parsed JSON response and returns a
non-zero exit status for HTTP, JSON, or network errors.

The Python API can also be imported by another application:

```python
from graph_tool import build_request, send

request = build_request("/users", token, query={"$top": "10"})
response = send(request)
print(response.data)
print(response.next_link)  # the next page, if one exists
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

For production use, add application-specific retry, logging redaction,
pagination policy, and token acquisition rather than hard-coding credentials.
