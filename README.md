# Microsoft Graph request helper

This is a small, dependency-free Python example for making one Microsoft
Graph request safely and testing the integration locally. It uses only the
Python standard library and keeps request construction, transport, and JSON
response parsing separate.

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

The tests use a local fake response and verify request headers, JSON bodies,
pagination links, Graph error payloads, and invalid JSON handling. A passing
test run is not evidence that a real tenant or token works.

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
print(response.next_link)  # continue with this URL for another page
```

For production use, add application-specific retry, logging redaction,
pagination policy, and token acquisition rather than hard-coding credentials.
