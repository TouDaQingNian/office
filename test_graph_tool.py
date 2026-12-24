import json
import unittest
from unittest.mock import patch

from graph_tool import GraphAPIError, GraphError, build_request, parse_response, send


class FakeResponse:
    def __init__(self, status, body):
        self.status = status
        self._body = body

    def read(self):
        return self._body

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return None


class GraphToolTests(unittest.TestCase):
    def test_build_request_adds_auth_query_and_json_body(self):
        request = build_request(
            "/me/sendMail",
            "token-for-local-test",
            method="post",
            query={"$select": "id,displayName"},
            body={"message": {"subject": "Hello"}},
        )

        self.assertEqual(request.full_url, "https://graph.microsoft.com/v1.0/me/sendMail?%24select=id%2CdisplayName")
        self.assertEqual(request.get_method(), "POST")
        self.assertEqual(request.get_header("Authorization"), "Bearer token-for-local-test")
        self.assertEqual(json.loads(request.data), {"message": {"subject": "Hello"}})

    def test_build_request_rejects_empty_token(self):
        with self.assertRaises(ValueError):
            build_request("/me", " ")

    def test_parse_response_extracts_odata_next_link(self):
        response = parse_response(
            200,
            json.dumps({"value": [{"id": "1"}], "@odata.nextLink": "https://next.example"}),
        )
        self.assertEqual(response.data["value"][0]["id"], "1")
        self.assertEqual(response.next_link, "https://next.example")

    def test_parse_response_exposes_graph_error_code(self):
        with self.assertRaises(GraphAPIError) as caught:
            parse_response(403, '{"error":{"code":"Forbidden","message":"No access"}}')
        self.assertEqual(caught.exception.status, 403)
        self.assertEqual(caught.exception.code, "Forbidden")
        self.assertIn("No access", str(caught.exception))

    def test_send_uses_local_fake_transport(self):
        request = build_request("/me", "local-test-token")
        fake = FakeResponse(200, b'{"id":"user-1"}')
        with patch("graph_tool.urlopen", return_value=fake) as urlopen_mock:
            response = send(request)

        urlopen_mock.assert_called_once()
        self.assertEqual(response.data, {"id": "user-1"})

    def test_parse_response_rejects_invalid_json(self):
        with self.assertRaises(GraphError):
            parse_response(200, "not-json")


if __name__ == "__main__":
    unittest.main()
