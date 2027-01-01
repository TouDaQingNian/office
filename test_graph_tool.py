import json
import os
import unittest
import datetime as dt
from contextlib import redirect_stderr, redirect_stdout
from io import BytesIO
from io import StringIO
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs
from unittest.mock import patch

from graph_tool import (
    GraphAPIError,
    GraphError,
    BatchItem,
    BatchResponse,
    ChangeNotification,
    DeltaPage,
    ErrorCategory,
    GraphResponse,
    OAuthConfig,
    OAuthTokenError,
    RequestSummary,
    SubscriptionSpec,
    UPLOAD_FRAGMENT_ALIGNMENT,
    UploadSession,
    build_batch_request,
    build_delta_request,
    build_subscription_request,
    build_validation_response,
    build_client_credentials_request,
    build_refresh_token_request,
    build_upload_chunk_request,
    build_upload_session_request,
    classify_graph_error,
    build_request,
    main,
    paginate,
    parse_response,
    parse_batch_response,
    parse_delta_response,
    parse_change_notifications,
    parse_subscription_response,
    parse_token_response,
    parse_upload_progress_response,
    parse_upload_session_response,
    send,
    send_batch,
    iter_delta,
)


class FakeResponse:
    def __init__(self, status, body, headers=None):
        self.status = status
        self._body = body
        self.headers = headers or {}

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

    def test_build_request_supports_binary_content_uploads(self):
        request = build_request(
            "/drives/drive-id/items/item-id/content",
            "local-token",
            method="put",
            raw_body=b"office-file-bytes",
            content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

        self.assertEqual(request.get_method(), "PUT")
        self.assertEqual(request.data, b"office-file-bytes")
        self.assertEqual(
            request.headers.get("Content-type"),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

    def test_build_request_rejects_invalid_body_and_url_combinations(self):
        with self.assertRaises(ValueError):
            build_request("", "local-token")
        with self.assertRaises(ValueError):
            build_request("https://example.invalid/me", "local-token")
        with self.assertRaises(ValueError):
            build_request("/me", "local-token", body={"x": 1}, raw_body=b"x")
        with self.assertRaises(ValueError):
            build_request("/me", "local-token", content_type="application/json\nX-Injected: yes")
        with self.assertRaises(ValueError):
            build_request("/me", "local-token", content_type="application/json")

    def test_build_batch_request_serializes_json_batch_items(self):
        request = build_batch_request(
            "local-token",
            [
                BatchItem("one", "get", "/me"),
                BatchItem("two", "POST", "/users", {"Content-Type": "application/json"}, {"displayName": "Ada"}),
            ],
        )

        payload = json.loads(request.data)
        self.assertEqual(request.full_url, "https://graph.microsoft.com/v1.0/$batch")
        self.assertEqual(request.get_method(), "POST")
        self.assertEqual(request.headers.get("Content-type"), "application/json")
        self.assertEqual(payload["requests"][0], {"id": "one", "method": "GET", "url": "/me"})
        self.assertEqual(payload["requests"][1]["body"], {"displayName": "Ada"})

    def test_build_batch_request_validates_size_ids_urls_and_methods(self):
        with self.assertRaises(ValueError):
            build_batch_request("local-token", [])
        with self.assertRaises(ValueError):
            build_batch_request("local-token", [BatchItem("same", "GET", "/me"), BatchItem("same", "GET", "/me")])
        with self.assertRaises(ValueError):
            build_batch_request("local-token", [BatchItem("one", "OPTIONS", "/me")])
        with self.assertRaises(ValueError):
            build_batch_request("local-token", [BatchItem("one", "GET", "https://graph.microsoft.com/v1.0/me")])
        with self.assertRaises(ValueError):
            build_batch_request(
                "local-token",
                [BatchItem(str(index), "GET", "/me") for index in range(21)],
            )

    def test_parse_batch_response_preserves_partial_failures(self):
        raw = json.dumps(
            {
                "responses": [
                    {"id": "one", "status": 200, "headers": {"Content-Type": "application/json"}, "body": {"id": "1"}},
                    {"id": "two", "status": 404, "body": {"error": {"code": "NotFound"}}},
                ]
            }
        )

        responses = parse_batch_response(200, raw)

        self.assertEqual(len(responses), 2)
        self.assertEqual(responses[0].body, {"id": "1"})
        self.assertEqual(responses[0].headers["Content-Type"], "application/json")
        self.assertEqual(responses[1].status, 404)
        self.assertEqual(responses[1].body["error"]["code"], "NotFound")

    def test_parse_batch_response_rejects_malformed_items(self):
        with self.assertRaises(GraphError):
            parse_batch_response(200, '{"responses":[{"id":"one"}]}')
        with self.assertRaises(GraphError):
            parse_batch_response(200, '{"responses":[{"id":"one","status":200},{"id":"one","status":200}]}')

    @patch("graph_tool.send")
    def test_send_batch_returns_each_subrequest_response(self, send_mock):
        send_mock.return_value = GraphResponse(
            200,
            {"responses": [{"id": "one", "status": 200, "body": {"id": "1"}}]},
        )

        responses = send_batch("local-token", [BatchItem("one", "GET", "/me")])

        self.assertEqual(responses[0].body, {"id": "1"})
        request = send_mock.call_args.args[0]
        self.assertEqual(request.full_url, "https://graph.microsoft.com/v1.0/$batch")

    def test_build_delta_request_supports_initial_token_and_opaque_link(self):
        initial = build_delta_request(
            "/users/delta",
            "local-token",
            delta_token="checkpoint-1",
            query={"$select": "id,displayName"},
        )
        resumed = build_delta_request(
            "/users/delta",
            "local-token",
            delta_link="https://graph.microsoft.com/v1.0/users/delta?$deltatoken=opaque",
        )

        self.assertIn("%24deltatoken=checkpoint-1", initial.full_url)
        self.assertIn("%24select=id%2CdisplayName", initial.full_url)
        self.assertEqual(resumed.full_url, "https://graph.microsoft.com/v1.0/users/delta?$deltatoken=opaque")

    def test_build_delta_request_rejects_conflicting_resume_options(self):
        with self.assertRaises(ValueError):
            build_delta_request("/users/delta", "local-token", delta_token="", query={})
        with self.assertRaises(ValueError):
            build_delta_request(
                "/users/delta",
                "local-token",
                delta_link="https://graph.microsoft.com/v1.0/users/delta?token=x",
                query={"$select": "id"},
            )
        with self.assertRaises(ValueError):
            build_delta_request(
                "/users/delta",
                "local-token",
                delta_token="one",
                query={"$deltatoken": "two"},
            )

    def test_parse_delta_response_distinguishes_next_and_delta_links(self):
        page = parse_delta_response(
            200,
            json.dumps(
                {
                    "value": [{"id": "1"}],
                    "@odata.nextLink": "https://graph.microsoft.com/v1.0/users/delta?$skiptoken=x",
                }
            ),
        )
        complete = parse_delta_response(
            200,
            '{"value":[{"id":"2"}],"@odata.deltaLink":"https://graph.microsoft.com/v1.0/users/delta?$deltatoken=final"}',
        )

        self.assertEqual(page.items, ({"id": "1"},))
        self.assertFalse(page.complete)
        self.assertTrue(complete.complete)
        self.assertEqual(complete.delta_link, "https://graph.microsoft.com/v1.0/users/delta?$deltatoken=final")

    def test_parse_delta_response_rejects_invalid_link_shape(self):
        with self.assertRaises(GraphError):
            parse_delta_response(200, '{"value":{},"@odata.deltaLink":"x"}')
        with self.assertRaises(GraphError):
            parse_delta_response(200, '{"value":[],"@odata.nextLink":1}')
        with self.assertRaises(GraphError):
            parse_delta_response(200, '{"value":[],"@odata.nextLink":"x","@odata.deltaLink":"y"}')

    def test_build_subscription_request_formats_and_validates_payload(self):
        subscription = SubscriptionSpec(
            resource="/users",
            change_type=("created", "updated"),
            notification_url="https://hooks.example.test/graph",
            expiration_date_time=dt.datetime(2030, 1, 2, 3, 4, tzinfo=dt.timezone(dt.timedelta(hours=2))),
            client_state="state-123",
        )
        request = build_subscription_request("local-token", subscription)

        payload = json.loads(request.data)
        self.assertEqual(request.full_url, "https://graph.microsoft.com/v1.0/subscriptions")
        self.assertEqual(payload["changeType"], "created,updated")
        self.assertEqual(payload["expirationDateTime"], "2030-01-02T01:04:00Z")
        self.assertEqual(payload["clientState"], "state-123")

    def test_subscription_spec_rejects_invalid_values(self):
        base = {
            "resource": "/users",
            "change_type": "created",
            "notification_url": "https://hooks.example.test/graph",
            "expiration_date_time": "2030-01-02T00:00:00Z",
        }
        with self.assertRaises(ValueError):
            build_subscription_request("local-token", SubscriptionSpec(**{**base, "resource": "users"}))
        with self.assertRaises(ValueError):
            build_subscription_request("local-token", SubscriptionSpec(**{**base, "change_type": "moved"}))
        with self.assertRaises(ValueError):
            build_subscription_request("local-token", SubscriptionSpec(**{**base, "notification_url": "http://hooks.test"}))
        with self.assertRaises(ValueError):
            build_subscription_request(
                "local-token",
                SubscriptionSpec(**{**base, "expiration_date_time": dt.datetime(2030, 1, 2)}),
            )

    def test_parse_subscription_response_returns_typed_subscription(self):
        subscription = parse_subscription_response(
            201,
            json.dumps(
                {
                    "id": "sub-1",
                    "resource": "/users",
                    "changeType": "created,updated",
                    "notificationUrl": "https://hooks.example.test/graph",
                    "expirationDateTime": "2030-01-02T00:00:00Z",
                    "clientState": "state-123",
                }
            ),
        )

        self.assertEqual(subscription.id, "sub-1")
        self.assertEqual(subscription.change_type, ("created", "updated"))
        self.assertEqual(subscription.client_state, "state-123")

    def test_validation_response_is_plain_text(self):
        status, headers, body = build_validation_response("validation-token")
        self.assertEqual((status, headers, body), (200, {"Content-Type": "text/plain"}, "validation-token"))
        with self.assertRaises(ValueError):
            build_validation_response("")

    def test_parse_change_notifications_validates_client_state(self):
        notifications = parse_change_notifications(
            json.dumps(
                {
                    "value": [
                        {
                            "subscriptionId": "sub-1",
                            "clientState": "state-123",
                            "changeType": "updated",
                            "resource": "users/user-1",
                            "resourceData": {"id": "user-1"},
                        }
                    ]
                }
            ),
            expected_client_state="state-123",
        )
        self.assertEqual(len(notifications), 1)
        self.assertEqual(notifications[0].subscription_id, "sub-1")
        self.assertEqual(notifications[0].resource_data["id"], "user-1")
        with self.assertRaises(GraphError):
            parse_change_notifications('{"value":[{"subscriptionId":"sub-1","clientState":"wrong"}]}', expected_client_state="state-123")

    @patch("graph_tool.send")
    def test_iter_delta_follows_next_link_to_final_checkpoint(self, send_mock):
        send_mock.side_effect = [
            GraphResponse(200, {"value": [{"id": "1"}], "@odata.nextLink": "https://graph.microsoft.com/v1.0/users/delta?$skiptoken=x"}),
            GraphResponse(200, {"value": [{"id": "2"}], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/users/delta?$deltatoken=final"}),
        ]

        pages = list(iter_delta("/users/delta", "local-token", delta_token="initial"))

        self.assertEqual([page.items for page in pages], [({"id": "1"},), ({"id": "2"},)])
        self.assertTrue(pages[-1].complete)
        self.assertEqual(send_mock.call_count, 2)
        self.assertIn("%24deltatoken=initial", send_mock.call_args_list[0].args[0].full_url)
        self.assertEqual(
            send_mock.call_args_list[1].args[0].full_url,
            "https://graph.microsoft.com/v1.0/users/delta?$skiptoken=x",
        )

    def test_parse_response_extracts_odata_next_link(self):
        response = parse_response(
            200,
            json.dumps({"value": [{"id": "1"}], "@odata.nextLink": "https://next.example"}),
            {"request-id": "req-123", "client-request-id": "client-456"},
        )
        self.assertEqual(response.data["value"][0]["id"], "1")
        self.assertEqual(response.next_link, "https://next.example")
        self.assertEqual(response.request_id, "req-123")
        self.assertEqual(response.client_request_id, "client-456")
        self.assertEqual(response.headers["request-id"], "req-123")

    def test_parse_response_exposes_graph_error_code(self):
        with self.assertRaises(GraphAPIError) as caught:
            parse_response(
                403,
                '{"error":{"code":"Forbidden","message":"No access"}}',
                {"Request-Id": "req-denied"},
            )
        self.assertEqual(caught.exception.status, 403)
        self.assertEqual(caught.exception.code, "Forbidden")
        self.assertEqual(caught.exception.request_id, "req-denied")
        self.assertIn("No access", str(caught.exception))

    def test_graph_errors_have_actionable_categories(self):
        cases = [
            (401, "InvalidAuthenticationToken", ErrorCategory.AUTHENTICATION, False),
            (403, "AccessDenied", ErrorCategory.AUTHORIZATION, False),
            (400, "InvalidRequest", ErrorCategory.VALIDATION, False),
            (404, "Request_ResourceNotFound", ErrorCategory.NOT_FOUND, False),
            (409, "Conflict", ErrorCategory.CONFLICT, False),
            (429, "TooManyRequests", ErrorCategory.RATE_LIMITED, True),
            (503, "ServiceUnavailable", ErrorCategory.TRANSIENT, True),
            (500, "InternalServerError", ErrorCategory.SERVER, True),
        ]
        for status, code, category, retryable in cases:
            with self.subTest(status=status):
                self.assertEqual(classify_graph_error(status, code), category)
                error = GraphAPIError(status, "message", code)
                self.assertEqual(error.category, category)
                self.assertEqual(error.retryable, retryable)

    def test_client_credentials_request_is_form_encoded(self):
        config = OAuthConfig(
            tenant="contoso.onmicrosoft.com",
            client_id="client-id",
            client_secret="client-secret",
            scopes=("https://graph.microsoft.com/.default",),
        )
        request = build_client_credentials_request(config)
        fields = parse_qs(request.data.decode("utf-8"))

        self.assertEqual(request.full_url, "https://login.microsoftonline.com/contoso.onmicrosoft.com/oauth2/v2.0/token")
        self.assertEqual(request.get_method(), "POST")
        self.assertEqual(fields["grant_type"], ["client_credentials"])
        self.assertEqual(fields["client_id"], ["client-id"])
        self.assertEqual(fields["client_secret"], ["client-secret"])
        self.assertEqual(fields["scope"], ["https://graph.microsoft.com/.default"])

    def test_refresh_token_request_includes_refresh_token(self):
        config = OAuthConfig(tenant="common", client_id="client-id", client_secret="client-secret")
        request = build_refresh_token_request(config, "refresh-secret")
        fields = parse_qs(request.data.decode("utf-8"))

        self.assertEqual(fields["grant_type"], ["refresh_token"])
        self.assertEqual(fields["refresh_token"], ["refresh-secret"])
        self.assertEqual(request.headers.get("Content-type"), "application/x-www-form-urlencoded")

    def test_oauth_config_rejects_unsafe_authority_and_missing_secret(self):
        with self.assertRaises(ValueError):
            OAuthConfig(tenant="tenant/name", client_id="client-id").token_url()
        with self.assertRaises(ValueError):
            OAuthConfig(
                tenant="tenant",
                client_id="client-id",
                authority_host="http://login.microsoftonline.com",
            ).token_url()
        with self.assertRaises(ValueError):
            build_client_credentials_request(OAuthConfig(tenant="tenant", client_id="client-id"))
        with self.assertRaises(ValueError):
            build_refresh_token_request(OAuthConfig(tenant="tenant", client_id="client-id"), " ")

    def test_parse_token_response_returns_typed_tokens(self):
        response = parse_token_response(
            200,
            json.dumps(
                {
                    "access_token": "access-secret",
                    "token_type": "Bearer",
                    "expires_in": 3600,
                    "refresh_token": "refresh-secret",
                    "scope": "User.Read",
                }
            ),
        )
        self.assertEqual(response.access_token, "access-secret")
        self.assertEqual(response.expires_in, 3600)
        self.assertEqual(response.refresh_token, "refresh-secret")

    def test_parse_token_response_classifies_oauth_errors_safely(self):
        with self.assertRaises(OAuthTokenError) as caught:
            parse_token_response(
                400,
                '{"error":"invalid_client","error_description":"client authentication failed"}',
            )
        self.assertEqual(caught.exception.error, "invalid_client")
        self.assertIn("client authentication failed", str(caught.exception))
        self.assertNotIn("client-secret", str(caught.exception))

    def test_build_upload_session_request_serializes_conflict_policy(self):
        request = build_upload_session_request(
            "local-token",
            "/me/drive/root:/reports/annual.xlsx:",
            conflict_behavior="rename",
            defer_commit=True,
        )
        payload = json.loads(request.data)
        self.assertEqual(
            request.full_url,
            "https://graph.microsoft.com/v1.0/me/drive/root:/reports/annual.xlsx:/createUploadSession",
        )
        self.assertEqual(payload["item"]["@microsoft.graph.conflictBehavior"], "rename")
        self.assertTrue(payload["deferCommit"])

    def test_build_upload_chunk_request_sets_content_range_without_bearer_token(self):
        chunk = b"x" * UPLOAD_FRAGMENT_ALIGNMENT
        request = build_upload_chunk_request(
            "https://upload.example.test/session-token",
            chunk,
            0,
            UPLOAD_FRAGMENT_ALIGNMENT * 2,
        )
        self.assertEqual(request.get_method(), "PUT")
        self.assertEqual(request.data, chunk)
        self.assertEqual(request.headers["Content-range"], f"bytes 0-{UPLOAD_FRAGMENT_ALIGNMENT - 1}/{UPLOAD_FRAGMENT_ALIGNMENT * 2}")
        self.assertNotIn("Authorization", request.headers)

    def test_upload_chunk_validation_allows_final_partial_chunk(self):
        request = build_upload_chunk_request(
            "https://upload.example.test/session-token",
            b"last-bytes",
            UPLOAD_FRAGMENT_ALIGNMENT,
            UPLOAD_FRAGMENT_ALIGNMENT + len(b"last-bytes"),
        )
        self.assertEqual(request.data, b"last-bytes")
        with self.assertRaises(ValueError):
            build_upload_chunk_request(
                "https://upload.example.test/session-token",
                b"not-aligned",
                1,
                100,
            )

    def test_parse_upload_session_and_progress_responses(self):
        session = parse_upload_session_response(
            200,
            '{"uploadUrl":"https://upload.example.test/token","expirationDateTime":"2030-01-01T00:00:00Z","nextExpectedRanges":["0-327679"]}',
        )
        progress = parse_upload_progress_response(202, '{"nextExpectedRanges":["327680-"]}')
        completed = parse_upload_progress_response(201, '{"id":"item-1","name":"annual.xlsx"}')
        self.assertEqual(session.next_offset, 0)
        self.assertEqual(session.next_expected_ranges, ((0, 327679),))
        self.assertEqual(progress.next_expected_ranges, ((327680, None),))
        self.assertEqual(completed.item["id"], "item-1")

    def test_batch_response_classifies_subrequest_failure(self):
        response = BatchResponse("one", 403, {}, {"error": {"code": "AccessDenied"}})
        self.assertEqual(response.category, ErrorCategory.AUTHORIZATION)
        self.assertFalse(response.retryable)

    def test_send_uses_local_fake_transport(self):
        request = build_request("/me", "local-test-token")
        fake = FakeResponse(200, b'{"id":"user-1"}', {"request-id": "req-789"})
        with patch("graph_tool.urlopen", return_value=fake) as urlopen_mock:
            response = send(request)

        urlopen_mock.assert_called_once()
        self.assertEqual(response.data, {"id": "user-1"})
        self.assertEqual(response.request_id, "req-789")

    @patch("graph_tool.urlopen")
    def test_send_emits_token_safe_success_summary(self, urlopen_mock):
        urlopen_mock.return_value = FakeResponse(200, b'{"id":"user-1"}')
        summaries = []

        send(
            build_request("/me", "secret-token", query={"$filter": "displayName eq 'Ada'"}),
            on_summary=summaries.append,
        )

        self.assertEqual(len(summaries), 1)
        summary = summaries[0]
        self.assertEqual(summary.method, "GET")
        self.assertEqual(summary.url, "https://graph.microsoft.com/v1.0/me")
        self.assertEqual(summary.status, 200)
        self.assertEqual(summary.attempts, 1)
        self.assertEqual(summary.response_bytes, len(b'{"id":"user-1"}'))
        self.assertIsNone(summary.error)
        self.assertNotIn("secret-token", str(summary.to_dict()))
        self.assertNotIn("$filter", str(summary.to_dict()))

    @patch("graph_tool.urlopen")
    def test_send_emits_error_summary_after_http_failure(self, urlopen_mock):
        urlopen_mock.side_effect = HTTPError(
            "https://graph.microsoft.com/v1.0/me",
            403,
            "Forbidden",
            {"request-id": "req-denied"},
            BytesIO(b'{"error":{"code":"AccessDenied","message":"No access"}}'),
        )
        summaries = []

        with self.assertRaises(GraphAPIError):
            send(build_request("/me", "local-token"), on_summary=summaries.append)

        self.assertEqual(len(summaries), 1)
        self.assertEqual(summaries[0].status, 403)
        self.assertEqual(summaries[0].request_id, "req-denied")
        self.assertIn("No access", summaries[0].error)

    @patch("graph_tool.urlopen")
    def test_send_retries_rate_limit_using_retry_after(self, urlopen_mock):
        urlopen_mock.side_effect = [
            HTTPError(
                "https://graph.microsoft.com/v1.0/me",
                429,
                "Too Many Requests",
                {"Retry-After": "3"},
                BytesIO(b'{"error":{"code":"TooManyRequests","message":"slow down"}}'),
            ),
            FakeResponse(200, b'{"id":"user-1"}'),
        ]
        sleeps = []

        response = send(
            build_request("/me", "local-test-token"),
            max_retries=1,
            backoff_factor=0.1,
            sleep=sleeps.append,
        )

        self.assertEqual(response.data, {"id": "user-1"})
        self.assertEqual(sleeps, [3.0])
        self.assertEqual(urlopen_mock.call_count, 2)

    @patch("graph_tool.urlopen")
    def test_send_uses_exponential_backoff_for_transient_server_error(self, urlopen_mock):
        error_body = b'{"error":{"code":"ServiceUnavailable","message":"try again"}}'
        urlopen_mock.side_effect = [
            HTTPError("https://graph.microsoft.com/v1.0/me", 503, "Unavailable", {}, BytesIO(error_body)),
            HTTPError("https://graph.microsoft.com/v1.0/me", 503, "Unavailable", {}, BytesIO(error_body)),
            FakeResponse(200, b'{"id":"user-1"}'),
        ]
        sleeps = []

        response = send(
            build_request("/me", "local-test-token"),
            max_retries=2,
            backoff_factor=0.25,
            sleep=sleeps.append,
        )

        self.assertEqual(response.data, {"id": "user-1"})
        self.assertEqual(sleeps, [0.25, 0.5])

    @patch("graph_tool.urlopen")
    def test_send_retries_temporary_url_error(self, urlopen_mock):
        urlopen_mock.side_effect = [
            URLError("temporary DNS failure"),
            FakeResponse(200, b'{"id":"user-1"}'),
        ]
        sleeps = []

        response = send(build_request("/me", "local-test-token"), max_retries=1, sleep=sleeps.append)

        self.assertEqual(response.data, {"id": "user-1"})
        self.assertEqual(sleeps, [0.5])

    def test_send_rejects_invalid_retry_options(self):
        request = build_request("/me", "local-test-token")
        with self.assertRaises(ValueError):
            send(request, max_retries=-1)
        with self.assertRaises(ValueError):
            send(request, backoff_factor=-0.1)

    def test_parse_response_rejects_invalid_json(self):
        with self.assertRaises(GraphError):
            parse_response(200, "not-json")

    @patch("graph_tool.send")
    def test_paginate_follows_next_links(self, send_mock):
        send_mock.side_effect = [
            GraphResponse(200, {"value": [{"id": "1"}]}, "https://graph.microsoft.com/v1.0/users?$skip=1"),
            GraphResponse(200, {"value": [{"id": "2"}]}),
        ]

        pages = list(paginate("/users", "local-token"))

        self.assertEqual([page.data["value"][0]["id"] for page in pages], ["1", "2"])
        self.assertEqual(send_mock.call_count, 2)
        first_request = send_mock.call_args_list[0].args[0]
        second_request = send_mock.call_args_list[1].args[0]
        self.assertEqual(first_request.full_url, "https://graph.microsoft.com/v1.0/users")
        self.assertEqual(second_request.full_url, "https://graph.microsoft.com/v1.0/users?$skip=1")

    @patch("graph_tool.send")
    def test_paginate_honors_max_pages(self, send_mock):
        send_mock.return_value = GraphResponse(
            200, {"value": []}, "https://graph.microsoft.com/v1.0/users?$skip=next"
        )

        pages = list(paginate("/users", "local-token", max_pages=1))

        self.assertEqual(len(pages), 1)
        send_mock.assert_called_once()

    @patch("graph_tool.send")
    def test_paginate_detects_repeated_next_link(self, send_mock):
        repeated = "https://graph.microsoft.com/v1.0/users"
        send_mock.return_value = GraphResponse(200, {"value": []}, repeated)

        with self.assertRaises(GraphError) as caught:
            list(paginate("/users", "local-token"))
        self.assertIn("repeated nextLink", str(caught.exception))

    def test_paginate_rejects_invalid_max_pages(self):
        with self.assertRaises(ValueError):
            list(paginate("/users", "local-token", max_pages=0))

    @patch("graph_tool.send")
    def test_cli_passes_timeout_retry_options_and_compacts_json(self, send_mock):
        send_mock.return_value = GraphResponse(200, {"id": "user-1"})
        output = StringIO()

        with redirect_stdout(output):
            exit_code = main(
                [
                    "/me",
                    "--token",
                    "local-token",
                    "--timeout",
                    "4.5",
                    "--max-retries",
                    "2",
                    "--backoff-factor",
                    "0.25",
                    "--compact",
                ]
            )

        self.assertEqual(exit_code, 0)
        self.assertEqual(output.getvalue(), '{"id":"user-1"}\n')
        request = send_mock.call_args.args[0]
        self.assertEqual(request.full_url, "https://graph.microsoft.com/v1.0/me")
        self.assertEqual(send_mock.call_args.kwargs["timeout"], 4.5)
        self.assertEqual(send_mock.call_args.kwargs["max_retries"], 2)
        self.assertEqual(send_mock.call_args.kwargs["backoff_factor"], 0.25)

    @patch("graph_tool.send")
    def test_cli_reads_token_from_environment(self, send_mock):
        send_mock.return_value = GraphResponse(200, {"ok": True})
        output = StringIO()

        with patch.dict(os.environ, {"LOCAL_GRAPH_TOKEN": "environment-token"}), redirect_stdout(output):
            exit_code = main(["/me", "--token-env", "LOCAL_GRAPH_TOKEN"])

        self.assertEqual(exit_code, 0)
        request = send_mock.call_args.args[0]
        self.assertEqual(request.get_header("Authorization"), "Bearer environment-token")

    @patch("graph_tool.send", side_effect=GraphError("local transport failure"))
    def test_cli_reports_graph_error_without_exposing_token(self, send_mock):
        error_output = StringIO()
        with redirect_stderr(error_output):
            exit_code = main(["/me", "--token", "secret-token"])

        self.assertEqual(exit_code, 1)
        self.assertIn("local transport failure", error_output.getvalue())
        self.assertNotIn("secret-token", error_output.getvalue())

    @patch("graph_tool.send")
    def test_cli_summary_is_structured_and_written_to_stderr(self, send_mock):
        send_mock.return_value = GraphResponse(200, {"ok": True})
        error_output = StringIO()

        with redirect_stderr(error_output):
            exit_code = main(["/me", "--token", "local-token", "--summary"])
            callback = send_mock.call_args.kwargs["on_summary"]
            callback(
                RequestSummary(
                    method="GET",
                    url="https://graph.microsoft.com/v1.0/me",
                    status=200,
                    attempts=1,
                    elapsed_ms=4,
                    response_bytes=11,
                )
            )

        self.assertEqual(exit_code, 0)
        self.assertEqual(
            json.loads(error_output.getvalue()),
            {
                "event": "graph_request",
                "method": "GET",
                "url": "https://graph.microsoft.com/v1.0/me",
                "status": 200,
                "attempts": 1,
                "elapsed_ms": 4,
                "response_bytes": 11,
                "error": None,
                "request_id": None,
            },
        )


if __name__ == "__main__":
    unittest.main()
