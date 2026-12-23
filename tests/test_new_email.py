from __future__ import annotations

from pathlib import Path
from typing import Any

import httpx

from hermes_outlook.config import Settings
from hermes_outlook.graph import GraphClient
from hermes_outlook.models import NewEmailsInput
from hermes_outlook.services import OutlookService
from hermes_outlook.state import WatermarkStore

MESSAGE = {
    "id": "msg1",
    "conversationId": "conv1",
    "subject": "New mail",
    "from": {"emailAddress": {"name": "Boss", "address": "boss@example.com"}},
    "receivedDateTime": "2026-01-02T03:04:05Z",
    "importance": "normal",
    "isRead": False,
    "isDraft": False,
    "hasAttachments": False,
    "bodyPreview": "Please review",
    "parentFolderId": "inbox",
    "webLink": "https://outlook.office.com/mail/id/msg1",
    "categories": [],
    "flag": {"flagStatus": "notFlagged"},
}


class DummyAuth:
    def get_access_token(self, **kwargs: object) -> str:
        return "test-token"


def make_service(
    settings: Settings,
    handler: Any,
    store: WatermarkStore,
    *,
    mailbox: str | None = None,
) -> OutlookService:
    prefix = "/me"
    if mailbox:
        from hermes_outlook.graph import quote_segment

        prefix = f"/users/{quote_segment(mailbox)}"
    graph = GraphClient(
        settings,
        DummyAuth(),
        prefix=prefix,
        client=httpx.Client(transport=httpx.MockTransport(handler)),
        sleep=lambda _: None,
    )
    return OutlookService(
        settings,
        mailbox=mailbox,
        auth=DummyAuth(),
        graph=graph,
        store=store,
    )


def test_scan_advances_watermark_and_deduplicates(
    settings: Settings,
    tmp_path: Path,
) -> None:
    requests: list[httpx.Request] = []

    def handler(request: httpx.Request) -> httpx.Response:
        requests.append(request)
        return httpx.Response(200, json={"value": [MESSAGE]})

    with WatermarkStore(tmp_path / "state.db") as store:
        service = make_service(settings, handler, store)
        first = service.search_new_emails(NewEmailsInput(limit_per_mailbox=10))
        assert first["count"] == 1
        assert first["emails"][0]["message_id"] == "msg1"
        assert first["folders"][0]["watermark"] == "2026-01-02T03:04:05Z"
        assert "receivedDateTime ge" in requests[0].url.params["$filter"]

        second = service.search_new_emails(NewEmailsInput(limit_per_mailbox=10))
        assert second["count"] == 0
        assert "receivedDateTime ge 2026-01-02T03:04:05Z" in requests[1].url.params[
            "$filter"
        ]
        service.close()


def test_scan_without_advancing_returns_same_messages(
    settings: Settings,
    tmp_path: Path,
) -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json={"value": [MESSAGE]})

    with WatermarkStore(tmp_path / "state.db") as store:
        service = make_service(settings, handler, store)
        request = NewEmailsInput(advance_watermark=False)
        assert service.search_new_emails(request)["count"] == 1
        assert service.search_new_emails(request)["count"] == 1
        assert store.get_watermark("default:default:inbox") is None
        service.close()


def test_scan_honors_explicit_since(settings: Settings, tmp_path: Path) -> None:
    requests: list[httpx.Request] = []

    def handler(request: httpx.Request) -> httpx.Response:
        requests.append(request)
        return httpx.Response(200, json={"value": []})

    with WatermarkStore(tmp_path / "state.db") as store:
        service = make_service(settings, handler, store)
        result = service.search_new_emails(
            NewEmailsInput(
                since="2026-01-01T00:00:00Z",
                advance_watermark=False,
            )
        )
        assert result["count"] == 0
        assert "receivedDateTime ge 2026-01-01T00:00:00Z" in requests[0].url.params[
            "$filter"
        ]
        service.close()


def test_scan_respects_limit_and_reports_truncation(
    settings: Settings,
    tmp_path: Path,
) -> None:
    messages = [
        {**MESSAGE, "id": f"msg{index}", "receivedDateTime": f"2026-01-0{index}T00:00:00Z"}
        for index in range(1, 4)
    ]

    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json={"value": messages})

    with WatermarkStore(tmp_path / "state.db") as store:
        service = make_service(settings, handler, store)
        result = service.search_new_emails(NewEmailsInput(limit_per_mailbox=2))
        assert result["count"] == 2
        assert result["truncated"] is True
        assert result["folders"][0]["watermark"] == "2026-01-02T00:00:00Z"
        service.close()


def test_scan_can_include_body(settings: Settings, tmp_path: Path) -> None:
    requests: list[httpx.Request] = []

    def handler(request: httpx.Request) -> httpx.Response:
        requests.append(request)
        payload = dict(MESSAGE)
        payload["body"] = {
            "contentType": "html",
            "content": "<p>Hello</p><script>steal()</script>",
        }
        return httpx.Response(200, json={"value": [payload]})

    with WatermarkStore(tmp_path / "state.db") as store:
        service = make_service(settings, handler, store)
        result = service.search_new_emails(
            NewEmailsInput(include_body=True, advance_watermark=False)
        )
        assert "body" in requests[0].url.params["$select"]
        assert "Hello" in result["emails"][0]["body_text"]
        assert "steal" not in result["emails"][0]["body_text"]
        service.close()


def test_scan_uses_shared_mailbox_prefix(
    settings: Settings,
    tmp_path: Path,
) -> None:
    app_settings = Settings(
        client_id="client",
        tenant_id="contoso.onmicrosoft.com",
        token_cache_path=tmp_path / "cache.bin",
        auth_mode="app",
        enable_app_mode=True,
        app_cert_paths=(tmp_path / "graph.pfx",),
        mailbox_allowlist=("shared@contoso.com",),
        default_mailbox="shared@contoso.com",
    )
    seen_urls: list[str] = []

    def handler(request: httpx.Request) -> httpx.Response:
        seen_urls.append(str(request.url))
        return httpx.Response(200, json={"value": [MESSAGE]})

    with WatermarkStore(tmp_path / "state.db") as store:
        service = make_service(
            app_settings,
            handler,
            store,
            mailbox="shared@contoso.com",
        )
        result = service.search_new_emails(NewEmailsInput(limit_per_mailbox=10))
        assert result["count"] == 1
        assert result["emails"][0]["mailbox"] == "shared@contoso.com"
        assert "/users/shared%40contoso.com/mailFolders/inbox/messages" in seen_urls[0]
        service.close()
