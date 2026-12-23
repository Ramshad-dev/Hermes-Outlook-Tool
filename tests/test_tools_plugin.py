from __future__ import annotations

import json
from typing import Any

import pytest

from hermes_outlook import tools
from hermes_outlook.errors import AuthenticationRequiredError, PermissionDeniedError
from hermes_outlook.plugin import register
from hermes_outlook.schemas import TOOL_SCHEMAS
from hermes_outlook.tools import TOOL_HANDLERS


class FakeService:
    def __init__(self, mailbox: str | None = None) -> None:
        self.mailbox = mailbox
        self.last: Any = None

    def list_emails(self, request: Any) -> dict[str, Any]:
        self.last = request
        return {"emails": [], "count": 0, "next_link": None}

    def get_email(self, message_id: str) -> dict[str, Any]:
        self.last = message_id
        return {"message_id": message_id}

    def list_folders(self, request: Any) -> dict[str, Any]:
        self.last = request
        return {"folders": [], "count": 0}

    def search_new_emails(self, request: Any) -> dict[str, Any]:
        self.last = request
        mailbox = self.mailbox or "default"
        return {
            "emails": [
                {
                    "message_id": f"{mailbox}-1",
                    "mailbox": self.mailbox,
                    "received_at": "2026-01-02T03:04:05Z",
                }
            ],
            "count": 1,
            "mailbox": self.mailbox,
            "folders": [{"folder": "inbox", "count": 1}],
            "truncated": False,
            "state_key": request.state_key,
            "advanced_watermark": request.advance_watermark,
        }


def _patch_service(monkeypatch: pytest.MonkeyPatch, service: FakeService) -> None:
    monkeypatch.setattr(tools, "get_service", lambda mailbox=None: service)


def test_tool_success_envelope(monkeypatch: pytest.MonkeyPatch) -> None:
    fake = FakeService()
    _patch_service(monkeypatch, fake)
    payload = json.loads(tools.list_emails({"limit": 5}))
    assert payload["success"] is True
    assert payload["data"]["count"] == 0
    assert fake.last.limit == 5


def test_tool_validation_error(monkeypatch: pytest.MonkeyPatch) -> None:
    _patch_service(monkeypatch, FakeService())
    payload = json.loads(tools.list_emails({"limit": 0}))
    assert payload["success"] is False
    assert payload["error"]["code"] == "INVALID_ARGUMENT"
    assert payload["error"]["details"][0]["field"] == "limit"


def test_tool_missing_required_argument(monkeypatch: pytest.MonkeyPatch) -> None:
    _patch_service(monkeypatch, FakeService())
    payload = json.loads(tools.get_email({}))
    assert payload["success"] is False
    assert payload["error"]["code"] == "INVALID_ARGUMENT"


def test_tool_authentication_error(monkeypatch: pytest.MonkeyPatch) -> None:
    class FailingService(FakeService):
        def list_emails(self, request: Any) -> dict[str, Any]:
            raise AuthenticationRequiredError("log in")

    _patch_service(monkeypatch, FailingService())
    payload = json.loads(tools.list_emails({}))
    assert payload["success"] is False
    assert payload["error"]["code"] == "AUTH_REQUIRED"
    assert payload["error"]["retryable"] is False


def test_new_email_tool_aggregates_mailboxes(monkeypatch: pytest.MonkeyPatch) -> None:
    services = {
        "a@example.com": FakeService("a@example.com"),
        "b@example.com": FakeService("b@example.com"),
    }
    monkeypatch.setattr(
        tools, "get_service", lambda mailbox=None: services[str(mailbox)]
    )
    payload = json.loads(
        tools.search_new_emails(
            {
                "mailboxes": ["a@example.com", "b@example.com"],
                "state_key": "email-triage",
                "max_total": 10,
            }
        )
    )
    assert payload["success"] is True
    assert payload["data"]["count"] == 2
    assert payload["data"]["state_key"] == "email-triage"
    assert {item["mailbox"] for item in payload["data"]["emails"]} == {
        "a@example.com",
        "b@example.com",
    }


def test_new_email_tool_enforces_global_limit_before_scan(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    limits: list[tuple[str | None, int]] = []

    class LimitedService(FakeService):
        def search_new_emails(self, request: Any) -> dict[str, Any]:
            limits.append((self.mailbox, request.limit_per_mailbox))
            count = min(2, request.limit_per_mailbox)
            return {
                "emails": [
                    {
                        "message_id": f"{self.mailbox}-{index}",
                        "mailbox": self.mailbox,
                    }
                    for index in range(count)
                ],
                "count": count,
                "mailbox": self.mailbox,
                "folders": [{"folder": "inbox", "count": count}],
                "truncated": request.limit_per_mailbox < 2,
                "state_key": request.state_key,
                "advanced_watermark": request.advance_watermark,
            }

    services = {
        "a@example.com": LimitedService("a@example.com"),
        "b@example.com": LimitedService("b@example.com"),
    }
    monkeypatch.setattr(
        tools, "get_service", lambda mailbox=None: services[str(mailbox)]
    )
    payload = json.loads(
        tools.search_new_emails(
            {
                "mailboxes": ["a@example.com", "b@example.com"],
                "limit_per_mailbox": 5,
                "max_total": 3,
            }
        )
    )
    assert payload["success"] is True
    assert payload["data"]["count"] == 3
    assert payload["data"]["truncated"] is True
    assert limits == [("a@example.com", 3), ("b@example.com", 1)]


def test_new_email_tool_stops_scanning_at_max_total(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    calls: list[str | None] = []

    class LimitedService(FakeService):
        def search_new_emails(self, request: Any) -> dict[str, Any]:
            calls.append(self.mailbox)
            return {
                "emails": [{"message_id": "only", "mailbox": self.mailbox}],
                "count": 1,
                "mailbox": self.mailbox,
                "folders": [{"folder": "inbox", "count": 1}],
                "truncated": False,
                "state_key": request.state_key,
                "advanced_watermark": request.advance_watermark,
            }

    services = {
        "a@example.com": LimitedService("a@example.com"),
        "b@example.com": LimitedService("b@example.com"),
    }
    monkeypatch.setattr(
        tools, "get_service", lambda mailbox=None: services[str(mailbox)]
    )
    payload = json.loads(
        tools.search_new_emails(
            {
                "mailboxes": ["a@example.com", "b@example.com"],
                "max_total": 1,
            }
        )
    )
    assert payload["success"] is True
    assert payload["data"]["count"] == 1
    assert payload["data"]["truncated"] is True
    assert calls == ["a@example.com"]


def test_new_email_tool_rejects_mailbox_and_mailboxes(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _patch_service(monkeypatch, FakeService())
    payload = json.loads(
        tools.search_new_emails(
            {"mailbox": "a@example.com", "mailboxes": ["b@example.com"]}
        )
    )
    assert payload["success"] is False
    assert payload["error"]["code"] == "INVALID_ARGUMENT"


def test_tool_registry_is_complete() -> None:
    assert set(TOOL_SCHEMAS) == set(TOOL_HANDLERS)
    assert not any("send" in name or "delete" in name for name in TOOL_SCHEMAS)
    directory_tools = {"outlook_list_users", "outlook_get_user"}
    for name, schema in TOOL_SCHEMAS.items():
        assert schema["name"] == name
        assert schema["parameters"]["type"] == "object"
        assert schema["parameters"]["additionalProperties"] is False
        if name in directory_tools:
            assert "mailbox" not in schema["parameters"]["properties"]
        else:
            assert "mailbox" in schema["parameters"]["properties"]
    for name in ("outlook_list_user_emails", "outlook_list_user_drafts", "outlook_list_user_folders"):
        assert TOOL_SCHEMAS[name]["parameters"]["required"] == ["mailbox"]


def test_plugin_registers_tools_and_cli() -> None:
    class FakeCtx:
        def __init__(self) -> None:
            self.tools: list[dict[str, Any]] = []
            self.cli: list[dict[str, Any]] = []

        def register_tool(self, **kwargs: Any) -> None:
            self.tools.append(kwargs)

        def register_cli_command(self, **kwargs: Any) -> None:
            self.cli.append(kwargs)

    ctx = FakeCtx()
    register(ctx)
    assert len(ctx.tools) == len(TOOL_SCHEMAS) == 19
    assert all(tool["toolset"] == "outlook" for tool in ctx.tools)
    assert all(callable(tool["check_fn"]) for tool in ctx.tools)
    assert ctx.cli[0]["name"] == "outlook"


def test_manifest_has_no_send_or_delete_capability() -> None:
    manifest = (
        __import__("pathlib").Path(__file__).resolve().parents[1] / "plugin.yaml"
    ).read_text(encoding="utf-8")
    assert "outlook_send" not in manifest
    assert "outlook_delete" not in manifest
    assert "outlook_create_draft" in manifest
    assert "outlook_search_new_emails" in manifest


def test_directory_tools_call_directory_service(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class FakeDirectory:
        def __init__(self) -> None:
            self.list_request: Any = None
            self.user: str | None = None

        def list_users(self, request: Any) -> dict[str, Any]:
            self.list_request = request
            return {"users": [], "count": 0, "next_link": None}

        def get_user(self, user_id: str) -> dict[str, Any]:
            self.user = user_id
            return {"user_id": user_id}

    directory = FakeDirectory()
    monkeypatch.setattr(tools, "get_directory_service", lambda: directory)

    payload = json.loads(tools.list_users({"query": "ops", "limit": 5}))
    assert payload["success"] is True
    assert directory.list_request.query == "ops"
    assert directory.list_request.limit == 5

    payload = json.loads(tools.get_user({"user_id": "ops@contoso.com"}))
    assert payload["success"] is True
    assert directory.user == "ops@contoso.com"


def test_directory_tool_requires_enable_flag(
    monkeypatch: pytest.MonkeyPatch, settings: Any
) -> None:
    tools.reset_service()
    monkeypatch.setattr(tools, "load_settings", lambda: settings)
    with pytest.raises(PermissionDeniedError, match="OUTLOOK_ENABLE_USER_DIRECTORY"):
        tools.get_directory_service()


def test_user_mail_tools_require_allowlisted_mailbox(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    service = FakeService("ops@contoso.com")
    monkeypatch.setattr(tools, "get_user_service", lambda mailbox: service)

    payload = json.loads(
        tools.list_user_emails({"mailbox": "ops@contoso.com", "limit": 3})
    )
    assert payload["success"] is True
    assert service.last.mailbox == "ops@contoso.com"
    assert service.last.limit == 3

    payload = json.loads(tools.list_user_drafts({"mailbox": "ops@contoso.com"}))
    assert payload["success"] is True
    assert service.last.folder == "drafts"

    payload = json.loads(
        tools.list_user_folders(
            {"mailbox": "ops@contoso.com", "include_children": False}
        )
    )
    assert payload["success"] is True
    assert service.last.include_children is False
