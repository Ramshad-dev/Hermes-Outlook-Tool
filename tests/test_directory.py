from __future__ import annotations

from pathlib import Path
from typing import Any

import httpx
import pytest
from pydantic import ValidationError

from hermes_outlook.config import Settings
from hermes_outlook.errors import InvalidArgumentError, PermissionDeniedError
from hermes_outlook.graph import GraphClient
from hermes_outlook.models import GetUserInput, ListUsersInput
from hermes_outlook.services.directory import USER_SELECT, DirectoryService


class DummyAuth:
    def get_access_token(self, **kwargs: object) -> str:
        return "token"


def directory_with(settings: Settings, handler: Any) -> DirectoryService:
    graph = GraphClient(
        settings,
        DummyAuth(),
        prefix="/users",
        client=httpx.Client(transport=httpx.MockTransport(handler)),
        sleep=lambda _: None,
    )
    return DirectoryService(settings, graph=graph)


def app_settings(tmp_path: Path, **overrides: object) -> Settings:
    values: dict[str, object] = {
        "client_id": "client",
        "tenant_id": "contoso.onmicrosoft.com",
        "token_cache_path": tmp_path / "cache.bin",
        "auth_mode": "app",
        "enable_app_mode": True,
        "enable_user_directory": True,
        "app_cert_paths": (tmp_path / "graph.pfx",),
        "mailbox_allowlist": ("shared@contoso.com",),
        "default_mailbox": "shared@contoso.com",
    }
    values.update(overrides)
    return Settings(**values)


def test_list_users_uses_minimal_select_and_filter(
    settings: Settings,
) -> None:
    requests: list[httpx.Request] = []

    def handler(request: httpx.Request) -> httpx.Response:
        requests.append(request)
        return httpx.Response(
            200,
            json={
                "value": [
                    {
                        "id": "user-1",
                        "displayName": "Ops",
                        "mail": "ops@contoso.com",
                        "userPrincipalName": "ops@contoso.com",
                    }
                ]
            },
        )

    result = directory_with(settings, handler).list_users(
        ListUsersInput(limit=5, query="O'Brien")
    )
    assert result["count"] == 1
    assert result["users"] == [
        {
            "user_id": "user-1",
            "display_name": "Ops",
            "mail": "ops@contoso.com",
            "user_principal_name": "ops@contoso.com",
        }
    ]
    params = requests[0].url.params
    assert params["$select"] == USER_SELECT
    assert params["$top"] == "5"
    assert "$filter" in params
    assert "O''Brien" in params["$filter"]


def test_list_users_follows_collection_next_link(settings: Settings) -> None:
    links: list[httpx.URL] = []
    next_link = "https://graph.microsoft.com/v1.0/users?$skiptoken=abc"

    def handler(request: httpx.Request) -> httpx.Response:
        links.append(request.url)
        return httpx.Response(200, json={"value": []})

    result = directory_with(settings, handler).list_users(
        ListUsersInput(next_link=next_link)
    )
    assert result == {"users": [], "count": 0, "next_link": None}
    assert str(links[0]) == next_link


def test_list_users_rejects_next_link_outside_collection(
    settings: Settings,
) -> None:
    service = directory_with(
        settings,
        lambda request: httpx.Response(200, json={"value": []}),
    )
    with pytest.raises(InvalidArgumentError):
        service.list_users(
            ListUsersInput(
                next_link="https://graph.microsoft.com/v1.0/users/other@contoso.com/messages"
            )
        )


def test_list_users_drops_invalid_pagination_link(settings: Settings) -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            200,
            json={
                "value": [],
                "@odata.nextLink": (
                    "https://graph.microsoft.com/v1.0/users/other/messages"
                ),
            },
        )

    result = directory_with(settings, handler).list_users(ListUsersInput())
    assert result["next_link"] is None


def test_get_user_encodes_identifier(settings: Settings) -> None:
    paths: list[str] = []

    def handler(request: httpx.Request) -> httpx.Response:
        paths.append(request.url.raw_path.decode())
        return httpx.Response(
            200,
            json={
                "id": "user-1",
                "displayName": "Ops",
                "mail": "ops@contoso.com",
                "userPrincipalName": "ops@contoso.com",
            },
        )

    result = directory_with(settings, handler).get_user("ops@contoso.com")
    assert result["user_id"] == "user-1"
    assert paths == [
        "/v1.0/users/ops%40contoso.com?%24select="
        "id%2CdisplayName%2Cmail%2CuserPrincipalName"
    ]


def test_directory_permission_error_mentions_required_permission(
    settings: Settings,
) -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(
            403,
            json={
                "error": {
                    "code": "Authorization_RequestDenied",
                    "message": "Insufficient privileges",
                }
            },
        )

    service = directory_with(settings, handler)
    with pytest.raises(PermissionDeniedError, match="User.ReadBasic.All"):
        service.get_user("ops@contoso.com")


def test_get_user_input_validates_identifier() -> None:
    with pytest.raises(ValidationError):
        GetUserInput(user_id="user/../admin")
    assert GetUserInput(user_id="ops@contoso.com").user_id == "ops@contoso.com"


def test_user_directory_requires_app_mode(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="GRAPH_AUTH_MODE=app or auto"):
        app_settings(
            tmp_path,
            auth_mode="delegated",
            mailbox_allowlist=(),
            default_mailbox=None,
        )


def test_user_directory_requires_enable_app_mode(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="OUTLOOK_ENABLE_APP_MODE"):
        app_settings(tmp_path, enable_app_mode=False)


def test_user_directory_requires_specific_tenant(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="specific workforce"):
        app_settings(tmp_path, tenant_id="organizations")


def test_user_directory_requires_certificate(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="GRAPH_CERT_PATHS"):
        app_settings(tmp_path, app_cert_paths=())
