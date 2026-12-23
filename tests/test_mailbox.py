from __future__ import annotations

from pathlib import Path

import pytest
from pydantic import ValidationError

from hermes_outlook.config import Settings
from hermes_outlook.errors import InvalidArgumentError, PermissionDeniedError
from hermes_outlook.mailbox import normalize_mailbox, resolve_target, resolve_user_target


def app_settings(tmp_path: Path, **overrides: object) -> Settings:
    values: dict[str, object] = {
        "client_id": "client",
        "tenant_id": "contoso.onmicrosoft.com",
        "token_cache_path": tmp_path / "cache.bin",
        "auth_mode": "app",
        "enable_app_mode": True,
        "app_cert_paths": (tmp_path / "graph.pfx",),
        "mailbox_allowlist": ("shared@contoso.com", "ops@contoso.com"),
        "default_mailbox": "shared@contoso.com",
    }
    values.update(overrides)
    return Settings(**values)


def test_delegated_default_uses_me(settings: Settings) -> None:
    target = resolve_target(settings)
    assert target.mode == "delegated"
    assert target.prefix == "/me"
    assert target.mailbox is None


def test_delegated_rejects_another_mailbox(settings: Settings) -> None:
    with pytest.raises(InvalidArgumentError, match="signed-in mailbox"):
        resolve_target(settings, "other@contoso.com")


def test_delegated_allows_configured_mailbox_user(tmp_path: Path) -> None:
    settings = Settings(
        client_id="client",
        tenant_id="contoso.onmicrosoft.com",
        token_cache_path=tmp_path / "cache.bin",
        mailbox_user="me@contoso.com",
    )
    target = resolve_target(settings, "ME@contoso.com")
    assert target.mode == "delegated"
    assert target.prefix == "/me"
    assert target.mailbox == "ME@contoso.com"


def test_app_mode_uses_allowlisted_user_prefix(tmp_path: Path) -> None:
    settings = app_settings(tmp_path)
    target = resolve_target(settings, "ops@contoso.com")
    assert target.mode == "app"
    assert target.mailbox == "ops@contoso.com"
    assert target.prefix == "/users/ops%40contoso.com"


def test_app_mode_uses_default_mailbox(tmp_path: Path) -> None:
    settings = app_settings(tmp_path)
    target = resolve_target(settings)
    assert target.mode == "app"
    assert target.mailbox == "shared@contoso.com"


def test_app_mode_rejects_unlisted_mailbox(tmp_path: Path) -> None:
    settings = app_settings(tmp_path)
    with pytest.raises(PermissionDeniedError, match="ALLOWLIST"):
        resolve_target(settings, "ceo@contoso.com")


def test_auto_mode_chooses_app_for_shared_mailbox(tmp_path: Path) -> None:
    settings = app_settings(
        tmp_path,
        auth_mode="auto",
        mailbox_user="me@contoso.com",
    )
    shared = resolve_target(settings, "shared@contoso.com")
    assert shared.mode == "app"
    signed_in = resolve_target(settings, "me@contoso.com")
    assert signed_in.mode == "delegated"


def test_auto_mode_without_default_uses_delegated(tmp_path: Path) -> None:
    settings = app_settings(
        tmp_path,
        auth_mode="auto",
        default_mailbox=None,
    )
    target = resolve_target(settings)
    assert target.mode == "delegated"
    assert target.prefix == "/me"
    assert target.mailbox is None


def test_app_mode_requires_explicit_enable(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="OUTLOOK_ENABLE_APP_MODE"):
        app_settings(tmp_path, enable_app_mode=False)


def test_app_mode_rejects_multi_tenant_authority(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="specific workforce"):
        app_settings(tmp_path, tenant_id="consumers")


def test_app_mode_requires_allowlist(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="OUTLOOK_MAILBOX_ALLOWLIST"):
        app_settings(tmp_path, mailbox_allowlist=(), default_mailbox=None)


def test_default_mailbox_must_be_allowlisted(tmp_path: Path) -> None:
    with pytest.raises(ValidationError, match="OUTLOOK_DEFAULT_MAILBOX"):
        app_settings(tmp_path, default_mailbox="ceo@contoso.com")


def test_normalize_mailbox_rejects_path_characters() -> None:
    with pytest.raises(InvalidArgumentError):
        normalize_mailbox("user@contoso.com/../admin")
    with pytest.raises(InvalidArgumentError):
        normalize_mailbox("user name@contoso.com")


def test_resolve_user_target_forces_app_mode(tmp_path: Path) -> None:
    settings = app_settings(tmp_path, auth_mode="delegated")
    target = resolve_user_target(settings, "ops@contoso.com")
    assert target.mode == "app"
    assert target.prefix == "/users/ops%40contoso.com"


def test_resolve_user_target_rejects_unlisted_mailbox(tmp_path: Path) -> None:
    settings = app_settings(tmp_path)
    with pytest.raises(PermissionDeniedError, match="ALLOWLIST"):
        resolve_user_target(settings, "ceo@contoso.com")


def test_resolve_user_target_requires_mailbox(tmp_path: Path) -> None:
    settings = app_settings(tmp_path)
    with pytest.raises(InvalidArgumentError, match="required"):
        resolve_user_target(settings, None)
