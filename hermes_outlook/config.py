from __future__ import annotations

import os
from pathlib import Path
from typing import Literal
from urllib.parse import urlparse

from pydantic import BaseModel, Field, ValidationError, field_validator, model_validator

AuthMode = Literal["delegated", "app", "auto"]

DEFAULT_SCOPES = ("Mail.ReadWrite", "offline_access")
ALLOWED_SCOPES = {
    "Mail.Read",
    "Mail.ReadWrite",
    "offline_access",
    "openid",
    "profile",
    "User.Read",
}
FORBIDDEN_SCOPES = {"Mail.Send", "Mail.ReadWrite.All", "Mail.Read.All"}
ALLOWED_GRAPH_HOSTS = {
    "graph.microsoft.com",
    "graph.microsoft.us",
    "dod-graph.microsoft.us",
    "microsoftgraph.chinacloudapi.cn",
}
MULTI_TENANT_AUTHORITIES = {"common", "organizations", "consumers"}


class ConfigurationError(Exception):
    pass


def _default_state_path() -> Path:
    home = Path(os.environ.get("HERMES_HOME", str(Path.home() / ".hermes"))).expanduser()
    return home / "outlook" / "state.db"


def _normalize_mailboxes(values: tuple[str, ...]) -> tuple[str, ...]:
    result: list[str] = []
    seen: set[str] = set()
    for value in values:
        mailbox = value.strip()
        if not mailbox:
            continue
        key = mailbox.casefold()
        if key in seen:
            continue
        seen.add(key)
        result.append(mailbox)
    return tuple(result)


class Settings(BaseModel):
    client_id: str
    tenant_id: str = "organizations"
    redirect_uri: str = "http://localhost:8400"
    graph_base_url: str = "https://graph.microsoft.com/v1.0"
    token_cache_path: Path
    scopes: tuple[str, ...] = DEFAULT_SCOPES
    default_page_size: int = Field(default=20, ge=1, le=100)
    max_page_size: int = Field(default=100, ge=1, le=100)
    request_timeout: float = Field(default=30.0, gt=0, le=120)
    max_retries: int = Field(default=3, ge=0, le=5)
    max_body_chars: int = Field(default=20000, ge=1000, le=200000)
    max_preview_chars: int = Field(default=500, ge=100, le=2000)
    mailbox_user: str | None = None

    auth_mode: AuthMode = "delegated"
    enable_app_mode: bool = False
    enable_user_directory: bool = False
    app_client_id: str | None = None
    app_cert_paths: tuple[Path, ...] = ()
    app_cert_thumbprints: tuple[str, ...] = ()
    app_cert_passphrase: str | None = Field(default=None, repr=False)
    allow_all_mailboxes: bool = False
    mailbox_allowlist: tuple[str, ...] = ()
    default_mailbox: str | None = None
    state_db_path: Path = Field(default_factory=_default_state_path)

    @field_validator("client_id")
    @classmethod
    def _validate_client_id(cls, value: str) -> str:
        value = value.strip()
        if not value:
            raise ValueError("GRAPH_CLIENT_ID must not be empty")
        if any(character.isspace() for character in value):
            raise ValueError("GRAPH_CLIENT_ID must not contain whitespace")
        return value

    @field_validator("tenant_id")
    @classmethod
    def _validate_tenant_id(cls, value: str) -> str:
        value = value.strip()
        if not value:
            raise ValueError("GRAPH_TENANT_ID must not be empty")
        return value

    @field_validator("redirect_uri")
    @classmethod
    def _validate_redirect_uri(cls, value: str) -> str:
        value = value.strip()
        parsed = urlparse(value)
        if parsed.scheme not in {"http", "https"} or not parsed.hostname:
            raise ValueError("GRAPH_REDIRECT_URI must be an http or https URL")
        if parsed.hostname not in {"localhost", "127.0.0.1", "::1"}:
            raise ValueError("GRAPH_REDIRECT_URI must target localhost")
        if parsed.query or parsed.fragment:
            raise ValueError("GRAPH_REDIRECT_URI must not include a query or fragment")
        return value

    @field_validator("graph_base_url")
    @classmethod
    def _validate_graph_base_url(cls, value: str) -> str:
        value = value.strip().rstrip("/")
        parsed = urlparse(value)
        if parsed.scheme != "https":
            raise ValueError("GRAPH_BASE_URL must use https")
        if parsed.hostname not in ALLOWED_GRAPH_HOSTS:
            raise ValueError("GRAPH_BASE_URL must target a supported Microsoft Graph host")
        if parsed.query or parsed.fragment:
            raise ValueError("GRAPH_BASE_URL must not include a query or fragment")
        return value

    @field_validator("scopes")
    @classmethod
    def _validate_scopes(cls, value: tuple[str, ...]) -> tuple[str, ...]:
        scopes = tuple(dict.fromkeys(scope.strip() for scope in value if scope.strip()))
        if not scopes:
            raise ValueError("GRAPH_SCOPES must contain at least Mail.ReadWrite")
        forbidden = sorted(set(scopes) & FORBIDDEN_SCOPES)
        if forbidden:
            raise ValueError(
                f"Refusing over-broad or send-capable scopes: {', '.join(forbidden)}"
            )
        unsupported = sorted(set(scopes) - ALLOWED_SCOPES)
        if unsupported:
            raise ValueError(f"Unsupported scopes: {', '.join(unsupported)}")
        if "Mail.ReadWrite" not in scopes:
            raise ValueError("Mail.ReadWrite is required for drafts and organization")
        return scopes

    @field_validator("auth_mode", mode="before")
    @classmethod
    def _validate_auth_mode(cls, value: str) -> str:
        mode = str(value or "delegated").strip().lower()
        if mode not in {"delegated", "app", "auto"}:
            raise ValueError("GRAPH_AUTH_MODE must be delegated, app, or auto")
        return mode

    @field_validator("mailbox_allowlist")
    @classmethod
    def _validate_allowlist(cls, value: tuple[str, ...]) -> tuple[str, ...]:
        return _normalize_mailboxes(value)

    @field_validator("app_cert_paths")
    @classmethod
    def _validate_cert_paths(cls, value: tuple[Path, ...]) -> tuple[Path, ...]:
        paths: list[Path] = []
        seen: set[str] = set()
        for path in value:
            normalized = Path(path).expanduser()
            key = str(normalized).casefold()
            if key in seen:
                continue
            seen.add(key)
            paths.append(normalized)
        return tuple(paths)

    @model_validator(mode="after")
    def _validate_page_sizes(self) -> Settings:
        if self.default_page_size > self.max_page_size:
            raise ValueError("OUTLOOK_DEFAULT_PAGE_SIZE must not exceed OUTLOOK_MAX_PAGE_SIZE")
        return self

    @model_validator(mode="after")
    def _validate_app_mode(self) -> Settings:
        if self.auth_mode == "app":
            if not self.enable_app_mode:
                raise ValueError(
                    "App mode requires OUTLOOK_ENABLE_APP_MODE=true. "
                    "Refusing to enable tenant-wide application access implicitly."
                )
            if self.tenant_id.strip().casefold() in MULTI_TENANT_AUTHORITIES:
                raise ValueError(
                    "App mode requires a specific workforce GRAPH_TENANT_ID "
                    "(not common, organizations, or consumers)."
                )
            if not self.app_cert_paths:
                raise ValueError(
                    "App mode requires at least one certificate path in GRAPH_CERT_PATHS."
                )
            if not self.allow_all_mailboxes and not self.mailbox_allowlist:
                raise ValueError(
                    "App mode requires OUTLOOK_MAILBOX_ALLOWLIST or "
                    "OUTLOOK_ALLOW_ALL_MAILBOXES=true."
                )
            if (
                self.default_mailbox
                and not self.allow_all_mailboxes
                and not self.allows_mailbox(self.default_mailbox)
            ):
                raise ValueError(
                    "OUTLOOK_DEFAULT_MAILBOX must be listed in OUTLOOK_MAILBOX_ALLOWLIST."
                )
        if self.auth_mode == "auto" and self.enable_app_mode and not self.app_cert_paths:
            raise ValueError(
                "Auto mode with app access enabled requires GRAPH_CERT_PATHS."
            )
        if (
            self.auth_mode == "auto"
            and self.enable_app_mode
            and self.default_mailbox
            and not self.allow_all_mailboxes
            and not self.allows_mailbox(self.default_mailbox)
        ):
            raise ValueError(
                "OUTLOOK_DEFAULT_MAILBOX must be listed in OUTLOOK_MAILBOX_ALLOWLIST."
            )
        return self

    @model_validator(mode="after")
    def _validate_user_directory(self) -> Settings:
        if not self.enable_user_directory:
            return self
        if not self.enable_app_mode:
            raise ValueError(
                "User directory access requires OUTLOOK_ENABLE_APP_MODE=true."
            )
        if self.auth_mode not in {"app", "auto"}:
            raise ValueError(
                "User directory access requires GRAPH_AUTH_MODE=app or auto "
                "(delegated mode cannot list tenant users)."
            )
        if self.tenant_id.strip().casefold() in MULTI_TENANT_AUTHORITIES:
            raise ValueError(
                "User directory access requires a specific workforce GRAPH_TENANT_ID "
                "(not common, organizations, or consumers)."
            )
        if not self.app_cert_paths:
            raise ValueError(
                "User directory access requires at least one certificate path in "
                "GRAPH_CERT_PATHS."
            )
        return self

    @property
    def redirect_port(self) -> int:
        parsed = urlparse(self.redirect_uri)
        if parsed.port:
            return parsed.port
        return 443 if parsed.scheme == "https" else 80

    @property
    def resolved_app_client_id(self) -> str:
        return (self.app_client_id or self.client_id).strip()

    def allows_mailbox(self, mailbox: str) -> bool:
        if self.allow_all_mailboxes:
            return True
        key = mailbox.strip().casefold()
        return any(value.strip().casefold() == key for value in self.mailbox_allowlist)


def _read_int(name: str, default: int) -> int:
    raw = os.environ.get(name)
    if raw is None or not raw.strip():
        return default
    try:
        return int(raw)
    except ValueError as exc:
        raise ConfigurationError(f"{name} must be an integer") from exc


def _read_float(name: str, default: float) -> float:
    raw = os.environ.get(name)
    if raw is None or not raw.strip():
        return default
    try:
        return float(raw)
    except ValueError as exc:
        raise ConfigurationError(f"{name} must be a number") from exc


def _read_bool(name: str, default: bool = False) -> bool:
    raw = os.environ.get(name)
    if raw is None or not raw.strip():
        return default
    value = raw.strip().casefold()
    if value in {"1", "true", "yes", "on"}:
        return True
    if value in {"0", "false", "no", "off"}:
        return False
    raise ConfigurationError(f"{name} must be true or false")


def _read_csv(name: str) -> tuple[str, ...]:
    raw = os.environ.get(name, "")
    return tuple(part.strip() for part in raw.split(",") if part.strip())


def _read_scopes() -> tuple[str, ...]:
    raw = os.environ.get("GRAPH_SCOPES", "").strip()
    if not raw:
        return DEFAULT_SCOPES
    return tuple(part.strip() for part in raw.split(",") if part.strip())


def _read_passphrase() -> str | None:
    value = os.environ.get("GRAPH_CERT_PASSPHRASE", "").strip()
    if value:
        return value
    path = os.environ.get("GRAPH_CERT_PASSPHRASE_FILE", "").strip()
    if not path:
        return None
    try:
        return Path(path).expanduser().read_text(encoding="utf-8").strip() or None
    except OSError as exc:
        raise ConfigurationError(
            f"GRAPH_CERT_PASSPHRASE_FILE could not be read: {exc}"
        ) from exc


def _default_cache_path() -> Path:
    home = Path(os.environ.get("HERMES_HOME", str(Path.home() / ".hermes"))).expanduser()
    return home / "outlook" / "token_cache.bin"


def _default_state_db() -> Path:
    value = os.environ.get("OUTLOOK_STATE_DB", "").strip()
    if value:
        return Path(value).expanduser()
    return _default_state_path()


def is_configured() -> bool:
    try:
        load_settings()
    except ConfigurationError:
        return False
    return True


def load_settings() -> Settings:
    app_client_id = os.environ.get("GRAPH_APP_CLIENT_ID", "").strip() or None
    client_id = os.environ.get("GRAPH_CLIENT_ID", "").strip() or app_client_id or ""
    if not client_id:
        raise ConfigurationError(
            "GRAPH_CLIENT_ID is not set. Register a public client in Microsoft Entra "
            "and add GRAPH_CLIENT_ID to your Hermes environment."
        )
    cache_value = os.environ.get("OUTLOOK_TOKEN_CACHE", "").strip()
    mailbox_user = os.environ.get("OUTLOOK_MAILBOX_USER", "").strip() or None
    try:
        return Settings(
            client_id=client_id,
            tenant_id=os.environ.get("GRAPH_TENANT_ID", "organizations"),
            redirect_uri=os.environ.get("GRAPH_REDIRECT_URI", "http://localhost:8400"),
            graph_base_url=os.environ.get(
                "GRAPH_BASE_URL", "https://graph.microsoft.com/v1.0"
            ),
            token_cache_path=Path(cache_value).expanduser()
            if cache_value
            else _default_cache_path(),
            scopes=_read_scopes(),
            default_page_size=_read_int("OUTLOOK_DEFAULT_PAGE_SIZE", 20),
            max_page_size=_read_int("OUTLOOK_MAX_PAGE_SIZE", 100),
            request_timeout=_read_float("OUTLOOK_REQUEST_TIMEOUT", 30.0),
            max_retries=_read_int("OUTLOOK_MAX_RETRIES", 3),
            max_body_chars=_read_int("OUTLOOK_MAX_BODY_CHARS", 20000),
            max_preview_chars=_read_int("OUTLOOK_MAX_PREVIEW_CHARS", 500),
            mailbox_user=mailbox_user,
            auth_mode=os.environ.get("GRAPH_AUTH_MODE", "delegated"),
            enable_app_mode=_read_bool("OUTLOOK_ENABLE_APP_MODE", False),
            enable_user_directory=_read_bool("OUTLOOK_ENABLE_USER_DIRECTORY", False),
            app_client_id=app_client_id,
            app_cert_paths=tuple(
                Path(part).expanduser() for part in _read_csv("GRAPH_CERT_PATHS")
            ),
            app_cert_thumbprints=_read_csv("GRAPH_CERT_THUMBPRINTS"),
            app_cert_passphrase=_read_passphrase(),
            allow_all_mailboxes=_read_bool("OUTLOOK_ALLOW_ALL_MAILBOXES", False),
            mailbox_allowlist=_read_csv("OUTLOOK_MAILBOX_ALLOWLIST"),
            default_mailbox=os.environ.get("OUTLOOK_DEFAULT_MAILBOX", "").strip() or None,
            state_db_path=_default_state_db(),
        )
    except ValidationError as exc:
        messages = "; ".join(error["msg"] for error in exc.errors())
        raise ConfigurationError(messages) from exc
