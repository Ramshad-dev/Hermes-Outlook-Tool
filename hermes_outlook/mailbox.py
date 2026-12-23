from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

from .config import Settings
from .errors import InvalidArgumentError, PermissionDeniedError
from .graph import quote_segment

TargetMode = Literal["delegated", "app"]

_MAX_MAILBOX_LENGTH = 320


def normalize_mailbox(value: str | None) -> str | None:
    if value is None:
        return None
    mailbox = value.strip()
    if not mailbox:
        return None
    if len(mailbox) > _MAX_MAILBOX_LENGTH:
        raise InvalidArgumentError("mailbox must be 320 characters or fewer")
    if any(ord(character) < 32 or ord(character) == 127 for character in mailbox):
        raise InvalidArgumentError("mailbox must not contain control characters")
    if any(character in mailbox for character in "/\\?#"):
        raise InvalidArgumentError("mailbox must not contain path separators or URL delimiters")
    if any(character.isspace() for character in mailbox):
        raise InvalidArgumentError("mailbox must not contain whitespace")
    return mailbox


def _same_mailbox(left: str | None, right: str | None) -> bool:
    if not left or not right:
        return False
    return left.strip().casefold() == right.strip().casefold()


@dataclass(frozen=True)
class MailboxTarget:
    mailbox: str | None
    prefix: str
    mode: TargetMode


def _select_mode(settings: Settings, mailbox: str | None) -> TargetMode:
    if settings.auth_mode == "delegated":
        return "delegated"
    if settings.auth_mode == "app":
        return "app"

    if mailbox is not None:
        if settings.mailbox_user and _same_mailbox(mailbox, settings.mailbox_user):
            return "delegated"
        if settings.enable_app_mode and settings.app_cert_paths:
            return "app"
        return "delegated"

    if settings.mailbox_user:
        return "delegated"
    if (
        settings.enable_app_mode
        and settings.app_cert_paths
        and settings.default_mailbox
    ):
        return "app"
    return "delegated"


def _resolve_delegated(settings: Settings, mailbox: str | None) -> MailboxTarget:
    signed_in = normalize_mailbox(settings.mailbox_user)
    if mailbox is not None and not _same_mailbox(mailbox, signed_in):
        raise InvalidArgumentError(
            "Delegated mode can only access the signed-in mailbox. "
            "Set GRAPH_AUTH_MODE=app and add the mailbox to OUTLOOK_MAILBOX_ALLOWLIST "
            "to access a shared mailbox."
        )
    return MailboxTarget(
        mailbox=mailbox if mailbox is not None else signed_in,
        prefix="/me",
        mode="delegated",
    )


def _resolve_app(settings: Settings, mailbox: str | None) -> MailboxTarget:
    if not settings.enable_app_mode:
        raise PermissionDeniedError(
            "Application access is disabled. Set OUTLOOK_ENABLE_APP_MODE=true and "
            "configure GRAPH_AUTH_MODE=app to use an allowlisted shared mailbox."
        )
    target = mailbox or normalize_mailbox(settings.default_mailbox)
    if target is None and len(settings.mailbox_allowlist) == 1:
        target = settings.mailbox_allowlist[0]
    if target is None:
        raise InvalidArgumentError(
            "App mode requires a mailbox. Pass mailbox or set OUTLOOK_DEFAULT_MAILBOX."
        )
    target = normalize_mailbox(target)
    if target is None:
        raise InvalidArgumentError("App mode requires a non-empty mailbox.")
    if not settings.allows_mailbox(target):
        raise PermissionDeniedError(
            f"Mailbox {target!r} is not in OUTLOOK_MAILBOX_ALLOWLIST."
        )
    return MailboxTarget(
        mailbox=target,
        prefix=f"/users/{quote_segment(target)}",
        mode="app",
    )


def resolve_target(settings: Settings, mailbox: str | None = None) -> MailboxTarget:
    normalized = normalize_mailbox(mailbox)
    mode = _select_mode(settings, normalized)
    if mode == "app":
        return _resolve_app(settings, normalized)
    return _resolve_delegated(settings, normalized)


def resolve_user_target(settings: Settings, mailbox: str | None) -> MailboxTarget:
    target = normalize_mailbox(mailbox)
    if target is None:
        raise InvalidArgumentError("User mailbox is required.")
    return _resolve_app(settings, target)
