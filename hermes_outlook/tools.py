from __future__ import annotations

import json
import logging
import threading
from typing import Any, Callable

from pydantic import BaseModel, ValidationError

from .config import ConfigurationError, load_settings
from .errors import InvalidArgumentError, OutlookError, PermissionDeniedError
from .mailbox import resolve_target, resolve_user_target
from .models import (
    ArchiveEmailInput,
    AttachmentsInput,
    ConversationInput,
    CopyEmailInput,
    CreateFolderInput,
    DraftInput,
    GetEmailInput,
    GetUserInput,
    ListEmailsInput,
    ListFoldersInput,
    ListUserDraftsInput,
    ListUserEmailsInput,
    ListUserFoldersInput,
    ListUsersInput,
    MoveEmailInput,
    NewEmailsInput,
    SearchEmailsInput,
    UpdateDraftInput,
    UpdateEmailInput,
)
from .services import DirectoryService, OutlookService

logger = logging.getLogger(__name__)

_services: dict[str, OutlookService | DirectoryService] = {}
_services_lock = threading.Lock()


def _settings_or_error():
    try:
        return load_settings()
    except ConfigurationError as exc:
        raise InvalidArgumentError(str(exc), code="CONFIGURATION_ERROR") from exc


def get_service(mailbox: str | None = None) -> OutlookService:
    with _services_lock:
        settings = _settings_or_error()
        target = resolve_target(settings, mailbox)
        key = f"{target.mode}:{target.prefix}"
        service = _services.get(key)
        if service is None:
            service = OutlookService(settings, target=target)
            _services[key] = service
        return service


def get_user_service(mailbox: str | None) -> OutlookService:
    with _services_lock:
        settings = _settings_or_error()
        target = resolve_user_target(settings, mailbox)
        key = f"{target.mode}:{target.prefix}"
        service = _services.get(key)
        if service is None:
            service = OutlookService(settings, target=target)
            _services[key] = service
        return service


def get_directory_service() -> DirectoryService:
    with _services_lock:
        settings = _settings_or_error()
        if not settings.enable_user_directory:
            raise PermissionDeniedError(
                "User directory access is disabled. Set "
                "OUTLOOK_ENABLE_USER_DIRECTORY=true and configure app-only "
                "certificate access to enable it."
            )
        key = "directory"
        service = _services.get(key)
        if service is None:
            service = DirectoryService(settings)
            _services[key] = service
        return service


def reset_service() -> None:
    global _services
    with _services_lock:
        for service in _services.values():
            service.close()
        _services = {}


def _success(data: dict[str, Any]) -> str:
    return json.dumps(
        {"success": True, "data": data, "error": None},
        ensure_ascii=False,
        default=str,
    )


def _failure(error: OutlookError) -> str:
    return json.dumps(
        {
            "success": False,
            "data": None,
            "error": {
                "code": error.code,
                "message": error.message,
                "retryable": error.retryable,
                "details": error.details,
            },
        },
        ensure_ascii=False,
        default=str,
    )


def _validation_failure(exc: ValidationError) -> str:
    details = [
        {
            "field": ".".join(str(part) for part in error.get("loc", ())),
            "message": error.get("msg", "invalid value"),
        }
        for error in exc.errors()
    ]
    error = InvalidArgumentError("Invalid arguments for the Outlook tool.", details=details)
    return _failure(error)


def _execute(
    model: type[BaseModel],
    args: dict[str, Any] | None,
    action: Callable[[Any], dict[str, Any]],
) -> str:
    try:
        request = model.model_validate(args or {})
        result = action(request)
        return _success(result)
    except ValidationError as exc:
        return _validation_failure(exc)
    except OutlookError as exc:
        return _failure(exc)
    except Exception:
        logger.exception("Unexpected Outlook plugin error")
        return _failure(
            OutlookError(
                "Unexpected Outlook plugin error. Check the Hermes logs for details.",
                code="INTERNAL_ERROR",
            )
        )


def list_emails(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        ListEmailsInput,
        args,
        lambda request: get_service(request.mailbox).list_emails(request),
    )


def search_emails(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        SearchEmailsInput,
        args,
        lambda request: get_service(request.mailbox).search_emails(request),
    )


def get_email(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        GetEmailInput,
        args,
        lambda request: get_service(request.mailbox).get_email(request.message_id),
    )


def get_conversation(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        ConversationInput,
        args,
        lambda request: get_service(request.mailbox).get_conversation(request),
    )


def list_folders(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        ListFoldersInput,
        args,
        lambda request: get_service(request.mailbox).list_folders(request),
    )


def list_attachments(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        AttachmentsInput,
        args,
        lambda request: get_service(request.mailbox).list_attachments(request),
    )


def list_users(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        ListUsersInput,
        args,
        lambda request: get_directory_service().list_users(request),
    )


def get_user(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        GetUserInput,
        args,
        lambda request: get_directory_service().get_user(request.user_id),
    )


def list_user_emails(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    def action(request: ListUserEmailsInput) -> dict[str, Any]:
        return get_user_service(request.mailbox).list_emails(
            ListEmailsInput(
                mailbox=request.mailbox,
                folder=request.folder,
                limit=request.limit,
                next_link=request.next_link,
                unread_only=request.unread_only,
                received_after=request.received_after,
                received_before=request.received_before,
            )
        )

    return _execute(ListUserEmailsInput, args, action)


def list_user_drafts(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    def action(request: ListUserDraftsInput) -> dict[str, Any]:
        return get_user_service(request.mailbox).list_emails(
            ListEmailsInput(
                mailbox=request.mailbox,
                folder="drafts",
                limit=request.limit,
                next_link=request.next_link,
            )
        )

    return _execute(ListUserDraftsInput, args, action)


def list_user_folders(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    def action(request: ListUserFoldersInput) -> dict[str, Any]:
        return get_user_service(request.mailbox).list_folders(
            ListFoldersInput(
                mailbox=request.mailbox,
                include_children=request.include_children,
            )
        )

    return _execute(ListUserFoldersInput, args, action)


def create_draft(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        DraftInput,
        args,
        lambda request: get_service(request.mailbox).create_draft(request),
    )


def update_draft(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        UpdateDraftInput,
        args,
        lambda request: get_service(request.mailbox).update_draft(request),
    )


def move_email(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        MoveEmailInput,
        args,
        lambda request: get_service(request.mailbox).move_email(request),
    )


def copy_email(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        CopyEmailInput,
        args,
        lambda request: get_service(request.mailbox).copy_email(request),
    )


def archive_email(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        ArchiveEmailInput,
        args,
        lambda request: get_service(request.mailbox).archive_email(request),
    )


def update_email(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        UpdateEmailInput,
        args,
        lambda request: get_service(request.mailbox).update_email(request),
    )


def create_folder(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(
        CreateFolderInput,
        args,
        lambda request: get_service(request.mailbox).create_folder(request),
    )


def _scan_new_emails(request: NewEmailsInput) -> dict[str, Any]:
    targets = request.mailboxes or ([request.mailbox] if request.mailbox else [None])
    emails: list[dict[str, Any]] = []
    states: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    failures: list[tuple[str, OutlookError]] = []
    seen: set[tuple[Any, Any]] = set()
    truncated = False
    remaining_total = request.max_total

    for mailbox in targets:
        if remaining_total <= 0:
            truncated = True
            break
        scan_request = request
        if remaining_total < request.limit_per_mailbox:
            scan_request = request.model_copy(
                update={"limit_per_mailbox": remaining_total}
            )
        try:
            result = get_service(mailbox).search_new_emails(scan_request)
        except OutlookError as exc:
            failures.append((mailbox or "default", exc))
            errors.append(
                {
                    "mailbox": mailbox or "default",
                    "code": exc.code,
                    "message": exc.message,
                    "retryable": exc.retryable,
                }
            )
            continue
        for email in result.get("emails", []):
            key = (email.get("mailbox"), email.get("message_id"))
            if key in seen:
                continue
            seen.add(key)
            emails.append(email)
        states.append(
            {
                "mailbox": result.get("mailbox"),
                "folders": result.get("folders", []),
                "advanced_watermark": result.get("advanced_watermark"),
            }
        )
        truncated = truncated or bool(result.get("truncated"))
        remaining_total = request.max_total - len(emails)

    if failures and len(failures) == len(targets):
        raise failures[0][1]

    return {
        "emails": emails,
        "count": len(emails),
        "mailboxes": states,
        "state_key": request.state_key,
        "truncated": truncated,
        "errors": errors,
    }


def search_new_emails(args: dict[str, Any] | None = None, **kwargs: Any) -> str:
    return _execute(NewEmailsInput, args, _scan_new_emails)


TOOL_HANDLERS: dict[str, Callable[..., str]] = {
    "outlook_list_emails": list_emails,
    "outlook_search_emails": search_emails,
    "outlook_get_email": get_email,
    "outlook_get_conversation": get_conversation,
    "outlook_list_folders": list_folders,
    "outlook_list_attachments": list_attachments,
    "outlook_create_draft": create_draft,
    "outlook_update_draft": update_draft,
    "outlook_move_email": move_email,
    "outlook_copy_email": copy_email,
    "outlook_archive_email": archive_email,
    "outlook_update_email": update_email,
    "outlook_create_folder": create_folder,
    "outlook_search_new_emails": search_new_emails,
    "outlook_list_users": list_users,
    "outlook_get_user": get_user,
    "outlook_list_user_emails": list_user_emails,
    "outlook_list_user_drafts": list_user_drafts,
    "outlook_list_user_folders": list_user_folders,
}
