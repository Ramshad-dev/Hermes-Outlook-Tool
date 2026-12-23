from __future__ import annotations

from datetime import datetime, timezone
from email.utils import parseaddr
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

from .errors import InvalidArgumentError
from .mailbox import normalize_mailbox


def _normalize_address(value: str) -> str:
    value = value.strip()
    if not value:
        raise ValueError("email address must not be empty")
    name, address = parseaddr(value)
    if not address or "@" not in address or any(character.isspace() for character in address):
        raise ValueError(f"invalid email address: {value}")
    if name:
        return f"{name} <{address}>"
    return address


def _normalize_addresses(values: list[str]) -> list[str]:
    return list(dict.fromkeys(_normalize_address(value) for value in values))


def _normalize_datetime(value: datetime | None) -> datetime | None:
    if value is None:
        return None
    if value.tzinfo is None:
        return value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc)


class InputModel(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)

    mailbox: str | None = Field(default=None, max_length=320)

    @field_validator("mailbox")
    @classmethod
    def _validate_mailbox(cls, value: str | None) -> str | None:
        return normalize_mailbox(value)


class PaginatedInput(InputModel):
    limit: int = Field(default=20, ge=1, le=100)
    next_link: str | None = Field(default=None, max_length=4096)


class DateRangeInput(PaginatedInput):
    received_after: datetime | None = None
    received_before: datetime | None = None

    @field_validator("received_after", "received_before")
    @classmethod
    def _validate_datetime(cls, value: datetime | None) -> datetime | None:
        return _normalize_datetime(value)

    @model_validator(mode="after")
    def _validate_range(self) -> DateRangeInput:
        if (
            self.received_after
            and self.received_before
            and self.received_after > self.received_before
        ):
            raise ValueError("received_after must not be later than received_before")
        return self


class ListEmailsInput(DateRangeInput):
    folder: str = Field(default="inbox", min_length=1, max_length=255)
    unread_only: bool = False


class SearchEmailsInput(DateRangeInput):
    query: str | None = Field(default=None, max_length=500)
    sender: str | None = Field(default=None, max_length=320)
    subject: str | None = Field(default=None, max_length=500)
    folder: str | None = Field(default=None, min_length=1, max_length=255)

    @field_validator("query", "sender", "subject", "folder")
    @classmethod
    def _blank_to_none(cls, value: str | None) -> str | None:
        if value is None:
            return None
        value = value.strip()
        return value or None

    @model_validator(mode="after")
    def _validate_search(self) -> SearchEmailsInput:
        if not any((self.query, self.sender, self.subject)):
            raise ValueError("provide at least one of query, sender, or subject")
        return self


class NewEmailsInput(InputModel):
    mailboxes: list[str] = Field(default_factory=list, max_length=100)
    folders: list[str] = Field(default_factory=lambda: ["inbox"], min_length=1, max_length=20)
    since: datetime | None = None
    lookback_minutes: int = Field(default=60, ge=1, le=10080)
    limit_per_mailbox: int = Field(default=50, ge=1, le=200)
    max_total: int = Field(default=500, ge=1, le=1000)
    include_body: bool = False
    advance_watermark: bool = True
    state_key: str = Field(
        default="default",
        min_length=1,
        max_length=100,
        pattern=r"^[A-Za-z0-9._-]+$",
    )

    @field_validator("mailboxes")
    @classmethod
    def _validate_mailboxes(cls, values: list[str]) -> list[str]:
        result: list[str] = []
        seen: set[str] = set()
        for value in values:
            mailbox = normalize_mailbox(value)
            if mailbox is None:
                continue
            key = mailbox.casefold()
            if key in seen:
                continue
            seen.add(key)
            result.append(mailbox)
        return result

    @field_validator("folders")
    @classmethod
    def _validate_folders(cls, values: list[str]) -> list[str]:
        result: list[str] = []
        seen: set[str] = set()
        for value in values:
            folder = value.strip()
            if not folder:
                continue
            if len(folder) > 255:
                raise ValueError("folder names must be 255 characters or fewer")
            key = folder.casefold()
            if key in seen:
                continue
            seen.add(key)
            result.append(folder)
        if not result:
            raise ValueError("folders must contain at least one folder")
        return result

    @field_validator("since")
    @classmethod
    def _validate_since(cls, value: datetime | None) -> datetime | None:
        return _normalize_datetime(value)

    @model_validator(mode="after")
    def _validate_mailbox_choice(self) -> NewEmailsInput:
        if self.mailbox and self.mailboxes:
            raise ValueError("provide mailbox or mailboxes, not both")
        return self


class GetEmailInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)


class ConversationInput(PaginatedInput):
    conversation_id: str = Field(min_length=1, max_length=2048)
    include_body: bool = False


class ListFoldersInput(InputModel):
    include_children: bool = True


class AttachmentsInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)


class DraftInput(InputModel):
    subject: str | None = Field(default=None, max_length=1000)
    body_text: str | None = Field(default=None, max_length=200000)
    body_html: str | None = Field(default=None, max_length=200000)
    to: list[str] = Field(default_factory=list, max_length=100)
    cc: list[str] = Field(default_factory=list, max_length=100)
    bcc: list[str] = Field(default_factory=list, max_length=100)
    importance: Literal["low", "normal", "high"] = "normal"
    categories: list[str] = Field(default_factory=list, max_length=50)

    @field_validator("to", "cc", "bcc")
    @classmethod
    def _validate_addresses(cls, values: list[str]) -> list[str]:
        return _normalize_addresses(values)

    @field_validator("categories")
    @classmethod
    def _validate_categories(cls, values: list[str]) -> list[str]:
        cleaned = [value.strip() for value in values if value.strip()]
        if any(len(value) > 255 for value in cleaned):
            raise ValueError("category names must be 255 characters or fewer")
        return list(dict.fromkeys(cleaned))

    @model_validator(mode="after")
    def _validate_draft(self) -> DraftInput:
        if self.body_text is not None and self.body_html is not None:
            raise ValueError("provide body_text or body_html, not both")
        if not any((self.subject, self.body_text, self.body_html)):
            raise ValueError("a draft needs a subject or a body")
        return self


class UpdateDraftInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)
    subject: str | None = Field(default=None, max_length=1000)
    body_text: str | None = Field(default=None, max_length=200000)
    body_html: str | None = Field(default=None, max_length=200000)
    to: list[str] | None = Field(default=None, max_length=100)
    cc: list[str] | None = Field(default=None, max_length=100)
    bcc: list[str] | None = Field(default=None, max_length=100)
    importance: Literal["low", "normal", "high"] | None = None
    categories: list[str] | None = Field(default=None, max_length=50)

    @field_validator("to", "cc", "bcc")
    @classmethod
    def _validate_addresses(cls, values: list[str] | None) -> list[str] | None:
        return None if values is None else _normalize_addresses(values)

    @field_validator("categories")
    @classmethod
    def _validate_categories(cls, values: list[str] | None) -> list[str] | None:
        if values is None:
            return None
        cleaned = [value.strip() for value in values if value.strip()]
        if any(len(value) > 255 for value in cleaned):
            raise ValueError("category names must be 255 characters or fewer")
        return list(dict.fromkeys(cleaned))

    @model_validator(mode="after")
    def _validate_update(self) -> UpdateDraftInput:
        if self.body_text is not None and self.body_html is not None:
            raise ValueError("provide body_text or body_html, not both")
        if not self.model_fields_set - {"message_id", "mailbox"}:
            raise ValueError("provide at least one draft field to update")
        return self


class MoveEmailInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)
    destination_folder: str = Field(min_length=1, max_length=255)


class CopyEmailInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)
    destination_folder: str = Field(min_length=1, max_length=255)


class ArchiveEmailInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)


class UpdateEmailInput(InputModel):
    message_id: str = Field(min_length=1, max_length=2048)
    is_read: bool | None = None
    flag_status: Literal["notFlagged", "flagged", "complete"] | None = None
    categories: list[str] | None = Field(default=None, max_length=50)

    @field_validator("categories")
    @classmethod
    def _validate_categories(cls, values: list[str] | None) -> list[str] | None:
        if values is None:
            return None
        cleaned = [value.strip() for value in values if value.strip()]
        if any(len(value) > 255 for value in cleaned):
            raise ValueError("category names must be 255 characters or fewer")
        return list(dict.fromkeys(cleaned))

    @model_validator(mode="after")
    def _validate_update(self) -> UpdateEmailInput:
        if not self.model_fields_set - {"message_id", "mailbox"}:
            raise ValueError("provide is_read, flag_status, or categories")
        return self


class CreateFolderInput(InputModel):
    display_name: str = Field(min_length=1, max_length=255)
    parent_folder: str | None = Field(default=None, min_length=1, max_length=255)

    @field_validator("display_name")
    @classmethod
    def _validate_name(cls, value: str) -> str:
        value = value.strip()
        if any(ord(character) < 32 for character in value):
            raise ValueError("folder name must not contain control characters")
        if value in {".", ".."}:
            raise ValueError("invalid folder name")
        return value


class DirectoryInput(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)

    limit: int = Field(default=20, ge=1, le=100)
    next_link: str | None = Field(default=None, max_length=4096)


class ListUsersInput(DirectoryInput):
    query: str | None = Field(default=None, max_length=320)

    @field_validator("query")
    @classmethod
    def _blank_to_none(cls, value: str | None) -> str | None:
        if value is None:
            return None
        value = value.strip()
        return value or None


class GetUserInput(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)

    user_id: str = Field(min_length=1, max_length=320)

    @field_validator("user_id")
    @classmethod
    def _validate_user_id(cls, value: str) -> str:
        try:
            user_id = normalize_mailbox(value)
        except InvalidArgumentError as exc:
            raise ValueError(exc.message) from exc
        if user_id is None:
            raise ValueError("user_id must not be empty")
        return user_id


class UserMailboxInput(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)

    mailbox: str = Field(min_length=1, max_length=320)

    @field_validator("mailbox")
    @classmethod
    def _validate_user_mailbox(cls, value: str) -> str:
        try:
            mailbox = normalize_mailbox(value)
        except InvalidArgumentError as exc:
            raise ValueError(exc.message) from exc
        if mailbox is None:
            raise ValueError("mailbox must not be empty")
        return mailbox


class ListUserEmailsInput(UserMailboxInput):
    folder: str = Field(default="inbox", min_length=1, max_length=255)
    limit: int = Field(default=20, ge=1, le=100)
    next_link: str | None = Field(default=None, max_length=4096)
    unread_only: bool = False
    received_after: datetime | None = None
    received_before: datetime | None = None

    @field_validator("received_after", "received_before")
    @classmethod
    def _validate_datetime(cls, value: datetime | None) -> datetime | None:
        return _normalize_datetime(value)

    @model_validator(mode="after")
    def _validate_range(self) -> ListUserEmailsInput:
        if (
            self.received_after
            and self.received_before
            and self.received_after > self.received_before
        ):
            raise ValueError("received_after must not be later than received_before")
        return self


class ListUserDraftsInput(UserMailboxInput):
    limit: int = Field(default=20, ge=1, le=100)
    next_link: str | None = Field(default=None, max_length=4096)


class ListUserFoldersInput(UserMailboxInput):
    include_children: bool = True
