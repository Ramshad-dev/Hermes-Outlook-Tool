from __future__ import annotations

from datetime import datetime, timedelta, timezone
from typing import Any

from ..config import Settings
from ..graph import GraphClient, quote_segment
from ..models import NewEmailsInput
from ..state import WatermarkStore
from .base import (
    MESSAGE_DETAIL_SELECT,
    MESSAGE_SUMMARY_SELECT,
    message_detail,
    message_summary,
    next_link_from,
)
from .folder import FolderService


def _parse_iso(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


def _format_iso(value: datetime) -> str:
    return value.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _filter_value(value: datetime) -> str:
    return value.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


class NewEmailService:
    def __init__(
        self,
        graph: GraphClient,
        settings: Settings,
        folders: FolderService,
        store: WatermarkStore,
    ) -> None:
        self.graph = graph
        self.settings = settings
        self.folders = folders
        self.store = store

    def scan(
        self,
        request: NewEmailsInput,
        *,
        mailbox: str | None = None,
    ) -> dict[str, Any]:
        state_owner = mailbox or "default"
        use_state = request.advance_watermark
        now = datetime.now(timezone.utc)
        default_since = request.since or (now - timedelta(minutes=request.lookback_minutes))
        remaining = request.limit_per_mailbox
        truncated = False
        emails: list[dict[str, Any]] = []
        folder_states: list[dict[str, Any]] = []

        for folder_name in request.folders:
            if remaining <= 0:
                truncated = True
                break
            folder = self.folders.resolve(folder_name)
            state_key = f"{request.state_key}:{state_owner}:{folder.folder_id}"
            since = default_since
            if use_state and request.since is None:
                stored = self.store.get_watermark(state_key)
                parsed = _parse_iso(stored)
                if parsed is not None:
                    since = parsed

            path = self.graph.path(
                f"/mailFolders/{quote_segment(folder.folder_id)}/messages"
            )
            params = {
                "$top": min(remaining, self.settings.max_page_size),
                "$select": MESSAGE_DETAIL_SELECT
                if request.include_body
                else MESSAGE_SUMMARY_SELECT,
                "$filter": (
                    f"receivedDateTime ge {_filter_value(since)} and isDraft eq false"
                ),
                "$orderby": "receivedDateTime asc",
            }
            values, page_truncated = self._fetch(path, params, limit=remaining)
            truncated = truncated or page_truncated

            ids = [
                str(value.get("id"))
                for value in values
                if isinstance(value.get("id"), str)
            ]
            seen = self.store.seen_ids(state_key, ids) if use_state else set()
            new_entries: list[tuple[str, str | None]] = []
            folder_emails: list[dict[str, Any]] = []
            for value in values:
                message_id = value.get("id")
                if not isinstance(message_id, str) or not message_id:
                    continue
                if use_state and message_id in seen:
                    continue
                if request.include_body:
                    email = message_detail(
                        value, self.settings, attachments_omitted=True
                    )
                else:
                    email = message_summary(value, self.settings)
                email["mailbox"] = mailbox
                email["folder"] = folder.display_name or folder.folder_id
                folder_emails.append(email)
                new_entries.append((message_id, value.get("receivedDateTime")))

            emails.extend(folder_emails)
            remaining -= len(folder_emails)

            watermark: str | None = None
            if use_state and new_entries:
                received_values = [
                    parsed
                    for _, received in new_entries
                    if (parsed := _parse_iso(received)) is not None
                ]
                if received_values:
                    watermark = _format_iso(max(received_values))
                    self.store.set_watermark(
                        state_key,
                        mailbox=mailbox or "",
                        folder=folder.folder_id,
                        last_received=watermark,
                    )
                self.store.mark_seen(state_key, new_entries)
                self.store.prune_seen(state_key)

            folder_states.append(
                {
                    "folder": folder.display_name or folder.folder_id,
                    "folder_id": folder.folder_id,
                    "state_key": state_key,
                    "since": _format_iso(since),
                    "watermark": watermark,
                    "count": len(folder_emails),
                }
            )

        return {
            "emails": emails,
            "count": len(emails),
            "mailbox": mailbox,
            "folders": folder_states,
            "truncated": truncated,
            "state_key": request.state_key,
            "advanced_watermark": use_state,
        }

    def _fetch(
        self,
        path: str,
        params: dict[str, Any],
        *,
        limit: int,
    ) -> tuple[list[dict[str, Any]], bool]:
        values: list[dict[str, Any]] = []
        current: str | None = path
        first = True
        truncated = False
        while current and len(values) < limit:
            payload = self.graph.get(current, params=params if first else None)
            first = False
            page = payload.get("value")
            if isinstance(page, list):
                for value in page:
                    if isinstance(value, dict) and len(values) < limit:
                        values.append(value)
                    elif isinstance(value, dict):
                        truncated = True
            current = next_link_from(payload, self.settings, self.graph.prefix)
        if current is not None and len(values) >= limit:
            truncated = True
        return values, truncated
