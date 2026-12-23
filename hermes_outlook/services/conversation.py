from __future__ import annotations

from typing import Any

from ..config import Settings
from ..errors import InvalidArgumentError
from ..graph import GraphClient
from ..models import ConversationInput
from .base import (
    MESSAGE_DETAIL_SELECT,
    MESSAGE_SUMMARY_SELECT,
    message_detail,
    message_summary,
    next_link_from,
    odata_quote,
)


class ConversationService:
    def __init__(self, graph: GraphClient, settings: Settings) -> None:
        self.graph = graph
        self.settings = settings

    def _fetch_conversation(
        self, request: ConversationInput, limit: int, select: str
    ) -> dict[str, Any]:
        values: list[dict[str, Any]] = []
        current: str | None = self.graph.path("/messages")
        first = True
        pages = 0
        while current and len(values) < limit and pages < 5:
            payload = self.graph.get(
                current,
                params=(
                    {
                        "$top": self.settings.max_page_size,
                        "$select": select,
                    }
                    if first
                    else None
                ),
            )
            first = False
            pages += 1
            for value in payload.get("value", []):
                if (
                    isinstance(value, dict)
                    and value.get("conversationId") == request.conversation_id
                    and len(values) < limit
                ):
                    values.append(value)
            current = next_link_from(payload, self.settings, self.graph.prefix)
        return {"value": values}

    def get_conversation(self, request: ConversationInput) -> dict[str, Any]:
        if request.next_link:
            payload = self.graph.get(request.next_link)
        else:
            limit = min(request.limit, self.settings.max_page_size)
            select = (
                MESSAGE_DETAIL_SELECT
                if request.include_body
                else MESSAGE_SUMMARY_SELECT
            )
            payload = self._fetch_conversation(request, limit, select)
        values = payload.get("value")
        if not isinstance(values, list):
            values = []
        if request.include_body:
            emails = [
                message_detail(value, self.settings, attachments_omitted=True)
                for value in values
                if isinstance(value, dict)
            ]
        else:
            emails = [
                message_summary(value, self.settings)
                for value in values
                if isinstance(value, dict)
            ]
        emails.sort(key=lambda email: email.get("received_at") or "")
        return {
            "conversation_id": request.conversation_id,
            "emails": emails,
            "count": len(emails),
            "next_link": next_link_from(payload, self.settings, self.graph.prefix),
        }
