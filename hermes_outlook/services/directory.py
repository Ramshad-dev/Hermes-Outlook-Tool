from __future__ import annotations

from typing import Any

from ..auth import AppGraphAuthenticator
from ..config import Settings
from ..errors import InvalidArgumentError, PermissionDeniedError
from ..graph import GraphClient, quote_segment, validate_next_link
from ..models import ListUsersInput
from .base import odata_quote

USER_SELECT = "id,displayName,mail,userPrincipalName"
_DIRECTORY_PREFIX = "/users"


def _user_summary(value: dict[str, Any]) -> dict[str, Any]:
    return {
        "user_id": value.get("id"),
        "display_name": value.get("displayName"),
        "mail": value.get("mail"),
        "user_principal_name": value.get("userPrincipalName"),
    }


class DirectoryService:
    def __init__(
        self,
        settings: Settings,
        *,
        auth: Any | None = None,
        graph: GraphClient | None = None,
    ) -> None:
        self.settings = settings
        if graph is not None:
            self.auth = auth
            self.graph = graph
        else:
            self.auth = auth or AppGraphAuthenticator(settings, None)
            self.graph = GraphClient(
                settings,
                self.auth,
                prefix=_DIRECTORY_PREFIX,
            )

    def close(self) -> None:
        self.graph.close()

    def _validate_link(self, next_link: str) -> str:
        return validate_next_link(
            next_link,
            self.settings,
            _DIRECTORY_PREFIX,
            allow_subpaths=False,
        )

    def _next_link_from(self, payload: dict[str, Any]) -> str | None:
        value = payload.get("@odata.nextLink")
        if not isinstance(value, str) or not value:
            return None
        try:
            return self._validate_link(value)
        except InvalidArgumentError:
            return None

    def _get(self, *args: Any, **kwargs: Any) -> dict[str, Any]:
        try:
            return self.graph.get(*args, **kwargs)
        except PermissionDeniedError as exc:
            raise PermissionDeniedError(
                "Microsoft Graph denied directory access. Grant the Entra application "
                "permission User.ReadBasic.All (or User.Read.All) with admin consent.",
                details={"graph_message": exc.message},
            ) from exc

    def list_users(self, request: ListUsersInput) -> dict[str, Any]:
        if request.next_link:
            payload = self._get(self._validate_link(request.next_link))
        else:
            params: dict[str, Any] = {
                "$top": min(request.limit, self.settings.max_page_size),
                "$select": USER_SELECT,
                "$orderby": "displayName",
            }
            if request.query:
                escaped = odata_quote(request.query)
                params["$filter"] = (
                    f"startswith(displayName,'{escaped}') or "
                    f"startswith(mail,'{escaped}') or "
                    f"startswith(userPrincipalName,'{escaped}')"
                )
            payload = self._get(_DIRECTORY_PREFIX, params=params)
        values = payload.get("value")
        if not isinstance(values, list):
            values = []
        users = [
            _user_summary(value)
            for value in values
            if isinstance(value, dict)
        ]
        return {
            "users": users,
            "count": len(users),
            "next_link": self._next_link_from(payload),
        }

    def get_user(self, user_id: str) -> dict[str, Any]:
        path = f"{_DIRECTORY_PREFIX}/{quote_segment(user_id)}"
        payload = self._get(path, params={"$select": USER_SELECT})
        return _user_summary(payload)
