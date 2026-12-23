from __future__ import annotations

import argparse
import json
from typing import Any

from .auth import build_authenticator, inspect_certificates
from .config import ConfigurationError, Settings, load_settings
from .errors import OutlookError
from .graph import GraphClient
from .mailbox import resolve_target
from .models import ListUsersInput
from .tools import get_directory_service


def _print(value: Any) -> None:
    print(json.dumps(value, indent=2, ensure_ascii=False, default=str))


def _settings() -> Settings:
    return load_settings()


def _safe_settings(settings: Settings) -> dict[str, Any]:
    return {
        "auth_mode": settings.auth_mode,
        "tenant_id": settings.tenant_id,
        "redirect_uri": settings.redirect_uri,
        "graph_base_url": settings.graph_base_url,
        "scopes": list(settings.scopes),
        "token_cache": str(settings.token_cache_path),
        "mailbox_user": settings.mailbox_user,
        "default_page_size": settings.default_page_size,
        "max_page_size": settings.max_page_size,
        "app_access_enabled": settings.enable_app_mode,
        "user_directory_enabled": settings.enable_user_directory,
        "app_client_id": settings.resolved_app_client_id,
        "certificate_paths": [str(path) for path in settings.app_cert_paths],
        "certificate_thumbprints": list(settings.app_cert_thumbprints),
        "allow_all_mailboxes": settings.allow_all_mailboxes,
        "mailbox_allowlist": list(settings.mailbox_allowlist),
        "default_mailbox": settings.default_mailbox,
        "state_db": str(settings.state_db_path),
    }


def _handle(args: argparse.Namespace) -> int:
    subcommand = getattr(args, "outlook_command", None)
    if not subcommand:
        print(
            "Usage: hermes outlook "
            "<login|status|logout|test|config|cert status|users|user> "
            "[--mailbox ADDRESS]"
        )
        return 0
    try:
        settings = _settings()
        if subcommand == "config":
            _print(_safe_settings(settings))
            return 0
        if subcommand == "cert":
            if getattr(args, "cert_command", None) != "status":
                print("Usage: hermes outlook cert status")
                return 2
            _print(inspect_certificates(settings))
            return 0
        if subcommand == "users":
            _print(
                get_directory_service().list_users(
                    ListUsersInput(
                        query=getattr(args, "query", None),
                        limit=getattr(args, "limit", 20),
                        next_link=getattr(args, "next_link", None),
                    )
                )
            )
            return 0
        if subcommand == "user":
            _print(get_directory_service().get_user(args.user_id))
            return 0

        mailbox = getattr(args, "mailbox", None)
        target = resolve_target(settings, mailbox)
        authenticator = build_authenticator(settings, target.mailbox)
        if subcommand == "login":
            _print(authenticator.login())
            return 0
        if subcommand == "status":
            _print(authenticator.status())
            return 0
        if subcommand == "logout":
            _print(authenticator.logout())
            return 0
        if subcommand == "test":
            with GraphClient(
                settings,
                authenticator,
                prefix=target.prefix,
            ) as graph:
                folder = graph.get(
                    graph.path("/mailFolders/inbox"),
                    params={
                        "$select": (
                            "id,displayName,totalItemCount,unreadItemCount"
                        )
                    },
                )
            _print(
                {
                    "ok": True,
                    "auth_mode": target.mode,
                    "mailbox": target.mailbox,
                    "account": authenticator.status().get("account"),
                    "inbox": {
                        "folder_id": folder.get("id"),
                        "display_name": folder.get("displayName"),
                        "total_item_count": folder.get("totalItemCount"),
                        "unread_item_count": folder.get("unreadItemCount"),
                    },
                }
            )
            return 0
        print(f"Unknown subcommand: {subcommand}")
        return 2
    except ConfigurationError as exc:
        print(f"Configuration error: {exc}")
        return 1
    except OutlookError as exc:
        print(f"{exc.code}: {exc.message}")
        return 1


def _setup(subparser: argparse.ArgumentParser) -> None:
    subs = subparser.add_subparsers(dest="outlook_command")
    for name, help_text in (
        ("login", "Open a browser or verify app-only Microsoft Graph sign-in"),
        ("status", "Show the current Outlook authentication status"),
        ("logout", "Remove the cached delegated Outlook session"),
        ("test", "Verify Microsoft Graph mailbox access"),
    ):
        command = subs.add_parser(name, help=help_text)
        command.add_argument(
            "--mailbox",
            default=None,
            help="Mailbox UPN or object id (required for shared mailboxes in app mode).",
        )
    subs.add_parser("config", help="Show non-secret Outlook configuration")
    users = subs.add_parser("users", help="List users in the configured tenant")
    users.add_argument("--query", default=None, help="Optional name, mail, or UPN prefix.")
    users.add_argument("--limit", type=int, default=20, help="Page size (1-100).")
    users.add_argument("--next-link", default=None, help="Opaque next-page link.")
    user = subs.add_parser("user", help="Read one tenant user's basic profile")
    user.add_argument("user_id", help="User object id or userPrincipalName.")
    cert = subs.add_parser("cert", help="Inspect app-only certificate configuration")
    cert_subs = cert.add_subparsers(dest="cert_command")
    cert_subs.add_parser("status", help="Show certificate paths, thumbprints, and expiry")
    subparser.set_defaults(func=_handle)


def register_cli(ctx: Any) -> None:
    ctx.register_cli_command(
        name="outlook",
        help="Manage the Outlook mail integration",
        setup_fn=_setup,
        handler_fn=_handle,
        description="Outlook mail sign-in, status, and connectivity checks.",
    )
