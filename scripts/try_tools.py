#!/usr/bin/env python
"""Interactive menu for exercising each Hermes Outlook tool individually.

Run from the repository root:

    python scripts\\try_tools.py

Non-interactive forms:

    python scripts\\try_tools.py --list
    python scripts\\try_tools.py --check-config
    python scripts\\try_tools.py --env-file C:\\path\\to\\.env --check-config
    python scripts\\try_tools.py outlook_list_emails --args '{"limit": 5}'
    python scripts\\try_tools.py outlook_get_email

Credentials are loaded from the process environment, then (when supplied)
--env-file, then the repo .env, then the Hermes env file reported by
`hermes config env-path`. The tool handlers use the same validation and JSON
envelopes as Hermes, so output here matches what the agent receives.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from collections.abc import MutableMapping
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

try:
    from hermes_outlook.config import ConfigurationError, load_settings
    from hermes_outlook.schemas import TOOL_SCHEMAS
    from hermes_outlook.tools import TOOL_HANDLERS, reset_service
except ImportError as exc:  # pragma: no cover - setup guidance
    sys.exit(
        f"Could not import the plugin ({exc}). Run this script from the "
        f"repository root or install the package with 'pip install -e .'."
    )


_ENV_KEY = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")


def _parse_env_value(raw: str) -> str:
    value = raw.strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in {"'", '"'}:
        quote = value[0]
        value = value[1:-1]
        if quote == '"':
            value = (
                value.replace("\\n", "\n")
                .replace("\\r", "\r")
                .replace("\\t", "\t")
                .replace('\\"', '"')
                .replace("\\\\", "\\")
            )
    return value


def _load_env_file(
    path: Path, environ: MutableMapping[str, str] | None = None
) -> int:
    target = os.environ if environ is None else environ
    try:
        content = path.read_text(encoding="utf-8-sig")
    except OSError:
        return 0

    loaded = 0
    for line in content.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#"):
            continue
        if stripped.startswith("export "):
            stripped = stripped[len("export ") :].lstrip()
        key, separator, value = stripped.partition("=")
        if not separator:
            continue
        key = key.strip()
        if not _ENV_KEY.match(key) or key in target:
            continue
        parsed = _parse_env_value(value)
        if not parsed:
            continue
        target[key] = parsed
        loaded += 1
    return loaded


def _dedupe_paths(paths: list[Path]) -> list[Path]:
    result: list[Path] = []
    seen: set[str] = set()
    for path in paths:
        try:
            key = str(path.resolve())
        except OSError:
            key = str(path)
        if key in seen:
            continue
        seen.add(key)
        result.append(path)
    return result


def _hermes_env_path() -> Path | None:
    executable = shutil.which("hermes")
    if not executable:
        return None
    command = [executable, "config", "env-path"]
    if Path(executable).suffix.lower() in {".cmd", ".bat"}:
        command = ["cmd", "/c", *command]
    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=5,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if result.returncode != 0:
        return None
    for line in result.stdout.splitlines():
        candidate = line.strip()
        if candidate:
            return Path(candidate).expanduser()
    return None


def _fallback_hermes_envs() -> list[Path]:
    candidates: list[Path] = []
    home = os.environ.get("HERMES_HOME", "").strip()
    if home:
        candidates.append(Path(home).expanduser() / ".env")
    local = os.environ.get("LOCALAPPDATA", "").strip()
    if local:
        candidates.append(Path(local) / "hermes" / ".env")
    candidates.append(Path.home() / ".hermes" / ".env")
    return candidates


def _load_environment(explicit: str | None) -> list[Path]:
    discovered = _hermes_env_path()
    if explicit:
        candidates = [Path(explicit).expanduser()]
    else:
        candidates = [REPO_ROOT / ".env"]
        if discovered:
            candidates.append(discovered)
        else:
            candidates.extend(_fallback_hermes_envs())

    loaded: list[Path] = []
    for path in _dedupe_paths(candidates):
        if path.is_file():
            _load_env_file(path)
            loaded.append(path)

    if not os.environ.get("HERMES_HOME", "").strip():
        home: Path | None = None
        if discovered is not None:
            home = discovered.parent
        else:
            local = os.environ.get("LOCALAPPDATA", "").strip()
            if local and (Path(local) / "hermes").is_dir():
                home = Path(local) / "hermes"
        if home is None:
            home = Path.home() / ".hermes"
        os.environ["HERMES_HOME"] = str(home)

    return loaded


def _print_environment_status(loaded: list[Path]) -> None:
    if loaded:
        print("Env: loaded " + ", ".join(str(path) for path in loaded))
    else:
        print("Env: no .env file loaded; using process environment only")
    if (
        os.environ.get("GRAPH_CLIENT_ID", "").strip()
        or os.environ.get("GRAPH_APP_CLIENT_ID", "").strip()
    ):
        print("Env: GRAPH_CLIENT_ID detected")
    else:
        print(
            "Env: GRAPH_CLIENT_ID not set. Add it to the repo .env, run "
            "'hermes config env-path', or pass --env-file."
        )


def _check_config() -> int:
    try:
        settings = load_settings()
    except ConfigurationError as exc:
        print(f"[failed] {exc}")
        return 1
    summary = {
        "ok": True,
        "auth_mode": settings.auth_mode,
        "tenant_id": settings.tenant_id,
        "redirect_uri": settings.redirect_uri,
        "client_id_set": bool(settings.client_id),
        "app_mode_enabled": settings.enable_app_mode,
        "user_directory_enabled": settings.enable_user_directory,
        "allow_all_mailboxes": settings.allow_all_mailboxes,
        "mailbox_allowlist": list(settings.mailbox_allowlist),
        "default_mailbox": settings.default_mailbox,
        "token_cache": str(settings.token_cache_path),
        "state_db": str(settings.state_db_path),
    }
    print(json.dumps(summary, indent=2, ensure_ascii=False, default=str))
    return 0


_GROUPS: list[tuple[str, list[str]]] = [
    (
        "Read mail",
        [
            "outlook_list_emails",
            "outlook_search_emails",
            "outlook_get_email",
            "outlook_get_conversation",
            "outlook_list_folders",
            "outlook_list_attachments",
        ],
    ),
    ("Drafts", ["outlook_create_draft", "outlook_update_draft"]),
    (
        "Organize mail",
        [
            "outlook_move_email",
            "outlook_copy_email",
            "outlook_archive_email",
            "outlook_update_email",
            "outlook_create_folder",
        ],
    ),
    ("Automation", ["outlook_search_new_emails"]),
    (
        "User directory (app mode)",
        [
            "outlook_list_users",
            "outlook_get_user",
            "outlook_list_user_emails",
            "outlook_list_user_drafts",
            "outlook_list_user_folders",
        ],
    ),
]


def _groups() -> list[tuple[str, list[str]]]:
    seen: set[str] = set()
    result: list[tuple[str, list[str]]] = []
    for title, names in _GROUPS:
        present = [
            name for name in names if name in TOOL_SCHEMAS and name not in seen
        ]
        if present:
            result.append((title, present))
            seen.update(present)
    remaining = [name for name in TOOL_SCHEMAS if name not in seen]
    if remaining:
        result.append(("Other", remaining))
    return result


def _print_menu() -> dict[int, str]:
    index: dict[int, str] = {}
    number = 0
    print()
    print("=" * 72)
    print("Hermes Outlook tool tester")
    print("=" * 72)
    for title, names in _groups():
        print(f"\n{title}")
        for name in names:
            number += 1
            index[number] = name
            description = TOOL_SCHEMAS[name].get("description", "")
            print(f"  {number:>2}) {name}")
            if description:
                print(f"      {description}")
    print()
    print("  r) reset cached services    l) redraw menu    q) quit")
    return index


def _type_label(prop: dict[str, Any]) -> str:
    kind = prop.get("type", "string")
    if kind == "array":
        item = prop.get("items", {}).get("type", "string")
        return f"list of {item}"
    return kind


def _truthy(raw: str) -> bool:
    return raw.strip().lower() in {"y", "yes", "true", "1", "on"}


def _parse_bool(raw: str) -> bool | None:
    value = raw.strip().lower()
    if value in {"y", "yes", "true", "1", "on"}:
        return True
    if value in {"n", "no", "false", "0", "off"}:
        return False
    return None


def _parse_array(raw: str) -> list[str]:
    text = raw.strip()
    if not text:
        return []
    if text.startswith("["):
        parsed = json.loads(text)
        if not isinstance(parsed, list):
            raise ValueError("expected a JSON array")
        return [str(item) for item in parsed]
    return [item.strip() for item in text.split(",") if item.strip()]


def _ask_enum(
    name: str, prop: dict[str, Any], required: bool
) -> str | None:
    options = [str(option) for option in prop.get("enum", [])]
    default = prop.get("default")
    print(f"    options: {', '.join(options)}")
    while True:
        raw = input(f"    {name}: ").strip()
        if not raw:
            if default is not None:
                return default
            if required:
                print(f"    Enter one of: {', '.join(options)}")
                continue
            return None
        if raw in options:
            return raw
        if raw.isdigit() and 1 <= int(raw) <= len(options):
            return options[int(raw) - 1]
        print(f"    Enter one of: {', '.join(options)}")


def _ask_value(name: str, prop: dict[str, Any], required: bool) -> Any:
    kind = prop.get("type", "string")
    default = prop.get("default")
    description = prop.get("description")
    hints = [f"type: {_type_label(prop)}"]
    if required:
        hints.append("required")
    if default is not None:
        hints.append(f"default: {json.dumps(default)}")
    print(f"    {name} ({', '.join(hints)})")
    if description:
        print(f"      {description}")

    if kind == "string" and prop.get("enum"):
        return _ask_enum(name, prop, required)

    if kind == "boolean":
        hint = " [Y/n]" if default is not False else " [y/N]"
        while True:
            raw = input(f"    {name}{hint}: ").strip()
            if not raw:
                if default is not None:
                    return default
                if required:
                    print("    A value is required.")
                    continue
                return None
            parsed = _parse_bool(raw)
            if parsed is not None:
                return parsed
            print("    Enter y or n.")

    if kind == "array":
        extra = " (comma-separated or JSON array)"
        while True:
            raw = input(f"    {name}{extra}: ").strip()
            if not raw:
                if default is not None:
                    return default
                if required:
                    print("    A value is required.")
                    continue
                return None
            try:
                values = _parse_array(raw)
            except json.JSONDecodeError as exc:
                print(f"    Invalid JSON array: {exc}")
                continue
            if not values and required:
                print("    At least one value is required.")
                continue
            return values

    if kind == "integer":
        minimum = prop.get("minimum")
        maximum = prop.get("maximum")
        while True:
            raw = input(f"    {name}: ").strip()
            if not raw:
                if default is not None:
                    return default
                if required:
                    print("    A value is required.")
                    continue
                return None
            try:
                value = int(raw)
            except ValueError:
                print("    Enter a whole number.")
                continue
            if minimum is not None and value < minimum:
                print(f"    Must be at least {minimum}.")
                continue
            if maximum is not None and value > maximum:
                print(f"    Must be at most {maximum}.")
                continue
            return value

    max_length = prop.get("maxLength")
    while True:
        raw = input(f"    {name}: ").strip()
        if not raw:
            if default is not None:
                return default
            if required:
                print("    A value is required.")
                continue
            return None
        if max_length is not None and len(raw) > max_length:
            print(f"    Must be {max_length} characters or fewer.")
            continue
        return raw


def _collect_args(name: str) -> dict[str, Any] | None:
    schema = TOOL_SCHEMAS[name]
    parameters = schema.get("parameters", {})
    properties = parameters.get("properties", {})
    required = set(parameters.get("required", []))

    args: dict[str, Any] = {}
    print()
    print(f"Arguments for {name} (press Enter to accept defaults or skip optional fields)")
    for field, prop in properties.items():
        value = _ask_value(field, prop, field in required)
        if value is not None:
            args[field] = value
    return args


def _execute(name: str, args: dict[str, Any]) -> dict[str, Any] | None:
    handler = TOOL_HANDLERS.get(name)
    if handler is None:
        print(f"No handler registered for {name}.", file=sys.stderr)
        return None

    print()
    print(f"Calling {name} with:")
    print(json.dumps(args, indent=2, ensure_ascii=False, default=str))
    print()
    try:
        raw = handler(args)
    except KeyboardInterrupt:
        raise
    except Exception as exc:  # the handlers normally return envelopes
        print(f"Unhandled exception: {exc}", file=sys.stderr)
        raise

    try:
        payload = json.loads(raw)
    except json.JSONDecodeError:
        print("Raw result:")
        print(raw)
        return None

    print("Result:")
    print(json.dumps(payload, indent=2, ensure_ascii=False, default=str))
    if payload.get("success"):
        print("\n[ok] tool reported success")
    else:
        error = payload.get("error") or {}
        print(f"\n[failed] {error.get('code', 'UNKNOWN')}: {error.get('message', '')}")
    return payload


def _run_one(name: str, supplied: dict[str, Any] | None = None) -> int:
    if name not in TOOL_SCHEMAS:
        print(f"Unknown tool: {name}", file=sys.stderr)
        print("Use --list to see available tools.", file=sys.stderr)
        return 2
    args = supplied if supplied is not None else _collect_args(name)
    if args is None:
        return 2
    _execute(name, args)
    return 0


def _interactive() -> int:
    while True:
        index = _print_menu()
        try:
            choice = input("\nSelect a tool number, r, l, or q: ").strip().lower()
        except EOFError:
            print()
            return 0

        if choice in {"q", "quit", "exit"}:
            reset_service()
            print("Closed cached services. Bye.")
            return 0
        if choice in {"r", "reset"}:
            reset_service()
            print("Cached services reset.")
            continue
        if choice in {"l", "list", ""}:
            continue
        if choice.isdigit():
            selected = index.get(int(choice))
            if selected is not None:
                _run_one(selected)
                continue
        print("Unknown choice. Enter a listed number, r, l, or q.")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Exercise each Hermes Outlook tool individually and print its output."
    )
    parser.add_argument(
        "tool",
        nargs="?",
        help="Tool name to run directly. Omit for the interactive menu.",
    )
    parser.add_argument(
        "--args",
        dest="arguments",
        default=None,
        help="JSON object of arguments for the named tool (non-interactive).",
    )
    parser.add_argument(
        "--list",
        action="store_true",
        help="List tool names and exit.",
    )
    parser.add_argument(
        "--env-file",
        default=None,
        help=(
            "Load credentials from this file instead of auto-discovery "
            "(repo .env, then the Hermes env file)."
        ),
    )
    parser.add_argument(
        "--check-config",
        action="store_true",
        help="Load env files and validate settings without calling Microsoft Graph.",
    )
    parsed = parser.parse_args(argv)

    if parsed.list:
        for name in TOOL_SCHEMAS:
            print(name)
        return 0

    if parsed.env_file and not Path(parsed.env_file).expanduser().is_file():
        parser.error(f"--env-file not found: {parsed.env_file}")

    loaded = _load_environment(parsed.env_file)
    if parsed.check_config:
        _print_environment_status(loaded)
        return _check_config()
    _print_environment_status(loaded)

    if parsed.tool:
        supplied: dict[str, Any] | None = None
        if parsed.arguments is not None:
            try:
                supplied = json.loads(parsed.arguments)
            except json.JSONDecodeError as exc:
                parser.error(f"--args is not valid JSON: {exc}")
            if not isinstance(supplied, dict):
                parser.error("--args must be a JSON object")
        try:
            return _run_one(parsed.tool, supplied)
        except KeyboardInterrupt:
            print()
            return 130

    try:
        return _interactive()
    except KeyboardInterrupt:
        print()
        reset_service()
        return 130


if __name__ == "__main__":
    sys.exit(main())
