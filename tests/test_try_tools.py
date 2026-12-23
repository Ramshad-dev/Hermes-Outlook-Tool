from __future__ import annotations

import importlib.util
import os
from pathlib import Path
from types import ModuleType

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "try_tools.py"


def _load_module() -> ModuleType:
    spec = importlib.util.spec_from_file_location("try_tools", SCRIPT)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_load_env_file_parses_comments_quotes_and_exports(tmp_path: Path) -> None:
    module = _load_module()
    env_file = tmp_path / ".env"
    env_file.write_text(
        "\n".join(
            [
                "",
                "# comment",
                "export GRAPH_CLIENT_ID=abc-123",
                "GRAPH_TENANT_ID='contoso.onmicrosoft.com'",
                'GRAPH_REDIRECT_URI="http://localhost:8400"',
                "EMPTY=",
                "INVALID KEY=value",
                "NO_EQUALS",
            ]
        ),
        encoding="utf-8",
    )
    environ = {"GRAPH_TENANT_ID": "existing"}
    count = module._load_env_file(env_file, environ)

    assert count == 2
    assert environ["GRAPH_CLIENT_ID"] == "abc-123"
    assert environ["GRAPH_TENANT_ID"] == "existing"
    assert environ["GRAPH_REDIRECT_URI"] == "http://localhost:8400"
    assert "EMPTY" not in environ


def test_parse_env_value_unquotes_and_escapes() -> None:
    module = _load_module()
    assert module._parse_env_value(' "a\\nb" ') == "a\nb"
    assert module._parse_env_value("'literal # hash'") == "literal # hash"


def test_load_environment_prefers_repo_then_hermes(
    tmp_path: Path, monkeypatch
) -> None:
    module = _load_module()
    repo = tmp_path / "repo"
    repo.mkdir()
    (repo / ".env").write_text(
        "GRAPH_CLIENT_ID=repo-client\nONLY_REPO=1\n", encoding="utf-8"
    )
    hermes_home = tmp_path / "hermes"
    hermes_home.mkdir()
    hermes_env = hermes_home / ".env"
    hermes_env.write_text(
        "GRAPH_CLIENT_ID=hermes-client\nGRAPH_CERT_PATHS=C:/cert.pfx\n",
        encoding="utf-8",
    )

    monkeypatch.setattr(module, "REPO_ROOT", repo)
    monkeypatch.setattr(module, "_hermes_env_path", lambda: hermes_env)
    for name in ("GRAPH_CLIENT_ID", "GRAPH_CERT_PATHS", "ONLY_REPO", "HERMES_HOME"):
        monkeypatch.delenv(name, raising=False)

    loaded = module._load_environment(None)

    assert loaded == [repo / ".env", hermes_env]
    assert os.environ["GRAPH_CLIENT_ID"] == "repo-client"
    assert os.environ["GRAPH_CERT_PATHS"] == "C:/cert.pfx"
    assert os.environ["HERMES_HOME"] == str(hermes_home)


def test_explicit_env_file_replaces_auto_discovery(
    tmp_path: Path, monkeypatch
) -> None:
    module = _load_module()
    repo = tmp_path / "repo"
    repo.mkdir()
    (repo / ".env").write_text("GRAPH_CLIENT_ID=repo-client\n", encoding="utf-8")
    explicit = tmp_path / "custom.env"
    explicit.write_text("GRAPH_CLIENT_ID=custom-client\n", encoding="utf-8")
    local_hermes = tmp_path / "local" / "hermes"
    local_hermes.mkdir(parents=True)

    monkeypatch.setattr(module, "REPO_ROOT", repo)
    monkeypatch.setattr(module, "_hermes_env_path", lambda: None)
    for name in ("GRAPH_CLIENT_ID", "HERMES_HOME"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))

    loaded = module._load_environment(str(explicit))

    assert loaded == [explicit]
    assert os.environ["GRAPH_CLIENT_ID"] == "custom-client"
    assert os.environ["HERMES_HOME"] == str(local_hermes)
