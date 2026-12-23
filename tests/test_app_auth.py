from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import pytest
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.hazmat.primitives.serialization import BestAvailableEncryption, pkcs12
from cryptography.x509.oid import NameOID

from hermes_outlook.auth import (
    AppGraphAuthenticator,
    CertificateCredential,
    inspect_certificates,
    load_certificate_credentials,
)
from hermes_outlook.config import Settings
from hermes_outlook.errors import AuthenticationRequiredError, CertificateError


def app_settings(tmp_path: Path, **overrides: object) -> Settings:
    values: dict[str, object] = {
        "client_id": "client",
        "tenant_id": "contoso.onmicrosoft.com",
        "token_cache_path": tmp_path / "cache.bin",
        "auth_mode": "app",
        "enable_app_mode": True,
        "app_cert_paths": (tmp_path / "graph.pfx",),
        "mailbox_allowlist": ("shared@contoso.com",),
        "default_mailbox": "shared@contoso.com",
    }
    values.update(overrides)
    return Settings(**values)


def credential(thumbprint: str, *, expired: bool = False) -> CertificateCredential:
    now = datetime.now(timezone.utc)
    return CertificateCredential(
        path=Path("graph.pfx"),
        thumbprint=thumbprint,
        private_key_pem="private-key",
        public_certificate_pem=None,
        not_valid_after=now - timedelta(days=1)
        if expired
        else now + timedelta(days=30),
    )


class FakeConfidentialApp:
    def __init__(self, result: dict[str, Any]) -> None:
        self.result = result
        self.scopes: list[list[str]] = []

    def acquire_token_for_client(self, scopes: list[str]) -> dict[str, Any]:
        self.scopes.append(scopes)
        return self.result


class FakeFactory:
    def __init__(self, results: list[dict[str, Any]]) -> None:
        self.results = iter(results)
        self.kwargs: list[dict[str, Any]] = []
        self.apps: list[FakeConfidentialApp] = []

    def __call__(self, **kwargs: Any) -> FakeConfidentialApp:
        self.kwargs.append(kwargs)
        app = FakeConfidentialApp(next(self.results))
        self.apps.append(app)
        return app


def test_app_auth_rotates_to_next_certificate(tmp_path: Path) -> None:
    factory = FakeFactory(
        [
            {"error": "invalid_client", "error_description": "thumbprint mismatch"},
            {"access_token": "app-token"},
        ]
    )
    auth = AppGraphAuthenticator(
        app_settings(tmp_path),
        "shared@contoso.com",
        credentials=(credential("OLD"), credential("NEW")),
        app_factory=factory,
    )
    assert auth.get_access_token() == "app-token"
    assert auth._active_credential is not None
    assert auth._active_credential.thumbprint == "NEW"
    assert factory.apps[0].scopes == [["https://graph.microsoft.com/.default"]]
    assert factory.kwargs[0]["client_credential"]["private_key"] == "private-key"


def test_app_auth_skips_expired_certificate(tmp_path: Path) -> None:
    factory = FakeFactory([{"access_token": "unused"}])
    auth = AppGraphAuthenticator(
        app_settings(tmp_path),
        "shared@contoso.com",
        credentials=(credential("EXPIRED", expired=True),),
        app_factory=factory,
    )
    with pytest.raises(AuthenticationRequiredError, match="expired"):
        auth.get_access_token()
    assert factory.apps[0].scopes == []


def test_app_auth_reports_all_failures(tmp_path: Path) -> None:
    factory = FakeFactory(
        [
            {"error": "invalid_client", "error_description": "one"},
            {"error": "invalid_client", "error_description": "two"},
        ]
    )
    auth = AppGraphAuthenticator(
        app_settings(tmp_path),
        "shared@contoso.com",
        credentials=(credential("ONE"), credential("TWO")),
        app_factory=factory,
    )
    with pytest.raises(AuthenticationRequiredError, match="ONE"):
        auth.get_access_token()


def _certificate(tmp_path: Path) -> tuple[Path, str]:
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "test")])
    now = datetime.now(timezone.utc)
    certificate = (
        x509.CertificateBuilder()
        .subject_name(name)
        .issuer_name(name)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - timedelta(days=1))
        .not_valid_after(now + timedelta(days=30))
        .sign(key, hashes.SHA256())
    )
    path = tmp_path / "graph.pfx"
    path.write_bytes(
        pkcs12.serialize_key_and_certificates(
            b"test",
            key,
            certificate,
            None,
            BestAvailableEncryption(b"passphrase"),
        )
    )
    return path, certificate.fingerprint(hashes.SHA1()).hex().upper()


def test_loads_encrypted_pfx(tmp_path: Path) -> None:
    path, thumbprint = _certificate(tmp_path)
    settings = app_settings(
        tmp_path,
        app_cert_paths=(path,),
        app_cert_passphrase="passphrase",
    )
    credentials = load_certificate_credentials(settings)
    assert len(credentials) == 1
    assert credentials[0].thumbprint == thumbprint
    assert credentials[0].public_certificate_pem is not None
    report = inspect_certificates(settings)
    assert report["usable_certificates"] == 1
    assert report["certificates"][0]["ok"] is True


def test_wrong_pfx_passphrase_fails_closed(tmp_path: Path) -> None:
    path, _ = _certificate(tmp_path)
    settings = app_settings(
        tmp_path,
        app_cert_paths=(path,),
        app_cert_passphrase="wrong",
    )
    with pytest.raises(CertificateError, match="No usable app certificate"):
        load_certificate_credentials(settings)


def test_app_auth_requires_certificate_paths(tmp_path: Path) -> None:
    settings = Settings(
        client_id="client",
        token_cache_path=tmp_path / "cache.bin",
    )
    with pytest.raises(CertificateError, match="GRAPH_CERT_PATHS"):
        load_certificate_credentials(settings)
