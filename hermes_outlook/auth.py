from __future__ import annotations

import logging
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable
from urllib.parse import urlsplit

import msal
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.serialization import pkcs12
from msal_extensions import PersistedTokenCache, build_encrypted_persistence

from .config import Settings
from .errors import (
    AuthenticationRequiredError,
    CertificateError,
    OutlookError,
    TokenCacheError,
)
from .mailbox import resolve_target

logger = logging.getLogger(__name__)

RESERVED_SCOPES = frozenset({"openid", "profile", "offline_access"})


def _authority(tenant_id: str) -> str:
    return f"https://login.microsoftonline.com/{tenant_id}"


def _safe_result_error(result: dict[str, Any] | None) -> str:
    if not result:
        return "Microsoft sign-in did not return a result"
    error = result.get("error") or "unknown_error"
    description = result.get("error_description") or "no description"
    return f"Microsoft sign-in failed ({error}): {description}"


def _normalize_thumbprint(value: str) -> str:
    return "".join(character for character in value if character not in " :\t\r\n").upper()


def _certificate_time(certificate: x509.Certificate, name: str) -> datetime | None:
    utc_value = getattr(certificate, f"{name}_utc", None)
    if utc_value is not None:
        return utc_value
    value = getattr(certificate, name, None)
    if value is None:
        return None
    if value.tzinfo is None:
        return value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc)


@dataclass(frozen=True)
class CertificateCredential:
    path: Path
    thumbprint: str
    private_key_pem: str
    public_certificate_pem: str | None
    not_valid_before: datetime | None = None
    not_valid_after: datetime | None = None

    def summary(self) -> dict[str, Any]:
        now = datetime.now(timezone.utc)
        return {
            "path": str(self.path),
            "thumbprint": self.thumbprint,
            "not_valid_before": self.not_valid_before.isoformat()
            if self.not_valid_before
            else None,
            "not_valid_after": self.not_valid_after.isoformat()
            if self.not_valid_after
            else None,
            "expired": bool(self.not_valid_after and self.not_valid_after <= now),
        }


def _passphrase_bytes(settings: Settings) -> bytes | None:
    if not settings.app_cert_passphrase:
        return None
    return settings.app_cert_passphrase.encode("utf-8")


def _load_pkcs12(data: bytes, password: bytes | None) -> tuple[Any, Any]:
    try:
        key, certificate, _ = pkcs12.load_key_and_certificates(data, password)
        return key, certificate
    except ValueError:
        if password is None:
            key, certificate, _ = pkcs12.load_key_and_certificates(data, b"")
            return key, certificate
        try:
            key, certificate, _ = pkcs12.load_key_and_certificates(data, b"")
            return key, certificate
        except ValueError:
            raise


def _load_certificate_file(
    path: Path,
    *,
    index: int,
    settings: Settings,
) -> CertificateCredential:
    try:
        data = path.expanduser().read_bytes()
    except OSError as exc:
        raise CertificateError(f"{path}: cannot read certificate: {exc}") from exc

    password = _passphrase_bytes(settings)
    key: Any = None
    certificate: x509.Certificate | None = None
    load_error: Exception | None = None

    suffix = path.suffix.casefold()
    if suffix in {".pfx", ".p12"}:
        try:
            key, certificate = _load_pkcs12(data, password)
        except Exception as exc:
            load_error = exc
    else:
        try:
            certificate = x509.load_pem_x509_certificate(data)
        except ValueError:
            certificate = None
        try:
            key = serialization.load_pem_private_key(data, password=password)
        except (TypeError, ValueError) as exc:
            load_error = exc
            if password is not None:
                try:
                    key = serialization.load_pem_private_key(data, password=None)
                    load_error = None
                except (TypeError, ValueError):
                    pass
            if key is None:
                try:
                    key, certificate = _load_pkcs12(data, password)
                    load_error = None
                except Exception:
                    pass

    if key is None:
        detail = "wrong or missing GRAPH_CERT_PASSPHRASE" if load_error else "no private key"
        raise CertificateError(
            f"{path}: cannot load certificate ({detail}). "
            "Use a PFX/P12 file or a PEM file containing both the private key and certificate."
        ) from load_error

    configured = (
        settings.app_cert_thumbprints[index]
        if index < len(settings.app_cert_thumbprints)
        else None
    )
    if configured:
        thumbprint = _normalize_thumbprint(configured)
    elif certificate is not None:
        thumbprint = certificate.fingerprint(hashes.SHA1()).hex().upper()
    else:
        raise CertificateError(
            f"{path}: no certificate found. Provide a combined PEM/PFX file or set "
            "GRAPH_CERT_THUMBPRINTS in the same order as GRAPH_CERT_PATHS."
        )
    if not thumbprint:
        raise CertificateError(f"{path}: certificate thumbprint is empty")

    private_key_pem = key.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.PKCS8,
        serialization.NoEncryption(),
    ).decode("utf-8")
    public_certificate_pem = (
        certificate.public_bytes(serialization.Encoding.PEM).decode("utf-8")
        if certificate is not None
        else None
    )
    return CertificateCredential(
        path=path,
        thumbprint=thumbprint,
        private_key_pem=private_key_pem,
        public_certificate_pem=public_certificate_pem,
        not_valid_before=_certificate_time(certificate, "not_valid_before")
        if certificate is not None
        else None,
        not_valid_after=_certificate_time(certificate, "not_valid_after")
        if certificate is not None
        else None,
    )


def load_certificate_credentials(settings: Settings) -> tuple[CertificateCredential, ...]:
    if not settings.app_cert_paths:
        raise CertificateError(
            "App mode requires at least one certificate in GRAPH_CERT_PATHS."
        )
    credentials: list[CertificateCredential] = []
    failures: list[str] = []
    for index, path in enumerate(settings.app_cert_paths):
        try:
            credentials.append(
                _load_certificate_file(path, index=index, settings=settings)
            )
        except CertificateError as exc:
            failures.append(exc.message)
            logger.warning("Skipping unusable app certificate: %s", exc.message)
    if not credentials:
        raise CertificateError(
            "No usable app certificate was found. " + "; ".join(failures)
        )
    return tuple(credentials)


def inspect_certificates(settings: Settings) -> dict[str, Any]:
    certificates: list[dict[str, Any]] = []
    for index, path in enumerate(settings.app_cert_paths):
        try:
            credential = _load_certificate_file(path, index=index, settings=settings)
        except CertificateError as exc:
            certificates.append(
                {
                    "path": str(path),
                    "ok": False,
                    "error": exc.message,
                }
            )
        else:
            summary = credential.summary()
            summary["ok"] = True
            certificates.append(summary)
    return {
        "configured_paths": len(settings.app_cert_paths),
        "usable_certificates": sum(1 for item in certificates if item.get("ok")),
        "certificates": certificates,
    }


class GraphAuthenticator:
    def __init__(
        self,
        settings: Settings,
        *,
        cache: Any | None = None,
        app: Any | None = None,
    ) -> None:
        self.settings = settings
        self.cache_path = settings.token_cache_path
        try:
            self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise TokenCacheError(
                f"Cannot create token cache directory {self.cache_path.parent}: {exc}"
            ) from exc
        if cache is None:
            try:
                persistence = build_encrypted_persistence(str(self.cache_path))
            except Exception as exc:
                raise TokenCacheError(
                    "Secure token storage is unavailable. The Outlook plugin requires "
                    "Windows DPAPI, macOS Keychain, or Linux libsecret."
                ) from exc
            cache = PersistedTokenCache(persistence)
        self.cache = cache
        try:
            self.app = app or msal.PublicClientApplication(
                client_id=settings.client_id,
                authority=_authority(settings.tenant_id),
                token_cache=self.cache,
            )
        except Exception as exc:
            raise OutlookError(f"Cannot initialize Microsoft authentication: {exc}") from exc

    @property
    def scopes(self) -> list[str]:
        # MSAL rejects reserved scopes as input and adds them itself.
        return [scope for scope in self.settings.scopes if scope not in RESERVED_SCOPES]

    def _accounts(self) -> list[dict[str, Any]]:
        try:
            if self.settings.mailbox_user:
                return list(self.app.get_accounts(username=self.settings.mailbox_user))
            return list(self.app.get_accounts())
        except Exception as exc:
            raise OutlookError(f"Cannot read the Outlook account cache: {exc}") from exc

    def _select_account(self) -> dict[str, Any] | None:
        accounts = self._accounts()
        return accounts[0] if accounts else None

    def get_access_token(
        self,
        *,
        interactive: bool = False,
        force_refresh: bool = False,
        force_interactive: bool = False,
    ) -> str:
        account = self._select_account()
        if account and not force_interactive:
            result = self.app.acquire_token_silent(
                self.scopes,
                account=account,
                force_refresh=force_refresh,
            )
            if result and result.get("access_token"):
                return str(result["access_token"])
        if not interactive:
            raise AuthenticationRequiredError(
                "No valid Outlook session is available. Run `hermes outlook login` "
                "to sign in, then retry."
            )
        try:
            result = self.app.acquire_token_interactive(
                self.scopes,
                prompt="select_account" if force_interactive else None,
                login_hint=self.settings.mailbox_user,
                port=self.settings.redirect_port,
                timeout=300,
            )
        except Exception as exc:
            raise OutlookError(f"Interactive Microsoft sign-in failed: {exc}") from exc
        if not result or not result.get("access_token"):
            raise OutlookError(_safe_result_error(result))
        return str(result["access_token"])

    def login(self) -> dict[str, Any]:
        self.get_access_token(interactive=True, force_interactive=True)
        accounts = self._accounts()
        if not accounts:
            return {"authenticated": True, "auth_mode": "delegated", "account": None}
        return {
            "authenticated": True,
            "auth_mode": "delegated",
            "account": self._account_summary(accounts[0]),
        }

    def status(self) -> dict[str, Any]:
        accounts = self._accounts()
        if not accounts:
            return {
                "authenticated": False,
                "auth_mode": "delegated",
                "account": None,
                "cache": str(self.cache_path),
            }
        account = accounts[0]
        result = self.app.acquire_token_silent(self.scopes, account=account)
        return {
            "authenticated": bool(result and result.get("access_token")),
            "auth_mode": "delegated",
            "account": self._account_summary(account),
            "cache": str(self.cache_path),
        }

    def logout(self) -> dict[str, Any]:
        accounts = self._accounts()
        for account in accounts:
            try:
                self.app.remove_account(account)
            except Exception:
                logger.debug("Unable to remove one cached account", exc_info=True)
        for path in (self.cache_path, Path(f"{self.cache_path}.lockfile")):
            try:
                path.unlink(missing_ok=True)
            except OSError:
                logger.debug("Unable to remove cache file %s", path, exc_info=True)
        return {
            "authenticated": False,
            "auth_mode": "delegated",
            "removed_accounts": len(accounts),
        }

    @staticmethod
    def _account_summary(account: dict[str, Any]) -> dict[str, Any]:
        return {
            "username": account.get("username"),
            "name": account.get("name"),
            "tenant_id": account.get("tenant_id") or account.get("realm"),
            "environment": account.get("environment"),
        }


def _graph_scope(settings: Settings) -> str:
    parsed = urlsplit(settings.graph_base_url)
    return f"{parsed.scheme}://{parsed.netloc}/.default"


class AppGraphAuthenticator:
    def __init__(
        self,
        settings: Settings,
        mailbox: str | None,
        *,
        cache: Any | None = None,
        credentials: tuple[CertificateCredential, ...] | None = None,
        app_factory: Callable[..., Any] | None = None,
    ) -> None:
        self.settings = settings
        self.mailbox = mailbox
        self.cache = cache
        self.credentials = (
            load_certificate_credentials(settings)
            if credentials is None
            else credentials
        )
        if not self.credentials:
            raise CertificateError("App mode requires at least one certificate.")
        self._app_factory = app_factory or msal.ConfidentialClientApplication
        self._apps: list[tuple[CertificateCredential, Any]] = []
        self._active_credential: CertificateCredential | None = None
        for credential in self.credentials:
            client_credential: dict[str, str] = {
                "private_key": credential.private_key_pem,
                "thumbprint": credential.thumbprint,
            }
            if credential.public_certificate_pem:
                client_credential["public_certificate"] = credential.public_certificate_pem
            kwargs: dict[str, Any] = {
                "client_id": settings.resolved_app_client_id,
                "authority": _authority(settings.tenant_id),
                "client_credential": client_credential,
            }
            if self.cache is not None:
                kwargs["token_cache"] = self.cache
            try:
                app = self._app_factory(**kwargs)
            except Exception as exc:
                raise OutlookError(
                    f"Cannot initialize app-only Microsoft authentication: {exc}"
                ) from exc
            self._apps.append((credential, app))

    @property
    def scopes(self) -> list[str]:
        return [_graph_scope(self.settings)]

    def get_access_token(
        self,
        *,
        interactive: bool = False,
        force_refresh: bool = False,
        force_interactive: bool = False,
    ) -> str:
        del interactive, force_refresh, force_interactive
        failures: list[str] = []
        now = datetime.now(timezone.utc)
        for credential, app in self._apps:
            if credential.not_valid_after and credential.not_valid_after <= now:
                failures.append(
                    f"{credential.thumbprint}: certificate expired at "
                    f"{credential.not_valid_after.isoformat()}"
                )
                continue
            try:
                result = app.acquire_token_for_client(scopes=self.scopes)
            except Exception as exc:
                failures.append(f"{credential.thumbprint}: {type(exc).__name__}")
                continue
            if result and result.get("access_token"):
                self._active_credential = credential
                return str(result["access_token"])
            failures.append(f"{credential.thumbprint}: {_safe_result_error(result)}")
        raise AuthenticationRequiredError(
            "App-only Microsoft Graph authentication failed: " + "; ".join(failures)
        )

    def login(self) -> dict[str, Any]:
        self.get_access_token()
        return {
            "authenticated": True,
            "auth_mode": "app",
            "account": {"username": self.mailbox},
        }

    def status(self) -> dict[str, Any]:
        result: dict[str, Any] = {
            "authenticated": False,
            "auth_mode": "app",
            "account": {"username": self.mailbox},
            "mailbox": self.mailbox,
            "certificates": [credential.summary() for credential in self.credentials],
            "active_thumbprint": None,
        }
        try:
            self.get_access_token()
        except OutlookError as exc:
            result["error"] = {"code": exc.code, "message": exc.message}
            return result
        result["authenticated"] = True
        result["active_thumbprint"] = (
            self._active_credential.thumbprint if self._active_credential else None
        )
        return result

    def logout(self) -> dict[str, Any]:
        return {
            "authenticated": False,
            "auth_mode": "app",
            "removed_accounts": 0,
            "message": "App-only mode has no cached user session to remove.",
        }


def build_authenticator(
    settings: Settings,
    mailbox: str | None = None,
    *,
    cache: Any | None = None,
) -> GraphAuthenticator | AppGraphAuthenticator:
    target = resolve_target(settings, mailbox)
    if target.mode == "app":
        return AppGraphAuthenticator(settings, target.mailbox, cache=cache)
    return GraphAuthenticator(settings, cache=cache)
