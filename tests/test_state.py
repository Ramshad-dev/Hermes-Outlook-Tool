from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path

from hermes_outlook.state import WatermarkStore


def _now() -> datetime:
    return datetime.now(timezone.utc)


def test_watermark_round_trip(tmp_path: Path) -> None:
    with WatermarkStore(tmp_path / "state.db") as store:
        assert store.get_watermark("key") is None
        store.set_watermark(
            "key",
            mailbox="shared@contoso.com",
            folder="inbox",
            last_received="2026-01-02T03:04:05Z",
        )
        assert store.get_watermark("key") == "2026-01-02T03:04:05Z"


def test_seen_ids_are_per_state_key(tmp_path: Path) -> None:
    with WatermarkStore(tmp_path / "state.db") as store:
        store.mark_seen("a", [("msg1", "2026-01-02T03:04:05Z")])
        assert store.seen_ids("a", ["msg1", "msg2"]) == {"msg1"}
        assert store.seen_ids("b", ["msg1"]) == set()


def test_prune_and_reset(tmp_path: Path) -> None:
    with WatermarkStore(tmp_path / "state.db") as store:
        store.set_watermark(
            "key",
            mailbox="shared@contoso.com",
            folder="inbox",
            last_received="2026-01-02T03:04:05Z",
        )
        store.mark_seen("key", [("msg1", "2026-01-02T03:04:05Z")])
        assert store.prune_seen("key", keep_days=14, now=_now() + timedelta(days=30)) == 1
        assert store.seen_ids("key", ["msg1"]) == set()
        store.reset("key")
        assert store.get_watermark("key") is None
