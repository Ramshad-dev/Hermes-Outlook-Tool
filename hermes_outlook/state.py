from __future__ import annotations

import sqlite3
import threading
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Iterable

_SCHEMA = """
CREATE TABLE IF NOT EXISTS watermarks (
    state_key TEXT PRIMARY KEY,
    mailbox TEXT NOT NULL,
    folder TEXT NOT NULL,
    last_received TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS seen_messages (
    state_key TEXT NOT NULL,
    message_id TEXT NOT NULL,
    received_at TEXT,
    first_seen TEXT NOT NULL,
    PRIMARY KEY (state_key, message_id)
);
CREATE INDEX IF NOT EXISTS idx_seen_messages_first_seen
    ON seen_messages (state_key, first_seen);
"""


def _now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


class WatermarkStore:
    def __init__(self, path: Path | str) -> None:
        self.path = Path(path).expanduser()
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise sqlite3.OperationalError(
                f"Cannot create Outlook state directory {self.path.parent}: {exc}"
            ) from exc
        self._lock = threading.Lock()
        self._connection = sqlite3.connect(
            str(self.path),
            timeout=30.0,
            check_same_thread=False,
        )
        self._connection.row_factory = sqlite3.Row
        with self._lock:
            self._connection.execute("PRAGMA journal_mode=WAL")
            self._connection.execute("PRAGMA busy_timeout=30000")
            self._connection.executescript(_SCHEMA)
            self._connection.commit()

    def close(self) -> None:
        with self._lock:
            self._connection.close()

    def __enter__(self) -> WatermarkStore:
        return self

    def __exit__(self, exc_type: object, exc: object, traceback: object) -> None:
        self.close()

    def get_watermark(self, state_key: str) -> str | None:
        with self._lock:
            row = self._connection.execute(
                "SELECT last_received FROM watermarks WHERE state_key = ?",
                (state_key,),
            ).fetchone()
        return str(row["last_received"]) if row else None

    def set_watermark(
        self,
        state_key: str,
        *,
        mailbox: str,
        folder: str,
        last_received: str,
    ) -> None:
        with self._lock:
            self._connection.execute(
                """
                INSERT INTO watermarks (state_key, mailbox, folder, last_received, updated_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(state_key) DO UPDATE SET
                    mailbox = excluded.mailbox,
                    folder = excluded.folder,
                    last_received = excluded.last_received,
                    updated_at = excluded.updated_at
                """,
                (state_key, mailbox, folder, last_received, _now_iso()),
            )
            self._connection.commit()

    def seen_ids(self, state_key: str, message_ids: Iterable[str]) -> set[str]:
        ids = [message_id for message_id in message_ids if message_id]
        if not ids:
            return set()
        found: set[str] = set()
        with self._lock:
            for start in range(0, len(ids), 500):
                chunk = ids[start : start + 500]
                placeholders = ",".join("?" for _ in chunk)
                rows = self._connection.execute(
                    f"SELECT message_id FROM seen_messages "
                    f"WHERE state_key = ? AND message_id IN ({placeholders})",
                    (state_key, *chunk),
                ).fetchall()
                found.update(str(row["message_id"]) for row in rows)
        return found

    def mark_seen(
        self,
        state_key: str,
        messages: Iterable[tuple[str, str | None]],
    ) -> None:
        entries = [(message_id, received_at) for message_id, received_at in messages]
        if not entries:
            return
        now = _now_iso()
        with self._lock:
            self._connection.executemany(
                """
                INSERT OR IGNORE INTO seen_messages
                    (state_key, message_id, received_at, first_seen)
                VALUES (?, ?, ?, ?)
                """,
                [
                    (state_key, message_id, received_at, now)
                    for message_id, received_at in entries
                ],
            )
            self._connection.commit()

    def prune_seen(
        self,
        state_key: str,
        *,
        keep_days: int = 14,
        now: datetime | None = None,
    ) -> int:
        current = now or datetime.now(timezone.utc)
        cutoff = (current - timedelta(days=max(1, keep_days))).strftime(
            "%Y-%m-%dT%H:%M:%SZ"
        )
        with self._lock:
            cursor = self._connection.execute(
                "DELETE FROM seen_messages WHERE state_key = ? AND first_seen < ?",
                (state_key, cutoff),
            )
            self._connection.commit()
            return int(cursor.rowcount or 0)

    def reset(self, state_key: str) -> None:
        with self._lock:
            self._connection.execute(
                "DELETE FROM seen_messages WHERE state_key = ?", (state_key,)
            )
            self._connection.execute(
                "DELETE FROM watermarks WHERE state_key = ?", (state_key,)
            )
            self._connection.commit()
