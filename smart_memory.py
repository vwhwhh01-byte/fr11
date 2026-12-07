"""Persistent, conservative site memory for authorized checkout QA.

This module stores observations and resumable checkpoints. It deliberately does
not click controls, submit orders, bypass site protections, or replay actions.
"""
from __future__ import annotations
import json
import sqlite3
import time
from pathlib import Path
from typing import Any

SCHEMA = """
PRAGMA journal_mode=WAL;
CREATE TABLE IF NOT EXISTS site_profiles (
  site_key TEXT PRIMARY KEY, display_url TEXT NOT NULL,
  created_at REAL NOT NULL, updated_at REAL NOT NULL
);
CREATE TABLE IF NOT EXISTS observations (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  site_key TEXT NOT NULL, kind TEXT NOT NULL, label TEXT NOT NULL,
  payload_json TEXT NOT NULL, verified INTEGER NOT NULL DEFAULT 0,
  confidence REAL NOT NULL DEFAULT 0.0, created_at REAL NOT NULL,
  UNIQUE(site_key, kind, label),
  FOREIGN KEY(site_key) REFERENCES site_profiles(site_key)
);
CREATE TABLE IF NOT EXISTS checkpoints (
  site_key TEXT PRIMARY KEY, run_id TEXT NOT NULL, step_name TEXT NOT NULL,
  state_json TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'paused',
  updated_at REAL NOT NULL,
  FOREIGN KEY(site_key) REFERENCES site_profiles(site_key)
);
CREATE TABLE IF NOT EXISTS incidents (
  id INTEGER PRIMARY KEY AUTOINCREMENT, site_key TEXT NOT NULL,
  step_name TEXT NOT NULL, error_text TEXT NOT NULL, created_at REAL NOT NULL,
  FOREIGN KEY(site_key) REFERENCES site_profiles(site_key)
);
"""

class SmartMemory:
    """SQLite-backed memory; only explicitly verified observations are reusable."""
    def __init__(self, db_path: str | Path):
        self.db_path = str(db_path)
        Path(self.db_path).parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as db:
            db.executescript(SCHEMA)

    def _connect(self):
        db = sqlite3.connect(self.db_path, timeout=15)
        db.execute("PRAGMA foreign_keys=ON")
        return db

    @staticmethod
    def site_key(url: str) -> str:
        from urllib.parse import urlsplit
        p = urlsplit(url.strip())
        if p.scheme not in {"http", "https"} or not p.hostname:
            raise ValueError("A valid http(s) site URL is required")
        return p.hostname.lower().removeprefix("www.")

    def ensure_site(self, url: str) -> str:
        key = self.site_key(url); now = time.time()
        with self._connect() as db:
            db.execute("INSERT INTO site_profiles VALUES(?,?,?,?) "
                       "ON CONFLICT(site_key) DO UPDATE SET display_url=excluded.display_url, updated_at=excluded.updated_at",
                       (key, url, now, now))
        return key

    def learn(self, url: str, kind: str, label: str, payload: dict[str, Any], *, verified: bool = False) -> None:
        if kind not in {"seed", "button", "input", "dropdown", "step", "selector", "wilaya", "commune"}:
            raise ValueError("Unsupported memory kind")
        key = self.ensure_site(url); now = time.time()
        # Unverified data is retained as a candidate but cannot be returned as reusable knowledge.
        with self._connect() as db:
            db.execute("""INSERT INTO observations
                (site_key,kind,label,payload_json,verified,confidence,created_at)
                VALUES(?,?,?,?,?,?,?) ON CONFLICT(site_key,kind,label) DO UPDATE SET
                payload_json=excluded.payload_json, verified=excluded.verified,
                confidence=excluded.confidence, created_at=excluded.created_at""",
                (key, kind, label, json.dumps(payload, ensure_ascii=False), int(verified),
                 1.0 if verified else 0.25, now))

    def get_verified(self, url: str, kind: str | None = None) -> list[dict[str, Any]]:
        key = self.site_key(url)
        with self._connect() as db:
            if kind:
                rows = db.execute("SELECT kind,label,payload_json,confidence FROM observations WHERE site_key=? AND verified=1 AND kind=? ORDER BY id", (key, kind)).fetchall()
            else:
                rows = db.execute("SELECT kind,label,payload_json,confidence FROM observations WHERE site_key=? AND verified=1 ORDER BY id", (key,)).fetchall()
        return [{"kind":r[0], "label":r[1], "payload":json.loads(r[2]), "confidence":r[3]} for r in rows]

    def save_checkpoint(self, url: str, run_id: str, step_name: str, state: dict[str, Any]) -> None:
        key = self.ensure_site(url); now = time.time()
        with self._connect() as db:
            db.execute("""INSERT INTO checkpoints VALUES(?,?,?,?,?,?)
                ON CONFLICT(site_key) DO UPDATE SET run_id=excluded.run_id,
                step_name=excluded.step_name,state_json=excluded.state_json,
                status='paused',updated_at=excluded.updated_at""",
                (key, run_id, step_name, json.dumps(state, ensure_ascii=False), "paused", now))

    def load_checkpoint(self, url: str) -> dict[str, Any] | None:
        key = self.site_key(url)
        with self._connect() as db:
            row = db.execute("SELECT run_id,step_name,state_json,status,updated_at FROM checkpoints WHERE site_key=?", (key,)).fetchone()
        if not row: return None
        return {"run_id":row[0], "step_name":row[1], "state":json.loads(row[2]), "status":row[3], "updated_at":row[4]}

    def clear_checkpoint(self, url: str) -> None:
        with self._connect() as db:
            db.execute("DELETE FROM checkpoints WHERE site_key=?", (self.site_key(url),))

    def record_incident(self, url: str, step_name: str, error_text: str) -> None:
        key = self.ensure_site(url)
        with self._connect() as db:
            db.execute("INSERT INTO incidents(site_key,step_name,error_text,created_at) VALUES(?,?,?,?)",
                       (key, step_name, error_text[:2000], time.time()))
