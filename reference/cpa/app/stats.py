"""Local statistics (SQLite) for the main page "This month" and for MLOps.
See docs/App_Design.md section 9.

Stored: runs (engine block, pages, seconds, changes found), review decisions per row
(type, heading, status, source, edits) and sessions (review time, missed-change check).
NOT stored: document text, "what changed" lines, comments, file paths.
File: output/cpa_stats.sqlite
"""
from __future__ import annotations

import datetime as dt
import json
import sqlite3
import time
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DB_PATH = ROOT / "output" / "cpa_stats.sqlite"
SCHEMA_VERSION = 1

_SCHEMA = """
CREATE TABLE IF NOT EXISTS runs (
    run_id TEXT PRIMARY KEY, session_id TEXT NOT NULL, time REAL NOT NULL,
    engine_version TEXT, git_commit TEXT, profile TEXT, settings_json TEXT,
    pages_old INTEGER, pages_new INTEGER, seconds REAL, changes_found INTEGER);
CREATE TABLE IF NOT EXISTS decisions (
    run_id TEXT NOT NULL, final_row_id INTEGER NOT NULL, origin_ids TEXT, source TEXT, edits TEXT,
    type TEXT, heading TEXT, status TEXT, reject_reason TEXT, review_seconds REAL, updated REAL,
    PRIMARY KEY (run_id, final_row_id));
CREATE TABLE IF NOT EXISTS sessions (
    session_id TEXT PRIMARY KEY, created REAL, finished REAL, total_review_seconds REAL,
    missed_check_done INTEGER, updated REAL);
CREATE INDEX IF NOT EXISTS runs_time ON runs(time);
CREATE INDEX IF NOT EXISTS decisions_run ON decisions(run_id);
"""

class Stats:
    def __init__(self, path=None):
        self.path = Path(path or DB_PATH)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(self.path)
        self.db.executescript(_SCHEMA)
        if self.db.execute("PRAGMA user_version").fetchone()[0] < SCHEMA_VERSION:
            self.db.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")
        self.db.commit()

    def close(self) -> None:
        self.db.close()

    # ---------------------------------------------------------------- writing
    def record_run(self, session, seconds: float, pages_old: int, pages_new: int) -> str:
        """One comparison run (after Compare). Remembers the run id in the session."""
        eng = session.data.get("engine") or {}
        run_id = time.strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]
        self.db.execute("INSERT INTO runs VALUES (?,?,?,?,?,?,?,?,?,?,?)", (
            run_id, session.id, time.time(), eng.get("version"), eng.get("git_commit"),
            eng.get("profile"), json.dumps(eng.get("settings", {}), sort_keys=True),
            pages_old, pages_new, round(seconds, 2), len(session.rows)))
        self.db.commit()
        session.data["run_id"] = run_id
        session.save()
        return run_id

    def sync_session(self, session) -> None:
        """Copy the session's current review state (no text) into the database."""
        run_id = session.data.get("run_id")
        now = time.time()
        if run_id:
            self.db.executemany(
                "INSERT OR REPLACE INTO decisions VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                [(run_id, r.no, json.dumps(r.origin_ids), r.source, json.dumps(r.edits), r.kind,
                  r.heading, r.status, r.reject_reason, None, now) for r in session.rows])
        open_rows = sum(1 for r in session.rows if r.status in ("Pending", "Follow-up"))
        finished = session.data.get("finished") or (now if session.rows and not open_rows else None)
        self.db.execute("INSERT OR REPLACE INTO sessions VALUES (?,?,?,?,?,?)", (
            session.id, session.data.get("created"), finished,
            round(session.data.get("review_seconds", 0.0), 1),
            int(bool(session.data.get("missed_check_done"))), now))
        self.db.commit()

    # ---------------------------------------------------------------- reading
    def month_summary(self, year: int | None = None, month: int | None = None) -> dict:
        """Numbers for the main page "This month" (D) + 6-month trends for the small lines."""
        today = dt.date.today()
        year, month = year or today.year, month or today.month
        months = [_shift(year, month, -k) for k in range(5, -1, -1)]          # oldest .. this month
        trend = [self._month(y, m) for y, m in months]
        cur = trend[-1]
        return dict(cur, trend={k: [t[k] for t in trend] for k in
                                ("sessions", "changes_reviewed", "approval_rate", "avg_review_minutes")})

    def _month(self, year: int, month: int) -> dict:
        start = dt.datetime(year, month, 1).timestamp()
        y2, m2 = _shift(year, month, 1)
        end = dt.datetime(y2, m2, 1).timestamp()
        sids = [r[0] for r in self.db.execute(
            "SELECT DISTINCT session_id FROM runs WHERE time >= ? AND time < ?", (start, end))]
        if not sids:
            return dict(sessions=0, sessions_done=0, changes_reviewed=0, approval_rate=None,
                        avg_review_minutes=None, estimated_recall=None)
        q = ",".join("?" * len(sids))
        latest = [r[0] for r in self.db.execute(
            f"SELECT run_id FROM runs r WHERE session_id IN ({q}) AND time = "
            f"(SELECT MAX(time) FROM runs WHERE session_id = r.session_id)", sids)]
        rq = ",".join("?" * len(latest))
        rows = self.db.execute(f"SELECT source, status FROM decisions WHERE run_id IN ({rq})", latest).fetchall()
        reviewed = sum(1 for _, s in rows if s in ("Approved", "Rejected"))
        auto = [s for src, s in rows if src in ("Auto", "AutoEdited") and s in ("Approved", "Rejected")]
        approval = round(100 * sum(1 for s in auto if s == "Approved") / len(auto), 1) if auto else None
        sess = self.db.execute(f"SELECT finished, total_review_seconds, missed_check_done, session_id "
                               f"FROM sessions WHERE session_id IN ({q})", sids).fetchall()
        done = sum(1 for f, *_ in sess if f)
        times = [t for _, t, *_ in sess if t]
        avg = round(sum(times) / len(times) / 60, 1) if times else None
        return dict(sessions=len(sids), sessions_done=done, changes_reviewed=reviewed,
                    approval_rate=approval, avg_review_minutes=avg,
                    estimated_recall=self._recall([s for *_, m, s in sess if m], latest))

    def _recall(self, checked_sessions: list[str], latest_runs: list[str]):
        """Estimated recall (V1.2): auto rows kept ÷ (auto rows kept + Manual rows),
        only for sessions where the reviewer looked for missed changes."""
        if not checked_sessions:
            return None
        q = ",".join("?" * len(checked_sessions))
        runs = [r[0] for r in self.db.execute(
            f"SELECT run_id FROM runs WHERE session_id IN ({q})", checked_sessions)
            if r[0] in latest_runs]
        if not runs:
            return None
        rq = ",".join("?" * len(runs))
        rows = self.db.execute(f"SELECT source, status FROM decisions WHERE run_id IN ({rq})", runs).fetchall()
        kept = sum(1 for src, s in rows if src in ("Auto", "AutoEdited") and s == "Approved")
        manual = sum(1 for src, s in rows if src == "Manual" and s == "Approved")
        return round(100 * kept / (kept + manual), 1) if kept + manual else None

def _shift(year: int, month: int, k: int) -> tuple[int, int]:
    """(year, month) moved by k months."""
    n = year * 12 + (month - 1) + k
    return n // 12, n % 12 + 1
