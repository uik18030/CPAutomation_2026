"""Review session: the rows to review (with status, edits, comments), auto-saved as JSON,
with undo / redo that survives a restart. See docs/App_Design.md sections 6 and 8.

Folder:  output/sessions/<id>/session.json  (+ shots/, changes.txt, converted PDFs)
Spec files are linked (path + size + modified time), never copied.
"""

from __future__ import annotations

import json
import os 
import subprocess
import time
import uuid
from dataclasses import asdict, dataclass, field
from pathlib import Path

ENGINE_VERSION = "0.9"
STATUSES = ("Pending", "Approved", "Rejected", "Follow-up")
KINDS = ("New", "Deleted", "Modified")
MAX_UNDO = 300
ROOT = Path(__file__).resolve().parents[2]

# ------------------------------------------------------------------ engine block (section 8.1)
def engine_block(profile: str = "Standard") -> dict:
    """Version, git commit, profile and every UPPER_CASE setting of the engine modules."""
    from cpa import clean, compare, extract, images, shots

    settings = {}
    for mod in (extract, clean, compare, images, shots):
        for name, value in vars(mod).items():
            if name.isupper() and not name.startswith("_") and isinstance(value, (int, float, tuple, str)):
                settings[f"{mod.__name__.split('.')[-1]}.{name}"] = list(value) if isinstance(value, tuple) else value
    try:
        commit = subprocess.run(["git", "rev-parse", "--short", "HEAD"], cwd=ROOT, capture_output=True,
                                text=True, timeout=5).stdout.strip() or "unknown"
    except (OSError, subprocess.SubprocessError):
        commit = "unknown"
    return {"version": ENGINE_VERSION, "git_commit": commit, "profile": profile, "settings": settings}

def file_info(path) -> dict:
    p = Path(path)
    st = p.stat()
    return {"path": str(p.resolve()), "size": st.st_size, "mtime": round(st.st_mtime, 3)}

# ------------------------------------------------------------------ rows
@dataclass
class Row:
    no: int                                  # engine change number (stable id)
    kind: str                                # New / Deleted / Modified  (column C, editable)
    heading: str                             # Sheet/Header             (column B, editable)
    details: list[str]                       # "what changed" lines      (app only, editable)
    old_png: str | None = None               # screenshots, relative to the session folder
    new_png: str | None = None
    old_pages: str = ""
    new_pages: str = ""
    status: str = "Pending"
    comment: str = ""
    source: str = "Auto"                     # Auto / Manual / AutoEdited
    edits: list[str] = field(default_factory=list)       # heading / type / description / crop / merged
    origin_ids: list[int] = field(default_factory=list)  # engine numbers this row came from
    reject_reason: str = ""
    orig_kind: str = ""
    orig_heading: str = ""
    orig_details: list[str] = field(default_factory=list)

def _pages(blocks, boxes) -> str:
    ps = {p for b in blocks for p in b.bboxes()} | {bx[0] for bx in boxes}
    return ",".join(map(str,sorted(ps)))

def rows_from_result(result) -> list[Row]:
    """Turn a worker.CompareResult into review rows (screenshots stored relative to the session)."""
    rows = []
    for c in result.changes:
        old_png, new_png = result.shots.get(c.no, (None, None))
        rel = lambda p: str(Path(p).resolve().relative_to(Path(result.out_dir).resolve())) if p else None
        rows.append(Row(no=c.no, kind=c.kind, heading=c.heading, details=list(c.details),
                        old_png=rel(old_png), new_png=rel(new_png),
                        old_pages=_pages(c.old_blocks, c.old_boxes + c.old_anchor),
                        new_pages=_pages(c.new_blocks, c.new_boxes + c.new_markers + c.new_anchor),
                        origin_ids=[c.no], orig_kind=c.kind, orig_heading=c.heading,
                        orig_details=list(c.details)))
    return rows

# ------------------------------------------------------------------ session
class Session:
    EDITABLE = {"status": "status", "kind": "type", "heading": "heading", "details": "description",
                "comment": None, "reject_reason": None}

    def __init__(self, folder: Path, data: dict):
        self.folder = Path(folder)
        self.data = data
        self.rows: list[Row] = [Row(**r) for r in data.pop("rows", [])]
        self.undo_stack: list = data.pop("undo", [])
        self.redo_stack: list = data.pop("redo", [])

    # ---------------------------------------------------------------- create / open / save
    @classmethod
    def create(cls, name: str, mode: str, old_path, new_path, sessions_root=None) -> "Session":
        root = Path(sessions_root or ROOT / "output" / "sessions")
        sid = time.strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]
        folder = root / sid
        folder.mkdir(parents=True, exist_ok=True)
        now = time.time()
        data = {"id": sid, "name": name, "mode": mode, "created": now, "updated": now,
                "old_file": file_info(old_path), "new_file": file_info(new_path),
                "engine": None, "missed_check_done": False, "current": None,
                "header_info": {}, "review_seconds": 0.0}
        return cls(folder, data)

    @classmethod
    def open(cls, folder) -> "Session":
        folder = Path(folder)
        data = json.loads((folder / "session.json").read_text(encoding="utf-8"))
        return cls(folder, data)

    def save(self) -> None:
        """Auto-save: write to a temp file, then replace (never leaves a half-written file)."""
        self.data["updated"] = time.time()
        payload = dict(self.data, rows=[asdict(r) for r in self.rows],
                       undo=self.undo_stack[-MAX_UNDO:], redo=self.redo_stack[-MAX_UNDO:])
        tmp = self.folder / "session.json.tmp"
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.folder / "session.json")

    def set_result(self, result, engine: dict) -> None:
        """Store a finished comparison (rows start Pending) and save."""
        self.rows = rows_from_result(result)
        self.data["engine"] = engine
        self.data["current"] = self.rows[0].no if self.rows else None
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.save()

    # ---------------------------------------------------------------- info
    @property
    def id(self) -> str:
        return self.data["id"]

    @property
    def name(self) -> str:
        return self.data["name"]

    def row(self, no: int) -> Row:
        return next(r for r in self.rows if r.no == no)

    def picture(self, rel: str | None) -> Path | None:
        return self.folder / rel if rel else None

    def counts(self) -> dict:
        out = {s: 0 for s in STATUSES}
        for r in self.rows:
            out[r.status] += 1
        return out

    def reviewed(self) -> int:
        return sum(1 for r in self.rows if r.status in ("Approved", "Rejected"))

    def approved(self) -> list[Row]:
        return [r for r in self.rows if r.status == "Approved"]

    def files_changed(self) -> list[str]:
        """Linked spec files that are missing or were changed since the comparison."""
        out = []
        for key in ("old_file", "new_file"):
            info = self.data[key]
            p = Path(info["path"])
            if not p.exists():
                out.append(f"{p.name} is missing")
            elif p.stat().st_size != info["size"] or abs(p.stat().st_mtime - info["mtime"]) > 1:
                out.append(f"{p.name} was changed")
        return out

    # ---------------------------------------------------------------- edits with undo
    def set(self, nos, field_name:str, value) -> int:
        """Set one field on one or more rows (one undo step). Returns how many rows changed."""
        if field_name not in self.EDITABLE:
            raise ValueError(f"not editable: {field_name}")
        if field_name == "status" and value not in STATUSES:
            raise ValueError(f"unknown status: {value}")
        if field_name == "kind" and value not in KINDS:
            raise ValueError(f"unknown type: {value}")
        step = []
        for no in ([nos] if isinstance(nos, int) else nos):
            r = self.row(no)
            old = getattr(r, field_name)
            if old == value:
                continue
            step.append([no, field_name, old, value])
            self._apply(r, field_name, value)
        if step:
            self.undo_stack.append(step)
            self.redo_stack.clear()
            self.save()
        return len(step)

    def _apply(self, r: Row, field_name: str, value) -> None:
        setattr(r, field_name, list(value) if isinstance(value, list) else value)
        mark = self.EDITABLE[field_name]
        if mark:
            original = {"kind": r.orig_kind, "heading": r.orig_heading, "details": r.orig_details}.get(field_name)
            if mark != "status":
                if value != original and mark not in r.edits:
                    r.edits.append(mark)
                elif value == original and mark in r.edits:
                    r.edits.remove(mark)

    def undo(self) -> list[int]:
        """Undo the last step. Returns the row numbers it touched."""
        if not self.undo_stack:
            return []
        step = self.undo_stack.pop()
        for no, f, old, _new in reversed(step):
            self._apply(self.row(no), f, old)
        self.redo_stack.append(step)
        self.save()
        return [s[0] for s in step]

    def redo(self) -> list[int]:
        if not self.redo_stack:
            return []
        step = self.redo_stack.pop()
        for no, f, _old, new in step:
            self._apply(self.row(no), f, new)
        self.undo_stack.append(step)
        self.save()
        return [s[0] for s in step]

    def set_current(self, no: int | None) -> None:
        """Remember where the reviewer is (shown as 'at change #N'); not an undo step."""
        self.data["current"] = no
        self.save()

def list_sessions(sessions_root=None) -> list[dict]:
    """All sessions, newest first, with the numbers the main page needs."""
    root = Path(sessions_root or ROOT / "output" / "sessions")
    out = []
    for f in root.glob("*/session.json"):
        try:
            d = json.loads(f.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        rows = d.get("rows", [])
        status = [r.get("status", "Pending") for r in rows]
        out.append({"folder": f.parent, "id": d.get("id"), "name": d.get("name"), "mode": d.get("mode"),
                    "updated": d.get("updated", 0), "total": len(rows),
                    "reviewed": sum(1 for s in status if s in ("Approved", "Rejected")),
                    "pending": status.count("Pending"), "followup": status.count("Follow-up"),
                    "current": d.get("current"),
                    "old_name": Path(d.get("old_file", {}).get("path", "")).name,
                    "new_name": Path(d.get("new_file", {}).get("path", "")).name})
    return sorted(out, key=lambda s: s["updated"], reverse=True)