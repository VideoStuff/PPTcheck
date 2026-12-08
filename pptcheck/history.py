"""Scan history for Deck Diff.

Every successful scan stores a snapshot (see diff.snapshot: slide text,
fingerprints, video and font lists; never the presentation itself) in a
folder on this computer. When a deck is scanned, PPTcheck looks for the most
recent earlier scan of the same deck and reports what changed since then.

"The same deck" means any of:
  * the same file location,
  * the same name once version words are removed
    ("Keynote v2_FINAL_actualFINAL.pptx" ~ "Keynote.pptx"),
  * or many of the same slides (a renamed copy).

Nothing here uses the network. The folder can be emptied from the app
("Forget scan history").
"""
from __future__ import annotations

import datetime as _dt
import json
import os
import sys
import threading
import uuid

from .diff import diff_snapshots, overlap, slide_keys

INDEX_FILE = "index.json"
SETTINGS_FILE = "settings.json"
MAX_ENTRIES = 1000          # oldest snapshots are deleted after this
MAX_PER_PATH = 15           # versions kept for one file location


def default_folder() -> str:
    override = os.environ.get("PPTCHECK_HISTORY_DIR")
    if override:
        return override
    if sys.platform.startswith("win"):
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser(r"~\AppData\Local")
        return os.path.join(base, "PPTcheck", "Scan history")
    if sys.platform == "darwin":
        return os.path.expanduser("~/Library/Application Support/PPTcheck/Scan history")
    base = os.environ.get("XDG_DATA_HOME") or os.path.expanduser("~/.local/share")
    return os.path.join(base, "pptcheck", "scan-history")


def _norm(path: str | None) -> str | None:
    return os.path.normcase(os.path.abspath(path)) if path else None


class History:
    def __init__(self, folder: str | None = None):
        self.folder = folder or default_folder()
        self._lock = threading.RLock()
        self._index: list[dict] | None = None

    # -- storage -----------------------------------------------------------------
    def _file(self, name: str) -> str:
        return os.path.join(self.folder, name)

    def _load_index(self) -> list[dict]:
        if self._index is None:
            try:
                with open(self._file(INDEX_FILE), encoding="utf-8") as fh:
                    data = json.load(fh)
                self._index = [e for e in data.get("entries", []) if isinstance(e, dict) and e.get("id")]
            except (OSError, ValueError):
                self._index = []
        return self._index

    def _save_index(self) -> None:
        os.makedirs(self.folder, exist_ok=True)
        tmp = self._file(INDEX_FILE + ".tmp")
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump({"version": 1, "entries": self._index or []}, fh)
        os.replace(tmp, self._file(INDEX_FILE))

    def load(self, entry_id: str) -> dict | None:
        if not entry_id or not all(c.isalnum() or c == "-" for c in entry_id):
            return None
        try:
            with open(self._file(entry_id + ".json"), encoding="utf-8") as fh:
                snap = json.load(fh)
            snap["id"] = entry_id
            return snap
        except (OSError, ValueError):
            return None

    # -- settings ----------------------------------------------------------------
    def enabled(self) -> bool:
        try:
            with open(self._file(SETTINGS_FILE), encoding="utf-8") as fh:
                return bool(json.load(fh).get("enabled", True))
        except (OSError, ValueError):
            return True

    def set_enabled(self, on: bool) -> None:
        os.makedirs(self.folder, exist_ok=True)
        with open(self._file(SETTINGS_FILE), "w", encoding="utf-8") as fh:
            json.dump({"enabled": bool(on)}, fh)

    def info(self) -> dict:
        with self._lock:
            return {"enabled": self.enabled(), "folder": self.folder, "count": len(self._load_index())}

    def clear(self) -> int:
        """Delete every stored snapshot. Returns how many were deleted."""
        with self._lock:
            entries = self._load_index()
            n = len(entries)
            for e in entries:
                try:
                    os.remove(self._file(e["id"] + ".json"))
                except OSError:
                    pass
            self._index = []
            if os.path.isdir(self.folder):
                self._save_index()
            return n

    # -- finding earlier versions -----------------------------------------------------
    @staticmethod
    def _entry(snap: dict, entry_id: str) -> dict:
        contents, titles = slide_keys(snap)
        return {
            "id": entry_id,
            "file_name": snap.get("file_name"),
            "path": snap.get("path"),
            "family": snap.get("family"),
            "content_id": snap.get("content_id"),
            "scanned_at": snap.get("scanned_at"),
            "last_seen": snap.get("scanned_at"),
            "slide_count": snap.get("slide_count"),
            "slide_contents": sorted(contents),
            "titles": sorted(titles)[:400],
        }

    def related(self, snap: dict) -> list[dict]:
        """Earlier scans of the same deck, most recently seen first."""
        path = _norm(snap.get("path"))
        family = snap.get("family")
        contents, titles = slide_keys(snap)
        found = []
        for e in self._load_index():
            same_path = path and _norm(e.get("path")) == path
            same_family = bool(family) and e.get("family") == family
            slides_alike = overlap(contents, set(e.get("slide_contents") or [])) >= 0.5
            titles_alike = (min(len(titles), len(e.get("titles") or [])) >= 3
                            and overlap(titles, set(e.get("titles") or [])) >= 0.6)
            if same_path or same_family or slides_alike or titles_alike or e.get("content_id") == snap.get("content_id"):
                found.append(e)
        found.sort(key=lambda e: e.get("last_seen") or "", reverse=True)
        return found

    def versions(self, snap: dict) -> list[dict]:
        """Earlier versions for the "Compare with" menu (no duplicates of the same content)."""
        with self._lock:
            out, seen = [], {snap.get("content_id")}
            for e in self.related(snap):
                if e.get("content_id") in seen:
                    continue
                seen.add(e.get("content_id"))
                out.append({k: e.get(k) for k in ("id", "file_name", "path", "scanned_at", "last_seen", "slide_count")})
            return out

    def compare_with(self, entry_id: str, snap: dict) -> dict | None:
        old = self.load(entry_id)
        return diff_snapshots(old, snap) if old else None

    # -- the main step: compare with the last scan, then remember this one -------------
    def compare_and_record(self, snap: dict, record: bool = True) -> dict:
        """Returns {"baseline": entry|None, "diff": diff|None, "first_scan": bool, ...}."""
        snap = dict(snap, scanned_at=_dt.datetime.now().isoformat(timespec="microseconds"))
        with self._lock:
            related = self.related(snap)
            same = next((e for e in related if e.get("content_id") == snap.get("content_id")), None)
            latest = related[0] if related else None
            result: dict = {"first_scan": latest is None, "diff": None, "baseline": None,
                            "matches_earlier": None}
            if latest is not None:
                if latest.get("content_id") == snap.get("content_id"):
                    # Same content as the last scan: nothing changed.
                    old = self.load(latest["id"]) or {}
                    old.setdefault("file_name", latest.get("file_name"))
                    old["scanned_at"] = latest.get("last_seen")
                    result["diff"] = diff_snapshots(old, snap) if old.get("slides") is not None else None
                else:
                    old = self.load(latest["id"])
                    if old:
                        old["scanned_at"] = latest.get("last_seen")
                        result["diff"] = diff_snapshots(old, snap)
                    if same:
                        result["matches_earlier"] = {"file_name": same.get("file_name"),
                                                     "scanned_at": same.get("last_seen")}
                result["baseline"] = {k: latest.get(k) for k in ("id", "file_name", "path", "last_seen")}
            if record:
                self._record(snap, same)
            return result

    def _record(self, snap: dict, same: dict | None) -> None:
        index = self._load_index()
        try:
            if same is not None:
                # Already have this exact content: just note when and where it was seen.
                same["last_seen"] = snap.get("scanned_at")
                same["path"] = snap.get("path") or same.get("path")
                same["file_name"] = snap.get("file_name") or same.get("file_name")
                index.remove(same)
                index.append(same)
            else:
                entry_id = uuid.uuid4().hex
                os.makedirs(self.folder, exist_ok=True)
                with open(self._file(entry_id + ".json"), "w", encoding="utf-8") as fh:
                    json.dump(snap, fh)
                index.append(self._entry(snap, entry_id))
            self._prune(index)
            self._save_index()
        except OSError:
            pass  # history is a convenience; never break a scan because of it

    def _prune(self, index: list[dict]) -> None:
        drop: list[dict] = []
        by_path: dict[str, list[dict]] = {}
        for e in index:
            if e.get("path"):
                by_path.setdefault(_norm(e["path"]), []).append(e)
        for entries in by_path.values():
            if len(entries) > MAX_PER_PATH:
                entries.sort(key=lambda e: e.get("last_seen") or "")
                drop += entries[:len(entries) - MAX_PER_PATH]
        rest = [e for e in index if e not in drop]
        if len(rest) > MAX_ENTRIES:
            rest.sort(key=lambda e: e.get("last_seen") or "")
            drop += rest[:len(rest) - MAX_ENTRIES]
        for e in drop:
            if e in index:
                index.remove(e)
            try:
                os.remove(self._file(e["id"] + ".json"))
            except OSError:
                pass
