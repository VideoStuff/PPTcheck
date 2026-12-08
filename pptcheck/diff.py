"""Deck Diff: what changed between two versions of a presentation.

Works on "snapshots": a compact summary of an analysis report (slide text,
the per-slide fingerprints from analyzer.py, videos and fonts). A snapshot
never contains the presentation itself, so it is small enough to keep as scan
history (see history.py).

How slides are paired up between the old and new version:
  1. PowerPoint's own slide ID, which survives edits, moves and "Save As",
     but only when the two files clearly come from the same original
     (otherwise IDs like 256, 257... would pair up unrelated slides).
  2. Identical content (a slide that was copied into a new file).
  3. Similar text / pictures / title (a slide that was edited after copying).
Anything left over was added (new version only) or removed (old version only).
Slides whose order changed relative to the others are marked as moved.
"""
from __future__ import annotations

import datetime as _dt
import os
import re
from difflib import SequenceMatcher

SNAPSHOT_VERSION = 1

# Words that people add to file names when they make a new version. They are
# removed to find the "family" of a file: "Keynote v2_FINAL_actualFINAL.pptx"
# and "Keynote (1).pptx" both belong to "keynote".
_VERSION_WORDS = (
    r"v\d+(\.\d+)*|ver\d*|version\d*|rev\d*|r\d+|final+|actual|actually|real|really|latest|newest|new|"
    r"updated?|revised?|edit(ed)?|changes?|fixed|approved|use ?this( ?one)?|copy|draft|wip|"
    r"clean|master|old|backup|do ?not ?use|dnu|\d{4}[-_.]?\d{2}[-_.]?\d{2}|\d{1,2}[-_.]\d{1,2}([-_.]\d{2,4})?"
)
_VERSION_RE = re.compile(rf"(?<![a-z0-9])({_VERSION_WORDS})(?![a-z])", re.I)

CHANGE_LABELS = {
    "text": "Text",
    "images": "Pictures",
    "media": "Video / audio",
    "graphics": "Charts / SmartArt / objects",
    "transition": "Transition",
    "animation": "Animations",
    "notes": "Speaker notes",
    "hidden": "Hidden / shown",
    "layout": "Layout",
    "design": "Formatting / position",
}
# Compared in this order; "design" last because it only means something when
# nothing more specific explains the change.
_PARTS = ["text", "images", "media", "graphics", "transition", "animation", "notes", "hidden", "layout", "design"]


# --------------------------------------------------------------------------- #
# Snapshots
# --------------------------------------------------------------------------- #

def family_key(file_name: str) -> str:
    """Name with version words, copy numbers and punctuation removed."""
    base = os.path.splitext(os.path.basename(file_name.replace("\\", "/")))[0]
    base = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base).lower()      # "actualFINAL" -> "actual final"
    base = re.sub(r"\(\d+\)|\[\d+\]|-\s*copy(\s*\(\d+\))?", " ", base)
    for _ in range(3):  # "v2 final final" needs several passes
        base = _VERSION_RE.sub(" ", base)
        base = re.sub(r"[_\-.+]+", " ", base)
    return re.sub(r"\s+", " ", base).strip()


def snapshot(report: dict, path: str | None = None) -> dict | None:
    """The parts of an analysis report that Deck Diff needs. None for failed reports."""
    if not report or report.get("error") or "content_id" not in report:
        return None
    return {
        "snapshot_version": SNAPSHOT_VERSION,
        "file_name": report.get("file_name"),
        "path": os.path.abspath(path) if path else None,
        "family": family_key(report.get("file_name") or ""),
        "content_id": report.get("content_id"),
        "scanned_at": report.get("analyzed_at") or _dt.datetime.now().isoformat(timespec="seconds"),
        "file_size_bytes": report.get("file_size_bytes"),
        "slide_size": (report.get("slide_size") or {}).get("text"),
        "slide_count": report.get("slide_count"),
        "addins": list((report.get("summary") or {}).get("addins") or []),
        "slides": [{
            "number": s.get("number"),
            "slide_id": s.get("slide_id"),
            "title": s.get("title"),
            "hidden": s.get("hidden"),
            "text": s.get("text") or [],
            "transition": s.get("transition"),
            "animation_count": s.get("animation_count"),
            "fingerprint": s.get("fingerprint") or {},
        } for s in report.get("slides") or []],
        "videos": [{
            "file": v.get("file"), "name": v.get("name"), "slides": v.get("slides") or [],
            "content_id": v.get("content_id"), "source": v.get("source"),
            "size_mb": v.get("size_mb"), "duration": v.get("duration"),
            "resolution": v.get("resolution"), "fps": v.get("fps"), "codec": v.get("codec"),
            "audio_codec": v.get("audio_codec"),
        } for v in report.get("videos") or []],
        "fonts": [{
            "name": f.get("name"), "needs_install": bool(f.get("needs_install")),
            "embedded": bool(f.get("embedded")), "status_label": f.get("status_label"),
            "slides": f.get("slides") or [],
        } for f in report.get("fonts") or []],
    }


def slide_keys(snap: dict) -> tuple[set[str], set[str]]:
    """(slide content fingerprints, slide titles) used to recognise related decks."""
    contents = {s["fingerprint"].get("content") for s in snap.get("slides") or [] if s.get("fingerprint")}
    titles = {(s.get("title") or "").strip().lower() for s in snap.get("slides") or []}
    return {c for c in contents if c}, {t for t in titles if t}


def overlap(a: set, b: set) -> float:
    """Share of the smaller set that is also in the other one (0..1)."""
    return len(a & b) / min(len(a), len(b)) if a and b else 0.0


# --------------------------------------------------------------------------- #
# Slide matching
# --------------------------------------------------------------------------- #

def _features(s: dict) -> dict:
    """Pre-computed bits of a slide used to measure how alike two slides are."""
    fp = s.get("fingerprint") or {}
    words: dict[str, int] = {}
    for w in re.findall(r"\w+", " ".join(s.get("text") or []).lower()):
        words[w] = words.get(w, 0) + 1
    return {"content": fp.get("content"), "design": fp.get("design"), "words": words,
            "n_words": sum(words.values()),
            "pictures": set(fp.get("images") or []) | set(fp.get("media") or []),
            "title": (s.get("title") or "").strip().lower()}


def _similarity(a: dict, b: dict) -> float:
    """0..1, from shared words (fast, so big decks compare instantly), pictures and title."""
    if a["content"] and a["content"] == b["content"]:
        return 1.0
    if a["n_words"] or b["n_words"]:
        shared = sum(min(n, b["words"].get(w, 0)) for w, n in a["words"].items())
        text_sim = 2 * shared / (a["n_words"] + b["n_words"])
    else:
        text_sim = 1.0 if a["design"] == b["design"] else 0.0
    pa, pb = a["pictures"], b["pictures"]
    pic_sim = len(pa & pb) / len(pa | pb) if (pa or pb) else text_sim
    title_same = 1.0 if a["title"] == b["title"] else 0.0
    return 0.6 * text_sim + 0.25 * pic_sim + 0.15 * title_same


def match_slides(old: list[dict], new: list[dict]) -> dict[int, int]:
    """Pair old and new slides. Returns {new index: old index}."""
    pairs: dict[int, int] = {}
    used_old: set[int] = set()
    fo, fn = [_features(s) for s in old], [_features(s) for s in new]

    # 1. PowerPoint slide IDs, trusted only if most ID-pairs really look alike
    #    (same original file), and then only for slides that still resemble each
    #    other: an ID freed by deleting a slide can be given to a brand-new one.
    old_by_id = {s.get("slide_id"): i for i, s in enumerate(old) if s.get("slide_id")}
    id_pairs = {j: old_by_id[s["slide_id"]] for j, s in enumerate(new) if s.get("slide_id") in old_by_id}
    if id_pairs:
        scores = {j: _similarity(fo[i], fn[j]) for j, i in id_pairs.items()}
        if sum(1 for v in scores.values() if v >= 0.5) >= max(1, len(id_pairs) * 0.5):
            for j, i in id_pairs.items():
                if scores[j] >= 0.3:
                    pairs[j] = i
                    used_old.add(i)

    # 2. Identical content.
    by_content: dict[str, list[int]] = {}
    for i, f in enumerate(fo):
        if i not in used_old and f["content"]:
            by_content.setdefault(f["content"], []).append(i)
    for j, f in enumerate(fn):
        if j in pairs:
            continue
        candidates = by_content.get(f["content"], [])
        if candidates:
            i = candidates.pop(0)
            pairs[j] = i
            used_old.add(i)

    # 3. Most similar remaining slides (best pairs first).
    rest_old = [i for i in range(len(old)) if i not in used_old]
    rest_new = [j for j in range(len(new)) if j not in pairs]
    if rest_old and rest_new and len(rest_old) * len(rest_new) <= 250_000:
        scored = []
        for j in rest_new:
            for i in rest_old:
                score = _similarity(fo[i], fn[j])
                if score >= 0.5:
                    # prefer nearby positions when scores tie
                    scored.append((score, -abs(i - j), j, i))
        for score, _dist, j, i in sorted(scored, reverse=True):
            if j not in pairs and i not in used_old:
                pairs[j] = i
                used_old.add(i)
    return pairs


def _in_order(pairs: dict[int, int]) -> set[int]:
    """New indexes of the matched slides that kept their relative order
    (longest increasing run of old positions). The others were moved."""
    items = sorted(pairs.items())
    olds = [i for _, i in items]
    if not olds:
        return set()
    # Patience-style longest increasing subsequence, O(n log n).
    import bisect
    tails: list[int] = []
    tails_idx: list[int] = []
    prev = [-1] * len(olds)
    for k, v in enumerate(olds):
        pos = bisect.bisect_left(tails, v)
        if pos == len(tails):
            tails.append(v)
            tails_idx.append(k)
        else:
            tails[pos] = v
            tails_idx[pos] = k
        prev[k] = tails_idx[pos - 1] if pos else -1
    keep = set()
    k = tails_idx[-1] if tails_idx else -1
    while k >= 0:
        keep.add(items[k][0])
        k = prev[k]
    return keep


def _text_changes(old: list[str], new: list[str], limit: int = 8) -> list[dict]:
    """Paragraph-level changes: [{"old": text|None, "new": text|None}]."""
    out: list[dict] = []
    for tag, i1, i2, j1, j2 in SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        a, b = old[i1:i2], new[j1:j2]
        for k in range(max(len(a), len(b))):
            out.append({"old": a[k] if k < len(a) else None, "new": b[k] if k < len(b) else None})
    if len(out) > limit:
        more = len(out) - limit
        out = out[:limit] + [{"more": more}]
    return out


def _slide_changes(o: dict, n: dict) -> tuple[list[str], list[str]]:
    """(change keys, human-readable details) for a matched slide pair."""
    fo, fn = o.get("fingerprint") or {}, n.get("fingerprint") or {}
    keys, details = [], []
    for part in _PARTS:
        if fo.get(part) != fn.get(part):
            keys.append(part)
    if "design" in keys and len(keys) > 1:
        # Text/picture/etc. changes always change the slide's layout XML a bit too.
        keys.remove("design")
    if "images" in keys:
        a, b = fo.get("images") or [], fn.get("images") or []
        added = len([x for x in b if x not in a])
        removed = len([x for x in a if x not in b])
        bits = [f"{added} added" if added else "", f"{removed} removed" if removed else ""]
        details.append("Pictures: " + (", ".join(x for x in bits if x) or "replaced"))
    if "media" in keys:
        a, b = fo.get("media") or [], fn.get("media") or []
        details.append("Video / audio added" if len(b) > len(a) else "Video / audio removed" if len(b) < len(a)
                       else "Video / audio file swapped (see Videos)")
    if "transition" in keys:
        details.append(f"Transition: {o.get('transition') or 'none'} → {n.get('transition') or 'none'}"
                       if o.get("transition") != n.get("transition") else "Transition settings changed")
    if "animation" in keys:
        oc, nc = o.get("animation_count") or 0, n.get("animation_count") or 0
        details.append(f"Animations: {oc} → {nc} effects" if oc != nc else "Animation order or timing changed")
    if "hidden" in keys:
        details.append("Now hidden (won't show in the slide show)" if n.get("hidden") else "No longer hidden")
    if "layout" in keys:
        details.append(f"Layout: {fo.get('layout') or '?'} → {fn.get('layout') or '?'}")
    return keys, details


# --------------------------------------------------------------------------- #
# The diff
# --------------------------------------------------------------------------- #

def _video_label(v: dict) -> str:
    return v.get("name") or v.get("file") or "video"


def _video_details(o: dict, n: dict) -> list[str]:
    out = []
    for key, label in (("duration", "Length"), ("resolution", "Resolution"), ("fps", "FPS"),
                       ("codec", "Codec"), ("size_mb", "Size (MB)"), ("source", "Source")):
        if o.get(key) != n.get(key) and (o.get(key) or n.get(key)):
            out.append(f"{label}: {o.get(key) if o.get(key) is not None else '—'} → "
                       f"{n.get(key) if n.get(key) is not None else '—'}")
    return out


def _diff_videos(old: list[dict], new: list[dict], old_to_new_slide: dict[int, int]) -> list[dict]:
    out: list[dict] = []
    mapped = lambda slides: sorted({old_to_new_slide.get(s) for s in slides if old_to_new_slide.get(s)})  # noqa: E731
    rest_old = list(range(len(old)))
    rest_new = []
    for j, v in enumerate(new):
        hit = next((i for i in rest_old if v.get("content_id") and old[i].get("content_id") == v.get("content_id")), None)
        if hit is None:
            rest_new.append(j)
            continue
        rest_old.remove(hit)
        o = old[hit]
        details = _video_details(o, v)
        if v.get("source") != o.get("source"):
            out.append({"status": "changed", "name": _video_label(v), "file": v.get("file"),
                        "old_slides": o["slides"], "new_slides": v["slides"], "details": details})
        elif mapped(o["slides"]) != sorted(v["slides"]):
            out.append({"status": "moved", "name": _video_label(v), "file": v.get("file"),
                        "old_slides": o["slides"], "new_slides": v["slides"],
                        "details": [f"Now on slide(s) {', '.join(map(str, v['slides']))}"]})
    # Unmatched: a different file in the same place (same slide or shape name) was replaced.
    for j in list(rest_new):
        v = new[j]
        hit = next((i for i in rest_old if set(mapped(old[i]["slides"])) & set(v["slides"])
                    or (old[i].get("name") and old[i].get("name") == v.get("name"))), None)
        if hit is None:
            continue
        rest_old.remove(hit)
        rest_new.remove(j)
        o = old[hit]
        details = ([f"File: {o.get('file')} → {v.get('file')}"] if o.get("file") != v.get("file") else
                   ["Same file name, different video content"]) + _video_details(o, v)
        out.append({"status": "replaced", "name": _video_label(v), "file": v.get("file"),
                    "old_slides": o["slides"], "new_slides": v["slides"], "details": details,
                    "lost_sound": bool(o.get("audio_codec")) and not v.get("audio_codec") and bool(v.get("codec"))})
    for j in rest_new:
        v = new[j]
        out.append({"status": "added", "name": _video_label(v), "file": v.get("file"), "old_slides": [],
                    "new_slides": v["slides"],
                    "details": [x for x in (v.get("duration"), v.get("resolution"),
                                            f"{v['size_mb']} MB" if v.get("size_mb") is not None else None,
                                            v.get("source")) if x]})
    for i in rest_old:
        o = old[i]
        out.append({"status": "removed", "name": _video_label(o), "file": o.get("file"),
                    "old_slides": o["slides"], "new_slides": [], "details": []})
    return out


def _diff_fonts(old: list[dict], new: list[dict]) -> list[dict]:
    out = []
    o_by = {f["name"].lower(): f for f in old}
    n_by = {f["name"].lower(): f for f in new}
    for key, f in n_by.items():
        o = o_by.get(key)
        if o is None:
            out.append({"status": "added", "name": f["name"], "needs_install": f["needs_install"],
                        "details": [f["status_label"] or ""] + (["Embedded in the file"] if f["embedded"] else [])})
            continue
        details = []
        if o["embedded"] != f["embedded"]:
            details.append("Now embedded in the file" if f["embedded"] else "No longer embedded in the file")
        if o["needs_install"] != f["needs_install"]:
            details.append("Now needs installing" if f["needs_install"] else "No longer needs installing")
        if details:
            out.append({"status": "changed", "name": f["name"], "needs_install": f["needs_install"], "details": details})
    for key, o in o_by.items():
        if key not in n_by:
            out.append({"status": "removed", "name": o["name"], "needs_install": False, "details": []})
    return out


def _plural(n: int, word: str) -> str:
    return f"{n} {word}{'' if n == 1 else 's'}"


def diff_snapshots(old: dict, new: dict) -> dict:
    """Everything that changed from `old` to `new` (both from snapshot())."""
    o_sl, n_sl = old.get("slides") or [], new.get("slides") or []
    pairs = match_slides(o_sl, n_sl)
    kept_order = _in_order(pairs)
    old_to_new_slide = {o_sl[i]["number"]: n_sl[j]["number"] for j, i in pairs.items()}

    slides: list[dict] = []
    sort_keys: list[float] = []
    unchanged = 0
    for j, n in enumerate(n_sl):
        if j not in pairs:
            slides.append({"status": "added", "old_number": None, "new_number": n["number"],
                           "title": n.get("title"), "changes": [], "details": [],
                           "text": _text_changes([], n.get("text") or [], limit=4)})
            sort_keys.append(j)
            continue
        o = o_sl[pairs[j]]
        keys, details = _slide_changes(o, n)
        moved = j not in kept_order
        if not keys and not moved:
            unchanged += 1
            continue
        entry = {"status": "changed" if keys else "moved", "old_number": o["number"], "new_number": n["number"],
                 "title": n.get("title") or o.get("title"), "moved": moved,
                 "changes": [CHANGE_LABELS[k] for k in keys], "details": details,
                 "text": _text_changes(o.get("text") or [], n.get("text") or []) if "text" in keys else []}
        if moved:
            entry["details"] = [f"Moved from slide {o['number']} to {n['number']}"] + entry["details"]
        slides.append(entry)
        sort_keys.append(j)
    # Removed slides go where they used to be (after the slide that came before them).
    old_pos_to_new = {i: j for j, i in pairs.items()}
    for i, o in enumerate(o_sl):
        if i in old_pos_to_new:
            continue
        before = max((old_pos_to_new[k] for k in old_pos_to_new if k < i), default=-1)
        slides.append({"status": "removed", "old_number": o["number"], "new_number": None,
                       "title": o.get("title"), "changes": [], "details": [],
                       "text": _text_changes(o.get("text") or [], [], limit=4)})
        sort_keys.append(before + 0.5 + i / 10_000)
    slides = [s for _, s in sorted(zip(sort_keys, slides), key=lambda x: x[0])]

    videos = _diff_videos(old.get("videos") or [], new.get("videos") or [], old_to_new_slide)
    fonts = _diff_fonts(old.get("fonts") or [], new.get("fonts") or [])

    deck: list[str] = []
    if old.get("slide_size") != new.get("slide_size"):
        deck.append(f"Slide size changed: {old.get('slide_size') or '?'} → {new.get('slide_size') or '?'}")
    if old.get("slide_count") != new.get("slide_count"):
        deck.append(f"Slide count: {old.get('slide_count')} → {new.get('slide_count')}")
    o_add, n_add = set(old.get("addins") or []), set(new.get("addins") or [])
    for a in sorted(n_add - o_add):
        deck.append(f"Add-in added: {a}")
    for a in sorted(o_add - n_add):
        deck.append(f"Add-in removed: {a}")
    ob, nb = old.get("file_size_bytes") or 0, new.get("file_size_bytes") or 0
    if ob and nb and abs(nb - ob) >= 1024 * 1024:
        deck.append(f"File size: {ob / 1048576:.1f} MB → {nb / 1048576:.1f} MB")

    counts = {
        "slides_changed": sum(1 for s in slides if s["status"] == "changed"),
        "slides_added": sum(1 for s in slides if s["status"] == "added"),
        "slides_removed": sum(1 for s in slides if s["status"] == "removed"),
        "slides_moved": sum(1 for s in slides if s.get("moved") or s["status"] == "moved"),
        "slides_unchanged": unchanged,
        "videos_changed": len(videos),
        "fonts_changed": len(fonts),
    }

    # Things the show crew should act on before doors.
    attention: list[str] = []
    for v in videos:
        if v["status"] in ("added", "replaced"):
            attention.append(f"Video {v['status']}: \"{v['name']}\" (slide {', '.join(map(str, v['new_slides'])) or '?'}). "
                             f"Check it plays and the playback settings.")
            if v.get("lost_sound"):
                attention.append(f"The new \"{v['name']}\" has no sound track (the previous version had sound).")
        elif v["status"] == "changed":
            attention.append(f"Video \"{v['name']}\": {'; '.join(v['details'])}")
    for f in fonts:
        if f["needs_install"] and f["status"] in ("added", "changed"):
            attention.append(f"Font \"{f['name']}\" is new to this version and needs installing on the show computer.")
    if old.get("slide_size") != new.get("slide_size"):
        attention.append("Slide size / aspect ratio changed. Check it still fits the screens.")
    for a in sorted(n_add - o_add):
        attention.append(f"New add-in: {a}. Needs internet and the add-in on the show computer.")
    for s in slides:
        if "Hidden / shown" in s.get("changes", []):
            attention.append(f"Slide {s['new_number']} " + ("is now hidden." if any("Now hidden" in d for d in s["details"])
                                                         else "is no longer hidden."))

    parts = []
    if counts["slides_changed"]:
        parts.append(f"{_plural(counts['slides_changed'], 'slide')} changed")
    if counts["slides_added"]:
        parts.append(f"{counts['slides_added']} added")
    if counts["slides_removed"]:
        parts.append(f"{counts['slides_removed']} removed")
    if counts["slides_moved"]:
        parts.append(f"{counts['slides_moved']} moved")
    if videos:
        parts.append(_plural(len(videos), "video") + " changed")
    if fonts:
        parts.append(_plural(len(fonts), "font") + " changed")
    if not parts and deck:
        parts.append("deck settings changed")
    identical = old.get("content_id") == new.get("content_id")
    if identical:
        headline = "No changes. Identical file"
    elif parts:
        headline = " · ".join(parts)
    else:
        headline = "No visible changes (file was re-saved)"

    return {
        "status": "identical" if identical else ("changed" if parts else "resaved"),
        "headline": headline,
        "old": {k: old.get(k) for k in ("file_name", "path", "scanned_at", "slide_count", "id")},
        "new": {k: new.get(k) for k in ("file_name", "path", "scanned_at", "slide_count")},
        "counts": counts,
        "attention": attention,
        "deck": deck,
        "slides": slides,
        "videos": videos,
        "fonts": fonts,
    }


def diff_reports(old_report: dict, new_report: dict) -> dict | None:
    """Compare two analysis reports directly (e.g. two files in the list)."""
    old, new = snapshot(old_report), snapshot(new_report)
    if not old or not new:
        return None
    return diff_snapshots(old, new)


def format_text(d: dict) -> str:
    """Plain-text version of a diff (command-line mode)."""
    lines = [f"Deck Diff: {d['old']['file_name']}  →  {d['new']['file_name']}", d["headline"], ""]
    if d["attention"]:
        lines.append("Check before the show:")
        lines += [f"  ! {a}" for a in d["attention"]] + [""]
    for item in d["deck"]:
        lines.append(f"  * {item}")
    if d["deck"]:
        lines.append("")
    marks = {"added": "+", "removed": "-", "changed": "~", "moved": ">"}
    for s in d["slides"]:
        num = s["new_number"] if s["new_number"] is not None else f"(was {s['old_number']})"
        what = ", ".join(s["changes"]) or s["status"]
        lines.append(f"  {marks[s['status']]} Slide {num}: {s.get('title') or '(no title)'}  [{what}]")
        for det in s["details"]:
            lines.append(f"        {det}")
        for t in s["text"]:
            if "more" in t:
                lines.append(f"        … {t['more']} more text change(s)")
                continue
            if t["old"] is not None:
                lines.append(f"        - {t['old']}")
            if t["new"] is not None:
                lines.append(f"        + {t['new']}")
    for v in d["videos"]:
        lines.append(f"  {marks.get(v['status'], '~')} Video {v['status']}: {v['name']}  {'; '.join(v['details'])}")
    for f in d["fonts"]:
        need = " (needs installing)" if f["needs_install"] else ""
        lines.append(f"  {marks.get(f['status'], '~')} Font {f['status']}: {f['name']}{need}  {'; '.join(f['details'])}")
    if d["counts"]["slides_unchanged"]:
        lines.append(f"\n  {_plural(d['counts']['slides_unchanged'], 'slide')} unchanged.")
    return "\n".join(lines)
