"""Deck Diff tests. Run with:  python -m pytest tests"""
import os
import shutil
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from make_sample import build_revision  # noqa: E402
from pptcheck.analyzer import analyze_pptx  # noqa: E402
from pptcheck.diff import diff_reports, family_key, format_text, snapshot  # noqa: E402
from pptcheck.history import History  # noqa: E402

FIXTURE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures", "sample_deck.pptx")


@pytest.fixture(scope="module")
def decks(tmp_path_factory):
    folder = tmp_path_factory.mktemp("versions")
    v1 = str(folder / "sample_deck.pptx")
    shutil.copy(FIXTURE, v1)
    v2 = build_revision(v1, str(folder))
    return v1, v2, analyze_pptx(v1), analyze_pptx(v2)


def test_family_key():
    assert family_key("Keynote v2_FINAL_actualFINAL.pptx") == "keynote"
    assert family_key("Keynote (1).pptx") == family_key("keynote_2026-12-08_rev3.pptx") == "keynote"
    assert family_key("Session 1.pptx") != family_key("Session 2.pptx")


def test_same_file_has_no_changes(decks):
    _, _, r1, _ = decks
    d = diff_reports(r1, analyze_pptx(FIXTURE))
    assert d["status"] == "identical" and not d["slides"] and not d["videos"] and not d["fonts"]
    assert d["counts"]["slides_unchanged"] == 4


def test_revision_diff(decks):
    _, _, r1, r2 = decks
    d = diff_reports(r1, r2)
    assert d["status"] == "changed"
    by_status = {}
    for s in d["slides"]:
        by_status.setdefault(s["status"], []).append(s)
    changed = {s["new_number"]: s for s in by_status["changed"]}
    # slide 1: text edit shown as old -> new paragraph
    assert changed[1]["changes"] == ["Text"]
    assert changed[1]["text"] == [{"old": "Join the poll at https://www.menti.com/abc",
                                   "new": "Join the poll at https://www.menti.com/xyz"}]
    # slide 2: only the video changed
    assert changed[2]["changes"] == ["Video / audio"]
    assert "Text" in changed[3]["changes"] and changed[3]["text"][0]["new"] == "Brand font"
    assert [s["old_number"] for s in by_status["removed"]] == [4]
    assert [s["title"] for s in by_status["added"]] == ["Q&A"]
    assert "moved" not in by_status
    # Removed slide 4 is listed before the new last slide.
    assert [s["status"] for s in d["slides"]][-2:] == ["removed", "added"]

    (video,) = d["videos"]
    assert video["status"] == "replaced" and video["new_slides"] == [2]
    (font,) = d["fonts"]
    assert font["name"] == "Proxima Nova" and font["status"] == "added" and font["needs_install"]
    attention = " ".join(d["attention"])
    assert "Video replaced" in attention and "Proxima Nova" in attention
    if video["details"] and any("aac" in x for x in video["details"]):   # measured by MediaInfo/ffprobe
        assert "no sound track" in attention
    text = format_text(d)
    assert "menti.com/xyz" in text and "Slide (was 4)" in text


def test_moved_slide(decks, tmp_path):
    from pptx import Presentation
    p = Presentation(FIXTURE)
    ids = p.slides._sldIdLst
    first = ids[0]
    ids.remove(first)
    ids.insert(2, first)          # slide 1 now third
    out = str(tmp_path / "moved.pptx")
    p.save(out)
    d = diff_reports(decks[2], analyze_pptx(out))
    moved = [s for s in d["slides"] if s.get("moved")]
    assert [(s["old_number"], s["new_number"]) for s in moved] == [(1, 3)]
    assert all(s["status"] == "moved" for s in d["slides"])  # nothing else changed


def test_history_finds_last_scan(decks, tmp_path):
    v1, v2, r1, r2 = decks
    h = History(str(tmp_path / "hist"))
    first = h.compare_and_record(snapshot(r1, v1))
    assert first["first_scan"] and first["diff"] is None

    again = h.compare_and_record(snapshot(r1, v1))
    assert again["diff"]["status"] == "identical"

    # The new version has a different name and location: found by its slides.
    elsewhere = tmp_path / "USB stick"
    elsewhere.mkdir()
    moved_v2 = str(elsewhere / "v2_FINAL_actualFINAL.pptx")
    shutil.copy(v2, moved_v2)
    r2b = analyze_pptx(moved_v2)
    res = h.compare_and_record(snapshot(r2b, moved_v2))
    assert not res["first_scan"] and res["baseline"]["file_name"] == "sample_deck.pptx"
    assert res["diff"]["counts"]["slides_changed"] == 3

    # Reverted to the original: compared with v2 (the last scan), and noted as matching v1.
    back = h.compare_and_record(snapshot(r1, v1))
    assert back["baseline"]["file_name"] == "v2_FINAL_actualFINAL.pptx"
    assert back["matches_earlier"]["file_name"] == "sample_deck.pptx"

    versions = h.versions(snapshot(r2b, moved_v2))
    assert [v["file_name"] for v in versions] == ["sample_deck.pptx"]
    assert h.compare_with(versions[0]["id"], snapshot(r2b, moved_v2))["counts"]["slides_added"] == 1

    # Unrelated deck is a first scan.
    other = analyze_pptx(build_unrelated(tmp_path))
    assert h.compare_and_record(snapshot(other, str(tmp_path / "other.pptx")))["first_scan"]

    assert h.info()["count"] == 3
    assert h.clear() == 3 and h.info()["count"] == 0


def build_unrelated(tmp_path):
    from pptx import Presentation
    p = Presentation()
    for title in ("Budget", "Hiring", "Roadmap"):
        p.slides.add_slide(p.slide_layouts[1]).shapes.title.text = title
    out = str(tmp_path / "Board update.pptx")
    p.save(out)
    return out


def test_app_attaches_deck_diff(decks, tmp_path):
    """What the app window gets: each analysis carries its Deck Diff result."""
    from pptcheck.desktop import Api
    from pptcheck.report_pdf import build_pdf, changes_label
    v1, v2, _, _ = decks
    api = Api(history_dir=str(tmp_path / "hist"))
    first = api.analyze(v1)
    assert first["deck_diff"]["first_scan"] and changes_label(first) == "First scan"
    second = api.analyze(v2)
    assert second["deck_diff"]["diff"]["counts"]["slides_added"] == 1
    assert changes_label(second).startswith("3 slides changed")
    assert api.history_info()["count"] == 2
    assert [v["file_name"] for v in api.history_versions(second, v2)] == ["sample_deck.pptx"]
    assert api.compare_reports(first, second)["counts"]["slides_removed"] == 1
    pdf = build_pdf([first, second], str(tmp_path / "diff.pdf"))
    assert open(pdf, "rb").read(5) == b"%PDF-"

    api.set_history_enabled(False)
    assert api.analyze(v1)["deck_diff"] == {"disabled": True}
    api.set_history_enabled(True)
    assert api.clear_history()["deleted"] == 2
