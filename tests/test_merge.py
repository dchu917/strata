import json
import shutil

import pytest
from docx import Document as Docx
from pptx import Presentation
from pptx.util import Inches

import strata
from strata import cli, opc

from test_strata import make_deck, make_doc


def commit(path, author, message=None):
    d = strata.open(path)
    c = d.commit(message, author=author)
    d.save()
    return c


def copies(tmp_path, make):
    mine = make(tmp_path / ("mine" + (".pptx" if make is make_deck else ".docx")))
    commit(mine, "user:alice", "Shared draft")
    theirs = str(tmp_path / ("theirs" + (".pptx" if make is make_deck else ".docx")))
    shutil.copy(mine, theirs)
    return mine, theirs


def set_text(path, index, title=None, body=None):
    prs = Presentation(path)
    s = prs.slides[index]
    if title is not None:
        s.shapes.title.text = title
    if body is not None:
        s.placeholders[1].text = body
    prs.save(path)


def add_slide(path, title):
    prs = Presentation(path)
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = title
    s.placeholders[1].text = f"Body of {title}"
    prs.save(path)


def delete_slide(path, index):
    prs = Presentation(path)
    lst = prs.slides._sldIdLst
    entry = lst[index]
    prs.part.drop_rel(entry.rId)
    lst.remove(entry)
    prs.save(path)


def texts(path):
    return [[sh.text_frame.text for sh in s.shapes if sh.has_text_frame] for s in Presentation(path).slides]


def check_package(path):
    """The merged file opens, every slide id and part is unique, and history verifies."""
    prs = Presentation(path)
    ids = [s.slide_id for s in prs.slides]
    parts = [s.part.partname for s in prs.slides]
    assert len(set(ids)) == len(ids) and len(set(parts)) == len(parts)
    assert strata.open(path).verify() == []


# ------------------------------------------------------------------ PowerPoint

def test_edits_to_different_slides_merge(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 0, body="Alice's intro")
    commit(mine, "user:alice")
    set_text(theirs, 2, body="Bob hired a CFO")
    commit(theirs, "user:bob")
    before = open(theirs, "rb").read()

    r = strata.merge(mine, theirs, author="user:alice")
    assert r["result"] == "merged" and r["conflicts"] == []
    assert texts(mine) == [["Intro", "Alice's intro"], ["Market size", "Body of Market size"],
                           ["Team", "Bob hired a CFO"]]
    assert open(theirs, "rb").read() == before  # the other copy is never written
    check_package(mine)
    head = strata.open(mine).log()[0]
    assert head["kind"] == "merge" and head["merged_versions"][0]["author"] == "user:bob"


def test_edits_to_different_shapes_on_one_slide_merge(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 1, title="Market: $6B")
    commit(mine, "user:alice")
    set_text(theirs, 1, body="Growing 20% a year")
    commit(theirs, "user:bob")
    assert strata.merge(mine, theirs)["result"] == "merged"
    assert texts(mine)[1] == ["Market: $6B", "Growing 20% a year"]
    check_package(mine)


def test_same_shape_edited_in_both_is_a_conflict_and_writes_nothing(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 1, body="Alice's number")
    commit(mine, "user:alice")
    set_text(theirs, 1, body="Bob's number")
    commit(theirs, "user:bob")
    before = open(mine, "rb").read()

    r = strata.merge(mine, theirs)
    assert r["result"] == "conflicts"
    (c,) = r["conflicts"]
    assert c["where"].startswith("slide 2") and "Alice's number" in c["mine"] and "Bob's number" in c["theirs"]
    assert open(mine, "rb").read() == before


@pytest.mark.parametrize("keep, expected", [
    ("mine", [["Market size", "Alice's number"]]),
    ("theirs", [["Market size", "Bob's number"]]),
    ("both", [["Market size", "Alice's number"], ["Market size", "Bob's number"]]),
])
def test_conflicts_settled_by_keep(tmp_path, keep, expected):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 1, body="Alice's number")
    commit(mine, "user:alice")
    set_text(theirs, 1, body="Bob's number")
    commit(theirs, "user:bob")
    r = strata.merge(mine, theirs, keep=keep)
    assert r["result"] == "merged" and len(r["conflicts"]) == 1
    got = texts(mine)
    assert got[0] == ["Intro", "Body of Intro"] and got[-1] == ["Team", "Body of Team"]
    assert got[1:-1] == expected
    check_package(mine)


def test_slides_added_on_both_sides_are_all_kept(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    add_slide(mine, "Alice's appendix")
    commit(mine, "user:alice")
    add_slide(theirs, "Bob's appendix")
    commit(theirs, "user:bob")
    assert strata.merge(mine, theirs)["result"] == "merged"
    titles = [t[0] for t in texts(mine)]
    assert titles == ["Intro", "Market size", "Team", "Alice's appendix", "Bob's appendix"]
    check_package(mine)


def test_a_slide_deleted_on_one_side_is_deleted(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 0, body="Edited intro")
    commit(mine, "user:alice")
    delete_slide(theirs, 2)
    commit(theirs, "user:bob")
    assert strata.merge(mine, theirs)["result"] == "merged"
    assert [t[0] for t in texts(mine)] == ["Intro", "Market size"]
    names = opc.read_package(mine)
    assert not any(n.startswith("ppt/slides/slide3") for n in names)  # its part is gone too
    check_package(mine)


def test_deleted_on_one_side_and_edited_on_the_other_is_a_conflict(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 2, body="Alice still needs this")
    commit(mine, "user:alice")
    delete_slide(theirs, 2)
    commit(theirs, "user:bob")
    r = strata.merge(mine, theirs)
    assert r["result"] == "conflicts" and "deleted" in r["conflicts"][0]["problem"]


def test_a_new_picture_slide_brings_its_image(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    png = tmp_path / "dot.png"
    png.write_bytes(bytes.fromhex(
        "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
        "1f15c4890000000d49444154789c6360f8cfc0000003010100c9fe92ef0000000049454e44ae426082"))
    prs = Presentation(theirs)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_picture(str(png), Inches(1), Inches(1))
    prs.save(theirs)
    commit(theirs, "user:bob")
    set_text(mine, 0, body="Alice's intro")
    commit(mine, "user:alice")
    assert strata.merge(mine, theirs)["result"] == "merged"
    slides = Presentation(mine).slides
    assert len(slides) == 4
    pics = [sh for sh in slides[3].shapes if sh.shape_type == 13]
    assert pics and pics[0].image.blob == png.read_bytes()
    check_package(mine)


def test_their_unrecorded_edits_are_brought_in_and_credited(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 0, body="Alice's intro")
    commit(mine, "user:alice")
    set_text(theirs, 2, body="Edited in PowerPoint, never committed")
    r = strata.merge(mine, theirs)
    assert r["result"] == "merged"
    assert texts(mine)[2][1] == "Edited in PowerPoint, never committed"
    assert strata.open(mine).log()[0]["merged_versions"][0]["auto"] is True


def test_fast_forward_up_to_date_and_merging_back(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(theirs, 1, body="Only Bob changed this")
    commit(theirs, "user:bob")
    r = strata.merge(mine, theirs)
    assert r["result"] == "fast-forward"
    assert texts(mine)[1][1] == "Only Bob changed this"
    assert [c["author"] for c in strata.open(mine).log()] == ["user:bob", "user:alice"]
    assert strata.merge(mine, theirs)["result"] == "up-to-date"

    set_text(mine, 0, body="Alice again")
    commit(mine, "user:alice")
    set_text(theirs, 2, body="Bob again")
    commit(theirs, "user:bob")
    assert strata.merge(mine, theirs)["result"] == "merged"
    # Bob takes the merged file back: his copy has nothing Alice lacks, so it just catches up.
    assert strata.merge(theirs, mine)["result"] == "fast-forward"
    assert texts(theirs) == texts(mine)


def test_merge_survives_save_and_old_versions_from_either_side_restore(tmp_path):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 0, body="Alice v2")
    commit(mine, "user:alice")
    set_text(theirs, 2, body="Bob v2")
    bob = commit(theirs, "user:bob")
    strata.merge(mine, theirs)
    d = strata.open(mine)
    assert d.verify() == []
    d.restore(bob["id"][:8])
    d.save()
    assert texts(mine)[0][1] == "Body of Intro" and texts(mine)[2][1] == "Bob v2"


def test_files_with_no_shared_history_do_not_merge(tmp_path):
    a = make_deck(tmp_path / "a.pptx")
    b = make_deck(tmp_path / "b.pptx", titles=("Other",))
    commit(a, "user:a")
    commit(b, "user:b")
    with pytest.raises(strata.StrataError, match="shares no versions"):
        strata.merge(a, b)


# ------------------------------------------------------------------------ Word

def set_paragraph(path, index, text):
    d = Docx(path)
    d.paragraphs[index].text = text
    d.save(path)


def paragraphs(path):
    return [p.text for p in Docx(path).paragraphs]


def test_word_edits_to_different_paragraphs_merge(tmp_path):
    mine, theirs = copies(tmp_path, make_doc)
    set_paragraph(mine, 1, "Alice rewrote the first paragraph.")
    commit(mine, "user:alice")
    set_paragraph(theirs, 3, "Bob rewrote the third.")
    commit(theirs, "user:bob")
    assert strata.merge(mine, theirs)["result"] == "merged"
    assert paragraphs(mine) == ["Report", "Alice rewrote the first paragraph.", "Second paragraph.",
                                "Bob rewrote the third."]
    assert strata.open(mine).verify() == []


def test_word_same_paragraph_conflict_and_keep_both(tmp_path):
    mine, theirs = copies(tmp_path, make_doc)
    set_paragraph(mine, 2, "Alice's middle.")
    commit(mine, "user:alice")
    set_paragraph(theirs, 2, "Bob's middle.")
    commit(theirs, "user:bob")
    r = strata.merge(mine, theirs)
    assert r["result"] == "conflicts" and r["conflicts"][0]["mine"] == ["Alice's middle."]
    strata.merge(mine, theirs, keep="both")
    assert paragraphs(mine) == ["Report", "First paragraph.", "Alice's middle.", "Bob's middle.",
                                "Third paragraph."]


def test_word_paragraphs_added_at_the_same_place(tmp_path):
    mine, theirs = copies(tmp_path, make_doc)
    d = Docx(mine); d.add_paragraph("Alice's ending."); d.save(mine)
    commit(mine, "user:alice")
    d = Docx(theirs); d.add_paragraph("Bob's ending."); d.save(theirs)
    commit(theirs, "user:bob")
    assert strata.merge(mine, theirs)["result"] == "conflicts"
    strata.merge(mine, theirs, keep="both")
    assert paragraphs(mine)[-2:] == ["Alice's ending.", "Bob's ending."]
    Docx(mine)  # still a valid document: one section properties block, last


# ------------------------------------------------------------------------- CLI

def test_cli_merge_and_undo(tmp_path, capsys):
    mine, theirs = copies(tmp_path, make_deck)
    set_text(mine, 1, body="Alice's number")
    commit(mine, "user:alice")
    set_text(theirs, 1, body="Bob's number")
    commit(theirs, "user:bob")

    assert cli.main(["merge", mine, theirs, "--json"]) == 3
    out = json.loads(capsys.readouterr().out)
    assert out["result"] == "conflicts"

    assert cli.main(["merge", mine, theirs, "--keep", "theirs"]) == 0
    assert "Merged theirs.pptx into mine.pptx" in capsys.readouterr().out
    assert texts(mine)[1][1] == "Bob's number"

    assert cli.main(["undo", mine]) == 0
    assert texts(mine)[1][1] == "Alice's number"
    assert cli.main(["undo", mine]) == 0  # undo the undo
    assert texts(mine)[1][1] == "Bob's number"

    assert cli.main(["history", mine]) == 0
    assert "↳ their" in capsys.readouterr().out
    assert cli.main([]) == 0
    assert "strata merge FILE OTHER" in capsys.readouterr().out


# ------------------------------------------------------- with compacted history

def test_merge_works_on_compacted_histories(tmp_path):
    """Copies whose histories use format-2 byte deltas merge, and the result stays compact and intact."""
    mine, theirs = copies(tmp_path, make_deck)
    for i in range(3):
        set_text(mine, 0, body=f"Alice draft {i}")
        commit(mine, "user:alice")
        set_text(theirs, 2, body=f"Bob draft {i}")
        commit(theirs, "user:bob")
    for f in (mine, theirs):
        assert cli.main(["compact", f]) == 0
    assert strata.merge(mine, theirs)["result"] == "merged"
    assert texts(mine)[0][1] == "Alice draft 2" and texts(mine)[2][1] == "Bob draft 2"
    d = strata.open(mine)
    assert d.verify() == []
    assert len(d.log()[0]["merged_versions"]) == 3
    import base64, io, re, zipfile
    item = opc.find_item(opc.read_package(mine))
    pack = base64.b64decode(re.search(rb"<pack>([^<]*)</pack>", opc.read_package(mine)[item]).group(1))
    names = zipfile.ZipFile(io.BytesIO(pack)).namelist()
    assert any(n.startswith("deltas/") for n in names)  # merged history still uses byte deltas
    assert strata.merge(theirs, mine)["result"] == "fast-forward"
    assert strata.open(theirs).verify() == []
