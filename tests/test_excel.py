"""Small, deterministic OPC fixtures. openpyxl is an independent reader only."""
import json
import random
import shutil

import pytest
from openpyxl import load_workbook

import strata
from strata import cli, opc, semantic
from strata.watch import Watcher

X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "application/vnd.openxmlformats-officedocument.spreadsheetml."
SHEET = "xl/worksheets/sheet1.xml"
OTHER = "xl/worksheets/sheet2.xml"


def rels(items):
    body = "".join(f'<Relationship Id="rId{i}" Type="{R}/{kind}" Target="{path}"/>'
                   for i, (kind, path) in enumerate(items, 1))
    return f'<Relationships xmlns="{PKG}">{body}</Relationships>'.encode()


def worksheet(rows):
    return (f'<worksheet xmlns="{X}"><dimension ref="A1:E2"/><sheetData>{rows}'
            '</sheetData></worksheet>').encode()


def fixture(path):
    # Start with Excel's shared-string representation, a styled input, a
    # cross-sheet formula, sparse rows and a hidden sheet. No generated assets.
    overrides = {"xl/workbook.xml": "sheet.main", SHEET: "worksheet", OTHER: "worksheet",
                 "xl/styles.xml": "styles", "xl/sharedStrings.xml": "sharedStrings"}
    types = "".join(f'<Override PartName="/{p}" ContentType="{CT}{t}+xml"/>' for p, t in overrides.items())
    parts = {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/'
            f'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
            f'ContentType="application/xml"/>{types}</Types>').encode(),
        "_rels/.rels": rels([("officeDocument", "xl/workbook.xml")]),
        "xl/workbook.xml": (
            f'<workbook xmlns="{X}" xmlns:r="{R}"><sheets><sheet name="Inputs" sheetId="1" r:id="rId1"/>'
            '<sheet name="Totals" sheetId="2" r:id="rId2" state="hidden"/></sheets>'
            '<calcPr calcId="123"/></workbook>').encode(),
        "xl/_rels/workbook.xml.rels": rels([("worksheet", "worksheets/sheet1.xml"),
                                             ("worksheet", "/xl/worksheets/sheet2.xml"),
                                             ("sharedStrings", "sharedStrings.xml"), ("styles", "styles.xml")]),
        "xl/sharedStrings.xml": f'<sst xmlns="{X}"><si><r><t>Part</t></r><r><t>s</t></r></si></sst>'.encode(),
        "xl/styles.xml": (f'<styleSheet xmlns="{X}"><fonts count="1"><font/></fonts>'
                          '<fills count="1"><fill><patternFill/></fill></fills>'
                          '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
                          '<cellXfs count="2"><xf/><xf numFmtId="2" xfId="0"/></cellXfs>'
                          '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/>'
                          '</cellStyles></styleSheet>').encode(),
        SHEET: worksheet('<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>10</v></c>'
                         '<c r="C1"><v>4</v></c><c r="D1" t="b"><v>1</v></c></row>'
                         '<row r="2"><c r="A2" t="inlineStr"><is><t>Units</t></is></c></row>'),
        OTHER: worksheet('<row r="1"><c r="A1"><f>Inputs!B1*Inputs!C1</f><v>40</v></c></row>')
    }
    opc.write_package(path, parts)
    return parts


def change(path, old, new, part=SHEET, drop=False):
    parts = opc.read_package(path)
    if drop:
        parts, _ = opc.split(parts)
    assert old.encode() in parts[part]
    parts[part] = parts[part].replace(old.encode(), new.encode(), 1)
    # Emulate the editor itself, which owns the lock while writing a save.
    opc.write_package(path, parts, force=True)


def save(path, who="agent:codex"):
    d = strata.open(path)
    c = d.commit(author=who)
    d.save()
    return c["id"]


def copies(tmp_path):
    a, b = tmp_path / "mine.xlsx", tmp_path / "theirs.xlsx"
    fixture(a)
    save(a)
    shutil.copyfile(a, b)
    return a, b


def test_word_and_slide_equivalent_excel_workflow(tmp_path, monkeypatch, capsys):
    path = tmp_path / "book.xlsx"
    with strata.session(path, author="agent:codex"):
        clean = fixture(path)
    assert opc.split(opc.read_package(path))[0] == clean
    assert load_workbook(path, data_only=True)["Totals"]["A1"].value == 40
    assert load_workbook(path)["Inputs"]["B1"].number_format == "0.00"
    change(path, "<v>10", "<v>12")
    with strata.session(path, author="agent:codex"):
        change(path, "Inputs!C1", "Inputs!C1+1", OTHER, drop=True)
    monkeypatch.setenv("STRATA_CACHE", str(tmp_path / "empty"))
    d = strata.open(path)
    assert d.status()["kind"] == "xlsx" and d.tracked and not d.is_dirty() and not d.verify()
    assert [c["kind"] for c in d.log()] == ["session", "external", "init"]
    assert "B1\t10" in d.text("v1") and "=Inputs!B1*Inputs!C1+1" in d.text()
    assert "Parts" in d.text() and "Units" in d.text() and "TRUE" in d.text()
    assert cli.main(["diff", str(path), "v1", "v3"]) == 0
    text = capsys.readouterr().out
    assert "Inputs!B1: 10 → 12" in text and "Totals!A1: =Inputs!B1*Inputs!C1 → =" in text
    assert cli.main(["compact", str(path)]) == 0
    d = strata.open(path)
    assert d.history._format == 2 and not d.verify()
    out = tmp_path / "share.xlsx"
    assert cli.main(["strip", str(path), "-o", str(out)]) == 0
    assert opc.read_package(out) == d.clean and not strata.open(out).tracked
    d.restore("v1")
    d.save()
    assert strata.open(path).clean == clean
    assert cli.main(["undo", str(path)]) == 0
    assert load_workbook(path)["Totals"]["A1"].value == "=Inputs!B1*Inputs!C1+1"


def test_excel_diff_sheet_names_order_styles_cache(tmp_path):
    path, _ = copies(tmp_path)
    change(path, "<v>40", "<v>72", OTHER)
    assert not strata.open(path).diff()["sheets"]
    change(path, 's="1"', 's="0"')
    change(path, 'name="Inputs"', 'name="Plan"', "xl/workbook.xml")
    change(path, 'state="hidden"', 'state="visible"', "xl/workbook.xml")
    parts = opc.read_package(path)
    left, right = parts["xl/workbook.xml"].split(b"<sheets>")
    sheets, end = right.split(b"</sheets>")
    one, two, _ = sheets.split(b"/>")
    parts["xl/workbook.xml"] = left + b"<sheets>" + two + b"/>" + one + b"/></sheets>" + end
    opc.write_package(path, parts)
    diff = strata.open(path).diff()
    assert diff["sheets_reordered"]
    text = semantic.render(diff)
    assert "Inputs → Plan" in text and "style 1 → 0" in text and "hidden → visible" in text


def test_excel_watch_locks_and_recovery(tmp_path):
    path = tmp_path / "book.XLSX"
    fixture(path)
    w = Watcher([str(tmp_path)])
    w.tick(); w.tick()
    lock = tmp_path / "~$book.XLSX"
    lock.touch()
    with pytest.raises(strata.LockedError):
        strata.open(path).save()
    change(path, "<v>10", "<v>13", drop=True)
    assert strata.open(path).recovered
    w.tick(); w.tick()
    change(path, "<v>13", "<v>14")
    w.tick(); w.tick()
    assert w.files() == [str(path)]
    lock.unlink()
    w.tick()
    d = strata.open(path)
    assert d.tracked and not d.verify()
    assert [d.history.materialize(d.history.resolve(str(i)))[SHEET].split(b's="1"><v>')[1][:2]
            for i in (1, 2, 3)] == [b"10", b"13", b"14"]


def test_merge_different_cells_same_sheet_and_formula(tmp_path):
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>11")
    mine = save(a)
    change(b, "<v>4", "<v>5")
    change(b, "Inputs!C1", "Inputs!C1+1", OTHER)
    theirs = save(b, "user:other")
    before = b.read_bytes()
    assert strata.merge(a, b)["result"] == "merged"
    assert b.read_bytes() == before
    wb = load_workbook(a)
    assert wb["Inputs"]["B1"].value == 11 and wb["Inputs"]["C1"].value == 5
    assert wb["Inputs"]["B1"].number_format == "0.00"
    assert wb["Totals"]["A1"].value == "=Inputs!B1*Inputs!C1+1"
    assert wb["Totals"].sheet_state == "hidden" and wb.calculation.fullCalcOnLoad
    assert load_workbook(a, data_only=True)["Totals"]["A1"].value is None
    d = strata.open(a)
    assert d.history.contains(mine) and theirs in d.history.ancestors() and not d.verify()
    assert "B1\t10" in d.text(theirs)
    assert strata.merge(b, a)["result"] == "fast-forward"
    assert strata.merge(a, b)["result"] == "up-to-date"
    assert strata.open(a).clean == strata.open(b).clean


@pytest.mark.parametrize("keep", ["mine", "theirs", "both"])
def test_excel_conflict_no_writes_then_resolve(tmp_path, keep, capsys):
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>12")
    change(b, "<v>10", "<v>18")
    change(b, "<v>4", "<v>9")
    original = a.read_bytes(), b.read_bytes()
    assert cli.main(["merge", str(a), str(b), "--json"]) == 3
    result = json.loads(capsys.readouterr().out)
    assert result["conflicts"][0]["where"] == "Inputs!B1"
    assert (a.read_bytes(), b.read_bytes()) == original
    assert cli.main(["merge", str(a), str(b), "--keep", keep]) == 0
    wb = load_workbook(a)
    assert wb["Inputs"]["B1"].value == (18 if keep == "theirs" else 12)
    assert wb["Inputs"]["C1"].value == 9
    assert b.read_bytes() == original[1] and not strata.open(a).verify()
    if keep == "both":
        assert wb["Strata conflicts"]["A2"].value == "Inputs!B1"
        assert wb["Strata conflicts"]["B2"].value.startswith("12")
        assert wb["Strata conflicts"]["C2"].value.startswith("18")


def test_shared_string_indices_are_local_to_each_copy(tmp_path):
    a, b = copies(tmp_path)
    change(a, "Part", "Total", "xl/sharedStrings.xml")
    change(b, "</sst>", "<si><t>Changed</t></si></sst>", "xl/sharedStrings.xml")
    change(b, 't="inlineStr"><is><t>Units</t></is>', 't="s"><v>1</v>')
    assert strata.merge(a, b)["result"] == "merged"
    ws = load_workbook(a)["Inputs"]
    assert ws["A1"].value == "Totals" and ws["A2"].value == "Changed"


def test_delete_edit_add_and_same_change(tmp_path):
    a, b = copies(tmp_path)
    change(a, '<c r="C1"><v>4</v></c>', "")
    change(b, "<v>4", "<v>6")
    for path in (a, b):
        change(path, "<v>10", "<v>16")
    change(b, '</sheetData>', '<row r="4"><c r="Z4"><v>9</v></c></row></sheetData>')
    assert len(strata.merge(a, b)["conflicts"]) == 1
    strata.merge(a, b, keep="mine")
    ws = load_workbook(a)["Inputs"]
    assert ws["C1"].value is None and ws["B1"].value == 16 and ws["Z4"].value == 9


@pytest.mark.parametrize("part,before,after", [
    ("xl/styles.xml", 'numFmtId="2"', 'numFmtId="3"'),
    ("xl/workbook.xml", 'name="Inputs"', 'name="Revised"'),
    (OTHER, "<f>", '<f t="array" ref="A1:A2">'),
])
def test_layout_changes_are_never_silently_mixed(tmp_path, part, before, after):
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>15")
    change(b, before, after, part)
    original = a.read_bytes(), b.read_bytes()
    assert strata.merge(a, b)["conflicts"][0]["where"] == "Entire workbook"
    with pytest.raises(strata.StrataError, match="entire workbook"):
        strata.merge(a, b, keep="both")
    assert original == (a.read_bytes(), b.read_bytes())
    strata.merge(a, b, keep="theirs")
    assert strata.open(a).clean == strata.open(b).clean


def test_hidden_cell_in_merged_range_is_a_conflict(tmp_path):
    a = tmp_path / "a.xlsx"
    fixture(a)
    change(a, "</worksheet>", '<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells></worksheet>')
    save(a)
    b = tmp_path / "b.xlsx"
    shutil.copyfile(a, b)
    change(a, "<v>10", "<v>22")
    change(b, "</is></c>", '</is></c><c r="B2"><v>99</v></c>')
    before = a.read_bytes()
    result = strata.merge(a, b)
    assert result["result"] == "conflicts" and "hidden inside" in result["conflicts"][0]["problem"]
    assert a.read_bytes() == before


def test_formula_conflict_review_is_literal_text(tmp_path):
    a, b = copies(tmp_path)
    change(a, "Inputs!C1", "Inputs!C1+1", OTHER)
    change(b, "Inputs!C1", "Inputs!C1+2", OTHER)
    result = strata.merge(a, b, keep="both")
    assert result["result"] == "merged"
    wb = load_workbook(a)
    assert wb["Totals"]["A1"].value == "=Inputs!B1*Inputs!C1+1"
    for col, extra in [("B", 1), ("C", 2)]:
        cell = wb["Strata conflicts"][col + "2"]
        assert cell.data_type == "s" and cell.value == f"=Inputs!B1*Inputs!C1+{extra}"


def test_prefixed_xml_new_row_and_keep_both(tmp_path):
    import re
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    parts = fixture(a)
    for p in (SHEET, OTHER, "xl/workbook.xml", "xl/sharedStrings.xml"):
        parts[p] = re.sub(rb"<(/?)([A-Za-z]+)", rb"<\1x:\2", parts[p]).replace(b'xmlns="', b'xmlns:x="')
    opc.write_package(a, parts)
    save(a)
    shutil.copyfile(a, b)
    change(a, "<x:v>10", "<x:v>26")
    change(b, "<x:v>10", "<x:v>51")
    change(b, "</x:sheetData>", '<x:row r="8"><x:c r="AA8"><x:v>81</x:v></x:c></x:row></x:sheetData>')
    assert strata.merge(a, b, keep="both")["result"] == "merged"
    wb = load_workbook(a)
    assert wb["Inputs"]["AA8"].value == 81 and wb["Inputs"]["A1"].value == "Parts"
    assert wb["Strata conflicts"]["C2"].value.startswith("51")


def test_randomized_excel_merge_against_cell_oracle(tmp_path):
    """Compare the XML merger with an independent three-way truth table."""
    from strata import merging, excel
    rng = random.Random(917)
    parts = fixture(tmp_path / "fixture.xlsx")
    def book(values):
        cells = "".join(f'<c r="{chr(65+i)}1"><v>{v}</v></c>'
                        for i, v in enumerate(values) if v is not None)
        return {**parts, SHEET: worksheet(f'<row r="1">{cells}</row>')}
    for _ in range(24):
        versions = [[rng.choice([None, 0, 1, 2]) for _ in range(16)] for _ in range(3)]
        books = [book(values) for values in versions]
        for keep in ("mine", "theirs", "both"):
            merged, conflicts, _ = merging.merge(*books, keep=keep)
            actual = excel.Workbook(merged.get).cells("Inputs")
            expected_conflicts = set()
            for i, (base, left, right) in enumerate(zip(*versions)):
                ref = f"{chr(65+i)}1"
                if left == right or right == base:
                    want = left
                elif left == base:
                    want = right
                else:
                    expected_conflicts.add(f"Inputs!{ref}")
                    want = right if keep == "theirs" else left
                assert actual.get(ref, {}).get("value") == (None if want is None else str(want))
            assert {c["where"] for c in conflicts} == expected_conflicts


def test_74_excel_revisions_are_recoverable_and_smaller(tmp_path, monkeypatch):
    from strata import delta
    from strata.store import History
    parts = fixture(tmp_path / "book.xlsx")
    rng = random.Random(419)
    rows = "".join(f'<row r="{i}"><c r="A{i}"><v>{rng.randrange(100000)}</v></c></row>'
                   for i in range(3, 203))
    h = History()
    originals = []
    for n in range(74):
        parts[SHEET] = worksheet(f'<row r="1"><c r="A1"><v>{n}</v></c></row>' + rows)
        originals.append(parts[SHEET])
        h.record(parts, author="agent:test", message=str(n))
    pack = h.to_pack()
    with monkeypatch.context() as patch:
        patch.setattr(delta, "make", lambda *args: None)
        full = h.to_pack()
    assert len(pack) < len(full) // 2
    loaded = History.from_pack(pack)
    assert not loaded.verify() and loaded.commits == h.commits
    for i, data in enumerate(originals, 1):
        assert loaded.materialize(loaded.resolve(f"v{i}"))[SHEET] == data


def test_calc_recalculates_after_merge(tmp_path):
    """Use an independent spreadsheet engine when installed. CI requires it on 3.14."""
    import os
    import subprocess
    from pathlib import Path
    soffice = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if not Path(soffice).is_file():
        if os.environ.get("STRATA_REQUIRE_CALC") == "1":
            pytest.fail("LibreOffice Calc is required for this test job")
        pytest.skip("install LibreOffice Calc to run the recalculation check")
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>11")
    change(b, "<v>4", "<v>5")
    change(b, "Inputs!C1", "Inputs!C1+1", OTHER)
    assert strata.merge(a, b)["result"] == "merged"
    out = tmp_path / "calc"
    out.mkdir()
    result = subprocess.run([soffice, "-env:UserInstallation=" + (tmp_path / "profile").as_uri(),
                             "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(a)],
                            timeout=60, capture_output=True, text=True, check=True)
    assert (out / a.name).exists(), result.stdout + result.stderr
    wb = load_workbook(out / a.name, data_only=True)
    assert wb["Totals"]["A1"].value == 11 * 5 + 1


def test_sheet_added_removed_and_no_spurious_index_changes(tmp_path):
    a, _ = copies(tmp_path)
    parts = opc.read_package(a)
    parts["xl/sharedStrings.xml"] = parts["xl/sharedStrings.xml"].replace(
        b"<si>", b"<si><t>Other</t></si><si>")
    parts[SHEET] = parts[SHEET].replace(b"<v>0</v>", b"<v>1</v>")
    opc.write_package(a, parts)
    assert strata.open(a).diff()["sheets"] == []
    change(a, '<sheet name="Totals" sheetId="2" r:id="rId2" state="hidden"/>', "", "xl/workbook.xml")
    assert strata.open(a).diff()["sheets"] == [{"sheet": "Totals", "change": "removed"}]
    save(a)
    assert strata.open(a).diff("v2", "v1")["sheets"] == [{"sheet": "Totals", "change": "added"}]


def test_merge_locked_destination_changes_neither_copy(tmp_path):
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>88")
    change(b, "<v>4", "<v>6")
    (tmp_path / ("~$" + a.name)).touch()
    before = a.read_bytes(), b.read_bytes()
    with pytest.raises(strata.LockedError):
        strata.merge(a, b)
    assert (a.read_bytes(), b.read_bytes()) == before
