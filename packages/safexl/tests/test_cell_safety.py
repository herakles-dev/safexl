"""An edit changes the requested cells and nothing else.

Covers the audit repros R01-R04, R07 and R09, every legal spelling of a cell, and the
post-write proof (engine._prove_only_targets_changed) that no other cell was lost.
"""
from __future__ import annotations

import time
import tracemalloc
import zipfile
from xml.etree import ElementTree as ET

import pytest

from safexl_mcp import SafeXLError, cli, edit, engine
from _pkg import NS_MAIN, make_package, read_part, sheet_xml

STRICT = "http://purl.oclc.org/ooxml/spreadsheetml/main"
SHEET1 = "xl/worksheets/sheet1.xml"


def _pkg(tmp_path, rows, *, ns=NS_MAIN, **kw):
    return make_package(tmp_path / "in.xlsx", [("S", sheet_xml(rows, **kw).replace(NS_MAIN, ns))])


def _cells(path, part=SHEET1) -> dict:
    """{ref: (style, type, (formula, formula attributes) or None, value or text)} from a real XML parse."""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read(part))
    ns = root.tag.rsplit("}", 1)[0] + "}"
    out = {}
    for c in root.iter(f"{ns}c"):
        f, v = c.find(f"{ns}f"), c.find(f"{ns}v")
        text = "".join(t.text or "" for t in c.iter(f"{ns}t"))
        assert c.get("r") not in out, f"duplicate cell {c.get('r')}"
        out[c.get("r")] = (
            c.get("s"),
            c.get("t"),
            None if f is None else (f.text or "", {k: x for k, x in f.attrib.items()}),
            text if v is None else v.text,
        )
    return out


def _edit(tmp_path, src, **cells):
    """edit() with A1=5 for a value and A1='=...' for a formula; returns the cells before and after."""
    out = tmp_path / "out.xlsx"
    changes = [
        {"sheet": "S", "cell": r, **({"formula": v} if isinstance(v, str) and v.startswith("=") else {"value": v})}
        for r, v in cells.items()
    ]
    edit(src, out, changes)
    return _cells(src), _cells(out)


def _refused(tmp_path, src, match, **cells):
    with pytest.raises(SafeXLError, match=match):
        _edit(tmp_path, src, **cells)
    assert not (tmp_path / "out.xlsx").exists()
    assert not list(tmp_path.glob("tmp*"))


# --- R01, R02, R03: writing to a styled empty cell -------------------------------


def test_r01_styled_blank_keeps_the_next_cell(tmp_path):
    src = _pkg(tmp_path, '<row r="1"><c r="A1" s="1"/><c r="B1"><v>5</v></c><c r="C1"><f>B1*2</f></c></row>')
    before, after = _edit(tmp_path, src, A1=1)
    assert after == {**before, "A1": ("1", None, None, "1")}


@pytest.mark.parametrize("next_row", ['<c r="A2"><v>7</v></c>', '<c r="A2"><v>7</v></c><c r="B2"><v>8</v></c>'])
@pytest.mark.parametrize("ns", [NS_MAIN, STRICT])
def test_r02_r03_styled_blank_at_row_end_keeps_the_next_row(tmp_path, ns, next_row):
    src = _pkg(tmp_path, f'<row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"/></row><row r="2">{next_row}</row>', ns=ns)
    before, after = _edit(tmp_path, src, B1=9)
    assert after == {**before, "B1": ("1", None, None, "9")}


# --- every legal spelling of a cell ----------------------------------------------

SPELLINGS = {
    "self-closing": '<c r="B2" s="3"/>',
    "space before slash": '<c r="B2" s="3" />',
    "style first": '<c s="3" r="B2"/>',
    "single quotes": "<c r='B2' s='3'/>",
    "spaces around equals": '<c r = "B2"  s\n=\t"3" />',
    "newline after name": '<c\n  r="B2"\n  s="3"\n/>',
    "extra attributes": '<c r="B2" cm="1" s="3" vm="2" ph="1"/>',
    "gt in an attribute": '<c xx="a>b" r="B2" s="3"/>',
    "decoy ref in an attribute": "<c xx=' r=\"Z9\" s=\"8\"' r=\"B2\" s=\"3\"/>",
    "open and close": '<c r="B2" s="3"></c>',
    "space in the end tag": '<c r="B2" s="3"><v>4</v></c >',
    "value after attributes": '<c t="n" s="3" r="B2"><v>4</v></c>',
    "comment inside": '<c r="B2" s="3"><!-- </c><c r="B2"> --><v>4</v></c>',
    "character reference": '<c r="&#66;2" s="3"/>',
    "no position": '<c s="3"/>',
}


@pytest.mark.parametrize("where", ["middle", "row end"])
@pytest.mark.parametrize("spelling", SPELLINGS.values(), ids=SPELLINGS.keys())
def test_every_spelling_of_the_target(tmp_path, spelling, where):
    after_it = '<c r="C2"><v>5</v></c>' if where == "middle" else ""
    rows = (
        f'<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c>{spelling}{after_it}</row>'
        '<row r="3"><c r="A3"><v>3</v></c></row>'
    )
    src = _pkg(tmp_path, rows)
    out = tmp_path / "out.xlsx"
    edit(src, out, [{"sheet": "S", "cell": "B2", "value": 42}])
    want = {"A1": "1", "A2": "2", "B2": "42", "A3": "3", **({"C2": "5"} if after_it else {})}
    after = _cells(out)
    assert {k: v[3] for k, v in after.items()} == want
    assert after["B2"][0] == "3"


@pytest.mark.parametrize("spelling", SPELLINGS.values(), ids=SPELLINGS.keys())
def test_every_spelling_of_a_neighbour_is_left_byte_identical(tmp_path, spelling):
    src = _pkg(tmp_path, f'<row r="2"><c r="A2" s="1"/>{spelling}<c r="D2" s="1"/></row>')
    out = tmp_path / "out.xlsx"
    edit(src, out, [{"sheet": "S", "cell": c, "value": 1} for c in ("A2", "C2", "D2")])
    assert spelling in read_part(out, SHEET1)


def test_style_comes_from_the_cell_not_from_its_text(tmp_path):
    src = _pkg(tmp_path, '<row r="1"><c r="A1" t="inlineStr"><is><t>use s="7" here</t></is></c></row>')
    _, after = _edit(tmp_path, src, A1=1)
    assert after["A1"] == (None, None, None, "1")


@pytest.mark.parametrize(
    "row2",
    ['<row r="2"/>', '<row r="2" ht="20" />', "<row r='2'/>", '<row ht="20" r="2"></row>', '<row xx="a>b" r="2"/>', "<row/>"],
)
def test_every_spelling_of_an_empty_row(tmp_path, row2):
    src = _pkg(tmp_path, f'<row r="1"><c r="A1"><v>1</v></c></row>{row2}<row r="3"><c r="A3"><v>3</v></c></row>')
    _, after = _edit(tmp_path, src, B2=42)
    assert {k: v[3] for k, v in after.items()} == {"A1": "1", "B2": "42", "A3": "3"}


@pytest.mark.parametrize("empty", ["<sheetData/>", "<sheetData />", "<sheetData></sheetData >"])
def test_every_spelling_of_an_empty_sheet(tmp_path, empty):
    xml = sheet_xml("").replace("<sheetData></sheetData>", empty)
    src = make_package(tmp_path / "in.xlsx", [("S", xml)])
    _, after = _edit(tmp_path, src, B2=42)
    assert {k: v[3] for k, v in after.items()} == {"B2": "42"}


def test_untouched_empty_rows_keep_their_bytes(tmp_path):
    src = _pkg(tmp_path, '<row r="1"><c r="A1"/></row><row r="2" ht="9"/>')
    _edit(tmp_path, src, A1=1)
    assert '<row r="2" ht="9"/>' in read_part(tmp_path / "out.xlsx", SHEET1)


@pytest.mark.parametrize("dim", ["<dimension ref='A1'/>", '<dimension ref="A1"></dimension>', '<dimension ref = "A1" />'])
def test_dimension_grows_in_every_spelling(tmp_path, dim):
    xml = sheet_xml('<row r="1"><c r="A1"/></row>').replace("<sheetData>", dim + "<sheetData>")
    src = make_package(tmp_path / "in.xlsx", [("S", xml)])
    _edit(tmp_path, src, C4=1)
    assert '<dimension ref="A1:C4"/>' in read_part(tmp_path / "out.xlsx", SHEET1)


def test_bytes_that_are_not_utf8_are_never_replaced(tmp_path):
    xml = sheet_xml('<row r="1"><c r="A1"/><c r="B1" t="str"><v>caf\u00e9</v></c></row>')
    src = make_package(tmp_path / "in.xlsx", [("S", xml)])
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts[SHEET1] = xml.replace("UTF-8", "ISO-8859-1").encode("latin-1")
    with zipfile.ZipFile(src, "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    before, after = _edit(tmp_path, src, A1=1)
    assert after["B1"] == before["B1"] == (None, "str", None, "caf\u00e9")


# --- R04: the first cell of a shared formula -------------------------------------


def _shared(master, n=3, ref=None, col="B", extra=""):
    rows = [f'<row r="5"><c r="A5"/><c r="{col}5"><f t="shared" ref="{ref or f"{col}5:{col}{4 + n}"}" si="0">{master}</f><v>1</v></c></row>']
    rows += [f'<row r="{r}"><c r="{col}{r}" s="2"><f{extra} t="shared" si="0"/><v>{r}</v></c></row>' for r in range(6, 5 + n)]
    return "".join(rows)


def test_r04_dependents_keep_their_formulas(tmp_path):
    src = _pkg(tmp_path, _shared("A5*10", extra=' ca="1"'))
    before, after = _edit(tmp_path, src, B5=3)
    assert after == {
        **before,
        "B5": (None, None, None, "3"),
        "B6": ("2", None, ("A6*10", {"ca": "1"}), "6"),
        "B7": ("2", None, ("A7*10", {"ca": "1"}), "7"),
    }


def test_r04_overwriting_master_and_a_dependent_together(tmp_path):
    src = _pkg(tmp_path, _shared("A5*10"))
    _, after = _edit(tmp_path, src, B5="=1+1", B6=0)
    assert after["B5"][2] == ("1+1", {}) and after["B6"] == ("2", None, None, "0")
    assert after["B7"][2] == ("A7*10", {})


def test_overwriting_only_a_dependent_leaves_the_group_shared(tmp_path):
    src = _pkg(tmp_path, _shared("A5*10"))
    before, after = _edit(tmp_path, src, B6=0)
    assert after == {**before, "B6": ("2", None, None, "0")}


@pytest.mark.parametrize(
    "master, second",
    [
        ("$A$1+A$1+$A5", "$A$1+A$1+$A6"),
        ("SUM(A$5:A5)", "SUM(A$5:A6)"),
        ("SUM(5:5)+SUM(D:D)", "SUM(6:6)+SUM(D:D)"),
        ("'Plan A2'!C5&amp;\"A5\"", "'Plan A2'!C6&\"A5\""),
        ("'Plan A2'!Rate*A5", "'Plan A2'!Rate*A6"),
        ("[1]Data!A5+'[2]My A1'!$B5", "[1]Data!A6+'[2]My A1'!$B6"),
        ("SUM(Jan:Feb!A5)", "SUM(Jan:Feb!A6)"),
        ("SUM('Q1:Q3'!A5)", "SUM('Q1:Q3'!A6)"),
        ("SUM(Data!A5:Data!B5)", "SUM(Data!A6:Data!B6)"),
        ("SUM($A5:Data!B5)", "SUM($A6:Data!B6)"),
        ("SUM([3]Jan:Feb!A5)", "SUM([3]Jan:Feb!A6)"),
        ("LOG10(A5)+T[[#This Row],[A5]]+T['[A5]", "LOG10(A6)+T[[#This Row],[A5]]+T['[A5]"),
        ("IF(A5&lt;&gt;\"it's\",A5,'O''Neil A1'!A5)", "IF(A6<>\"it's\",A6,'O''Neil A1'!A6)"),
        ("<![CDATA[IF(A5<1,A5,0)]]>", "IF(A6<1,A6,0)"),
    ],
)
def test_r04_references_shift_exactly(tmp_path, master, second):
    src = _pkg(tmp_path, _shared(master, n=2))
    _, after = _edit(tmp_path, src, B5=3)
    assert after["B6"][2] == (second, {})


def test_r04_shift_agrees_with_openpyxl(tmp_path):
    from openpyxl.formula.translate import Translator

    src = _pkg(
        tmp_path,
        '<row r="9"><c r="D9"><f t="shared" ref="D9:F9" si="4">SUM($A9:C9)/D$2+VLOOKUP(C9,Data!$A$1:$B9,2,0)</f></c>'
        '<c r="E9"><f t="shared" si="4"/></c><c r="F9"><f t="shared" si="4"/></c></row>',
    )
    before, after = _edit(tmp_path, src, D9=0)
    for ref in ("E9", "F9"):
        assert "=" + after[ref][2][0] == Translator("=" + before["D9"][2][0], origin="D9").translate_formula(ref)


def test_r04_refused_when_a_dependent_would_point_off_the_sheet(tmp_path):
    rows = (
        '<row r="1"><c r="B1"><f t="shared" si="0"/><v>1</v></c></row>'
        '<row r="2"><c r="B2"><f t="shared" ref="B1:B2" si="0">A1*2</f><v>1</v></c></row>'
    )
    _refused(tmp_path, _pkg(tmp_path, rows), r"S!B2.*shared formula.*B1", B2=5)


def test_r04_refused_when_the_shared_group_is_ambiguous(tmp_path):
    rows = _shared("A5*10") + '<row r="20"><c r="B20"><f t="shared" ref="B20:B21" si="0">A20*7</f></c></row>'
    _refused(tmp_path, _pkg(tmp_path, rows), r"S!B5.*shared formula", B5=5)


# --- R07: array formulas and data tables -----------------------------------------

ARRAY = (
    '<row r="1"><c r="B1"><f t="array" ref="B1:B3">A1:A3*2</f><v>2</v></c></row>'
    '<row r="2"><c r="B2"><v>4</v></c></row><row r="3"><c r="B3"><v>6</v></c></row>'
)


@pytest.mark.parametrize("ref", ["B1", "B2", "B3"])
def test_r07_part_of_an_array_formula_is_refused(tmp_path, ref):
    _refused(tmp_path, _pkg(tmp_path, ARRAY), rf"S!{ref}.*array formula.*B1:B3", **{ref: 99})


def test_r07_quoting_does_not_hide_the_array(tmp_path):
    rows = ARRAY.replace('t="array" ref="B1:B3"', "ref = 'B1:B3' t='array'")
    _refused(tmp_path, _pkg(tmp_path, rows), "array formula.*B1:B3", B2=99)


def test_r07_part_of_a_data_table_is_refused(tmp_path):
    rows = ARRAY.replace('t="array" ref="B1:B3">A1:A3*2</f>', 't="dataTable" ref="B1:B3" dt2D="0" dtr="0" r1="A1"/>')
    _refused(tmp_path, _pkg(tmp_path, rows), "data table.*B1:B3", B2=99)


def test_r07_beside_an_array_and_over_a_one_cell_array_is_allowed(tmp_path):
    src = _pkg(tmp_path, ARRAY.replace("</row>", '<c r="C1"><f t="array" ref="C1">SUM(A1:A3)</f></c></row>', 1))
    before, after = _edit(tmp_path, src, A1=1, C1=2, B4=3)
    assert after == {**before, "A1": (None, None, None, "1"), "C1": (None, None, None, "2"), "B4": (None, None, None, "3")}


# --- R09: input validation -------------------------------------------------------

PLAIN = '<row r="1"><c r="A1"><v>2</v></c></row>'


@pytest.mark.parametrize("value", [float("nan"), float("inf"), float("-inf"), 10**400])
def test_r09_non_finite_numbers_are_refused(tmp_path, value):
    _refused(tmp_path, _pkg(tmp_path, PLAIN), r"S!C1.*cannot (be stored|store)", C1=value)


@pytest.mark.parametrize("ref", ["XFE1", "A1048577", "A0", "AAAA1"])
def test_r09_cells_off_the_grid_are_refused(tmp_path, ref):
    _refused(tmp_path, _pkg(tmp_path, PLAIN), "A1:XFD1048576", **{ref: 1})


def test_r09_last_cell_of_the_grid_is_accepted(tmp_path):
    _, after = _edit(tmp_path, _pkg(tmp_path, PLAIN), XFD1048576=1)
    assert after["XFD1048576"][3] == "1"


@pytest.mark.parametrize(
    "formula",
    [
        "=SUM(A1:B1)+", "=SUM(A1:B1", "=A1)", "=(A1]", '="abc', "='My Sheet!A1", "=A1*", "=A1&", "=A1<>", "=SUM(A1+)",
        "=IF(A1>,1,2)", "={1,2", "=T[Qty", "=T[[#All],[Qty]", "=A1 + ", "=A1-(2/)", "=",
    ],
)  # fmt: skip
def test_r09_broken_formulas_are_refused(tmp_path, formula):
    _refused(tmp_path, _pkg(tmp_path, PLAIN), r"S!C1.*formula", C1=formula)


@pytest.mark.parametrize(
    "formula",
    [
        "=SUM(A1:B1)", "=50%", "=A1%", "=A1#", '="a)("', '="say ""hi"" ("', "='It''s (new)'!A1", '=\'a"b\'!A1', "=IF(A1,,)",
        "=IF(A1>1,,2)", "={1,2;3,4}", "=T[Qty]", "=T[[#This Row],[Q(1]]", "=T[It'[s'']", '=T[5" pipe]', "=SUM(T[@[A B]])",
        "=[1]Sheet1!A1", "=#REF!", "=#N/A", "=-A1", "=--A1", "=1E+5", "=SUM(A1,-1)", "=A1:B2 B1:C3", "=@A1", "=(A1,B1)",
        "=A1=B1", "=A1>=-1", "=LAMBDA(x,x+1)(2)", "= SUM( A1 ) ", "=SUM(A:A)", "=NOW()", '=A1&""', "='C:\\[b.xlsx]S'!A1",
    ],
)  # fmt: skip
def test_r09_valid_formulas_are_accepted(tmp_path, formula):
    _, after = _edit(tmp_path, _pkg(tmp_path, PLAIN), C1=formula)
    assert after["C1"][2][0] == formula[1:].strip()


def test_r09_cli_says_what_is_wrong_and_writes_nothing(tmp_path, capsys):
    src, out = _pkg(tmp_path, PLAIN), tmp_path / "out.xlsx"
    for args, want in (
        (["--set", "S!C1=nan"], "--text"),
        (["--set", "S!XFE1=1"], "A1:XFD1048576"),
        (["--formula", "S!C1=SUM(A1"], "S!C1"),
    ):
        assert cli.main(["edit", str(src), str(out), *args]) == 1
        assert want in capsys.readouterr().err
        assert not out.exists()
    assert cli.main(["edit", str(src), str(out), "--text", "S!C1=nan"]) == 0
    assert _cells(out)["C1"][3] == "nan"


# --- the proof: a broken writer never reaches the output ---------------------------

GRID = (
    '<row r="1" ht="15"><c r="A1" s="1"/><c r="B1" s="2"><f>A1+1</f><v>5</v></c></row>'
    '<row r="2"><c r="A2" t="str"><v>keep</v></c></row><row r="3"><c r="C3"><v>1</v></c></row>'
)


@pytest.mark.parametrize(
    "old, new, message",
    [
        ('<c r="B1" s="2"><f>A1+1</f><v>5</v></c>', "", r"S!B1.*(gone|missing)"),
        ('<row r="2"><c r="A2" t="str"><v>keep</v></c></row>', "", r"S!A2.*(gone|missing)"),
        ("<v>keep</v>", "<v>kept</v>", r"S!A2.*changed"),
        ("<f>A1+1</f>", "<f>A1+2</f>", r"S!B1.*changed"),
        ('t="str"', 't="s"', r"S!A2.*changed"),
        ('s="2"', 's="1"', r"S!B1.*changed"),
        ('<c r="C3">', '<c r="B3"><v>1</v></c><c r="C3">', r"S!B3.*not requested"),
        ("</row></sheetData>", '</row><row r="4"><c r="A4"/></row></sheetData>', r"S!A4.*not requested"),
        ('<c r="C3"><v>1</v></c>', '<c r="C3"><v>1</v></c><c r="C3"><v>1</v></c>', r"S!C3.*(twice|order)"),
        ('<c r="C3"><v>1</v></c>', '<c r="C3"><v>1</v></c><c r="B3"/>', r"S!B3.*order"),
        ('<c r="C3">', '<c r="C4">', r"S!C4.*row 3"),
        ('<row r="2">', '<row r="5">', r"S!A2.*gone"),
        ('</row></sheetData>', '</row><row r="3"/></sheetData>', r"S!3.*order"),
        ('ht="15"', 'ht="16"', r"S!A1.*row 1"),
        ('<row r="1" ht="15">', '<row xmlns="urn:x" r="1" ht="15">', r"S!A1.*"),
        ('<row r="1" ht="15"><c r="A1" s="1"><v>7</v></c><c r="B1" s="2"><f>A1+1</f><v>5</v></c></row>',
         '<x:row xmlns:x="urn:x" r="1" ht="15"><c r="A1" s="1"><v>7</v></c><c r="B1" s="2"><f>A1+1</f><v>5</v></c></x:row>',
         r"S!A1.*row 1"),
        ("</sheetData>", "</sheetData><mergeCells/>", r"S.*outside the cells"),
        ('<c r="A1" s="1">', '<c r="A1">', r"S!A1.*style"),
        ('<c r="A1" s="1"><v>7</v></c>', "", r"S!A1.*not present"),
    ],
)
def test_proof_catches_a_writer_that_damages_the_sheet(tmp_path, monkeypatch, old, new, message):
    src = _pkg(tmp_path, GRID)
    real = engine._inject_cells

    def broken(xml, updates):
        good, touched = real(xml, updates)
        assert old in good
        return good.replace(old, new, 1), touched

    monkeypatch.setattr(engine, "_inject_cells", broken)
    _refused(tmp_path, src, "read-back failed at " + message, A1=7)


def test_proof_covers_the_parts_the_edit_does_not_touch(tmp_path, monkeypatch):
    src = make_package(tmp_path / "in.xlsx", [("S", sheet_xml(PLAIN)), ("T", sheet_xml(PLAIN))])
    real = zipfile.ZipFile.writestr
    monkeypatch.setattr(
        zipfile.ZipFile,
        "writestr",
        lambda self, item, data, *a, **k: real(self, item, data + b" " if "sheet2.xml" in str(item) else data, *a, **k),
    )
    _refused(tmp_path, src, r"read-back failed.*sheet2\.xml", A1=7)


def test_a_source_with_a_duplicated_cell_is_refused(tmp_path):
    src = _pkg(tmp_path, '<row r="1"><c r="A1"/><c r="B1"><v>1</v></c><c r="B1"><v>2</v></c></row>', ns=STRICT)
    _refused(tmp_path, src, r"S!B1.*order", A1=7)


def test_table_extension_header_is_an_allowed_side_effect(tmp_path):
    table = (
        f'<table xmlns="{NS_MAIN}" id="1" name="T" displayName="T" ref="A1:B2"><tableColumns count="2">'
        '<tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>'
    )
    rows = (
        '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Qty</t></is></c>'
        '<c r="C1" s="1"/><c r="D1"><v>9</v></c></row><row r="2"><c r="A2"/><c r="B2"/><c r="C2" s="1"/><c r="D2"><v>8</v></c></row>'
    )
    src = make_package(
        tmp_path / "in.xlsx", [("S", sheet_xml(rows))],
        extra_parts={"xl/tables/table1.xml": table}, sheet_rels={1: [("table", "../tables/table1.xml")]},
    )  # fmt: skip
    out = tmp_path / "out.xlsx"
    edit(src, out, [{"sheet": "S", "cell": "C2", "value": 3}], extend_tables=True)
    assert _cells(out) == {**_cells(src), "C1": ("1", "inlineStr", None, "Column1"), "C2": ("1", None, None, "3")}


def test_a_malformed_row_number_is_a_clean_refusal(tmp_path, capsys):
    src = _pkg(tmp_path, '<row r="x"><c r="A1"/></row>')
    assert cli.main(["edit", str(src), str(tmp_path / "out.xlsx"), "--set", "S!A1=1"]) == 1
    assert "row number" in capsys.readouterr().err


# --- cost and hostile input --------------------------------------------------------


def _seconds(fn) -> float:
    t = time.process_time()
    fn()
    return time.process_time() - t


def test_cost_does_not_grow_with_edits_times_arrays(tmp_path):
    n = 5000
    rows = "".join(
        f'<row r="{r}"><c r="A{r}"><v>1</v></c><c r="C{r}"><f t="array" ref="C{r}:D{r}">A{r}</f><v>1</v></c></row>'
        for r in range(1, n + 1)
    )
    src = _pkg(tmp_path, rows)

    def run(count):
        edit(src, tmp_path / "out.xlsx", [{"sheet": "S", "cell": f"A{r}", "value": 2} for r in range(1, count + 1)])

    one, many = _seconds(lambda: run(1)), _seconds(lambda: run(1000))
    assert many < 3 * one + 1, (one, many)


def test_the_proof_does_not_hold_the_sheets_in_memory(tmp_path):
    rows = "".join(
        f'<row r="{r}">' + "".join(f'<c r="{c}{r}" s="1"><v>{r}</v></c>' for c in "ABCDEFGHIJKLMNOPQRST") + "</row>"
        for r in range(1, 2501)
    )
    src = _pkg(tmp_path, rows)
    change = {"A3": {"sheet": "S", "cell": "A3", "value": 7}}
    out = tmp_path / "out.xlsx"
    edit(src, out, list(change.values()))
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        tracemalloc.start()
        try:
            tree = ET.fromstring(a.read(SHEET1))
            one_tree = tracemalloc.get_traced_memory()[1]
            del tree
            tracemalloc.reset_peak()
            start = tracemalloc.get_traced_memory()[0]
            engine._prove_only_targets_changed(a, b, SHEET1, "S", change, {})
            peak = tracemalloc.get_traced_memory()[1] - start
        finally:
            tracemalloc.stop()
    assert peak < 0.75 * one_tree, (peak, one_tree)


@pytest.mark.parametrize("where", ["cell", "neighbour", "sheet"])
def test_deeply_nested_xml_does_not_break_the_proof(tmp_path, where):
    deep = "<x>" * 50_000 + "</x>" * 50_000
    rows = (
        f'<row r="1"><c r="A1"><v>1</v>{deep if where == "cell" else ""}</c>'
        f'<c r="B1"><v>1</v>{deep if where == "neighbour" else ""}</c></row>'
    )
    src = _pkg(tmp_path, rows, after_data=f"<extLst>{deep}</extLst>" if where == "sheet" else "")
    out = tmp_path / "out.xlsx"
    try:
        edit(src, out, [{"sheet": "S", "cell": "A1", "value": 5}])
    except SafeXLError as exc:
        assert "recursion" not in str(exc) and "nested" in str(exc)
        assert not out.exists()
    else:
        assert read_part(out, SHEET1).count("<x>") == (0 if where == "cell" else 50_000)


def test_a_second_sheetdata_is_compared_too(tmp_path, monkeypatch):
    src = _pkg(tmp_path, GRID, after_data='<sheetData><row r="9"><c r="A9"><v>1</v></c></row></sheetData>')
    real = engine._inject_cells
    monkeypatch.setattr(engine, "_inject_cells", lambda x, u: (real(x, u)[0].replace('<c r="A9"><v>1', '<c r="A9"><v>2'), False))
    _refused(tmp_path, src, "read-back failed at S", A1=7)
