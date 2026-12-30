"""Growing a table beside an edit never costs the caller a cell: only a header cell that is empty in the
source, and that the caller did not write, is ever filled in."""
from __future__ import annotations

from xml.etree import ElementTree as ET

import pytest

from safexl_mcp import SafeXLError, cli, edit, structural
from safexl_mcp.structural import plan_table_extensions
from _pkg import NS_MAIN, make_package, read_part, sheet_xml

SHEET1, TABLE1 = "xl/worksheets/sheet1.xml", "xl/tables/table1.xml"
TABLE = (
    f'<table xmlns="{NS_MAIN}" id="1" name="T1" displayName="T1" ref="A1:B3"><autoFilter ref="A1:B3"/>'
    '<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>'
)
NOT_TEXT = "and a table header has to be plain text, so the table was left unchanged"


def _pkg(tmp_path, c1="", name="in.xlsx"):
    rows = (
        '<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="B1" t="inlineStr"><is><t>b</t></is></c>'
        f'{c1}</row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row>'
        '<row r="3"><c r="A3"><v>1</v></c><c r="B3"><v>2</v></c></row>'
    )
    return make_package(
        tmp_path / name, [("S", sheet_xml(rows))],
        extra_parts={TABLE1: TABLE}, sheet_rels={1: [("table", "../tables/table1.xml")]},
    )  # fmt: skip


def _changes(**cells):
    return [
        {"sheet": "S", "cell": r, **({"formula": v} if isinstance(v, str) and v.startswith("=") else {"value": v})}
        for r, v in cells.items()
    ]


def _run(tmp_path, src, **cells):
    """(C1 before, C1 after, the one plan entry, whether the table part is untouched)"""
    out = tmp_path / "out.xlsx"
    changes = _changes(**cells)
    plan = plan_table_extensions(src, changes)
    edit(src, out, changes, extend_tables=True)
    return _c1(src), _c1(out), plan, read_part(out, TABLE1) == read_part(src, TABLE1)


def _c1(path):
    """The third cell of row 1, whatever its spelling, as (attributes, children)."""
    row = next(ET.fromstring(read_part(path, SHEET1)).iter(f"{{{NS_MAIN}}}row"))
    if len(row) < 3:
        return None
    return {k: v for k, v in row[2].items() if k != "r"}, [(e.tag, e.attrib, e.text) for e in row[2].iter()][1:]


FORMULAS = {
    "no cached value": '<c r="C1" s="1"><f>A1&amp;"x"</f></c>',
    "cached value": '<c r="C1" t="str"><f>A1&amp;"x"</f><v>ax</v></c>',
    "cached empty string": '<c r="C1" t="str"><f>IF(A1="","x","")</f><v></v></c>',
    "cached value with xml:space": '<c r="C1" t="str"><f>A1</f><v xml:space="preserve"> Real</v></c>',
    "single quotes": "<c r='C1'><f>A1</f></c>",
    "no position": "<c><f>A1</f></c>",
    "shared pointer": '<c r="C1"><f t="shared" ref="C1" si="0">A1</f></c>',
}


@pytest.mark.parametrize("c1", FORMULAS.values(), ids=FORMULAS.keys())
def test_a_formula_beside_the_header_row_survives(tmp_path, c1):
    before, after, plan, table_same = _run(tmp_path, _pkg(tmp_path, c1), C2=5)
    assert after == before and table_same
    assert plan == [
        {
            "table": "T1", "sheet": "S", "old_ref": "A1:B3", "new_ref": None, "new_columns": [],
            "skipped_reason": f"cell C1 holds a formula, {NOT_TEXT}",
        }
    ]  # fmt: skip


@pytest.mark.parametrize(
    "c1, reason",
    [
        ('<c r="C1" t="inlineStr"><is><t></t></is></c>', "holds an empty text"),
        ('<c r="C1" t="str"><v></v></c>', "holds an empty text"),
        ('<c r="C1" t="s"><v>99</v></c>', "cannot be read"),
        ('<c r="C1" t="s"><v>x</v></c>', "cannot be read"),
        ('<c r="C1" t="e"><v>#N/A</v></c>', "holds '#N/A'"),
        ('<c r="C1" t="b"><v>1</v></c>', "holds '1'"),
        ('<c r="C1"><v>2027</v></c>', "holds '2027'"),
    ],
)
def test_anything_else_that_is_not_text_survives(tmp_path, c1, reason):
    before, after, plan, table_same = _run(tmp_path, _pkg(tmp_path, c1), C2=5)
    assert after == before and table_same
    assert reason in plan[0]["skipped_reason"] and NOT_TEXT in plan[0]["skipped_reason"]


TEXTS = {
    "inline": '<c r="C1" t="inlineStr"><is><t>Real</t></is></c>',
    "single quotes": "<c r='C1' t='inlineStr'><is><t>Real</t></is></c>",
    "no position": '<c t="inlineStr"><is><t>Real</t></is></c>',
    "cdata": '<c r="C1" t="inlineStr"><is><t><![CDATA[Real]]></t></is></c>',
    "rich text": '<c r="C1" t="inlineStr"><is><r><t>Re</t></r><r><t>al</t></r><rPh sb="0" eb="1"><t>x</t></rPh></is></c>',
    "plain string with xml:space": '<c r="C1" t="str"><v xml:space="preserve">Real</v></c>',
}


@pytest.mark.parametrize("c1", TEXTS.values(), ids=TEXTS.keys())
def test_a_text_header_is_used_and_kept(tmp_path, c1):
    before, after, plan, _ = _run(tmp_path, _pkg(tmp_path, c1), C2=5)
    assert after == before
    assert plan[0]["new_columns"] == [{"header_cell": "C1", "name": "Real", "auto_named": False}]
    assert 'name="Real"' in read_part(tmp_path / "out.xlsx", TABLE1)


@pytest.mark.parametrize("c1", ["", '<c r="C1" s="1"/>', '<c r="C1" s="1"></c>', '<c r="C1"><!-- x --></c>'])
def test_an_empty_header_is_still_named_as_excel_does(tmp_path, c1):
    before, after, plan, _ = _run(tmp_path, _pkg(tmp_path, c1), C2=5)
    assert plan[0]["new_columns"] == [{"header_cell": "C1", "name": "Column1", "auto_named": True}]
    assert after[1][-1][2] == "Column1" and after[0].get("s") == (before or ({},))[0].get("s")


@pytest.mark.parametrize(
    "value, reason",
    [("=A1&\"x\"", "gets a formula"), ("", "gets an empty text"), (2027, "gets '2027'"), (True, "gets 'TRUE'")],
)
def test_the_callers_own_header_write_is_never_replaced(tmp_path, value, reason):
    _, after, plan, table_same = _run(tmp_path, _pkg(tmp_path), C1=value, C2=5)
    assert table_same and f"cell C1 {reason}, {NOT_TEXT}" == plan[0]["skipped_reason"]
    plain = tmp_path / "plain.xlsx"
    edit(tmp_path / "in.xlsx", plain, _changes(C1=value, C2=5))
    assert after == _c1(plain)


def test_an_empty_text_alone_does_not_grow_the_table(tmp_path):
    _, after, plan, table_same = _run(tmp_path, _pkg(tmp_path), C1="")
    assert plan == [] and table_same and after[1][-1][2] is None


def test_a_requested_text_replaces_a_formula_header(tmp_path):
    _, after, plan, _ = _run(tmp_path, _pkg(tmp_path, FORMULAS["no cached value"]), C1="New", C2=5)
    assert after[1][-1][2] == "New" and plan[0]["new_columns"][0]["name"] == "New"


def test_header_formula_and_data_in_two_separate_edits(tmp_path):
    first, second = tmp_path / "1.xlsx", tmp_path / "2.xlsx"
    edit(_pkg(tmp_path), first, _changes(C1='=A1&"x"'))
    edit(first, second, _changes(C2=5, C3=6), extend_tables=True)
    assert _c1(second) == _c1(first)


def test_one_bad_header_leaves_the_whole_table_alone(tmp_path):
    before, after, _, table_same = _run(tmp_path, _pkg(tmp_path, FORMULAS["no cached value"]), C2=5, D2=6)
    assert after == before and table_same
    assert 'r="D1"' not in read_part(tmp_path / "out.xlsx", SHEET1)


def test_an_array_formula_beside_the_header_is_reported_not_overwritten(tmp_path):
    src = _pkg(tmp_path, '<c r="C1"><f t="array" ref="C1:D1">A1:B1</f><v>1</v></c><c r="D1"><v>1</v></c>')
    before, after, plan, _ = _run(tmp_path, src, C2=5)
    assert after == before and "holds a formula" in plan[0]["skipped_reason"]


def test_the_command_line_says_why_the_table_was_not_extended(tmp_path, capsys):
    src = _pkg(tmp_path, FORMULAS["no cached value"])
    assert cli.main(["edit", str(src), str(tmp_path / "out.xlsx"), "--set", "S!C2=5"]) == 0
    text = capsys.readouterr().out
    assert f"table T1 (A1:B3) not extended: cell C1 holds a formula, {NOT_TEXT}" in text and "None" not in text


def test_a_malformed_header_row_is_a_clean_refusal(tmp_path, capsys):
    src = _pkg(tmp_path, '<c r="C1"><v>1</f></c>')
    assert cli.main(["edit", str(src), str(tmp_path / "out.xlsx"), "--set", "S!C2=5"]) == 1
    assert "not parseable" in capsys.readouterr().err and not (tmp_path / "out.xlsx").exists()


# --- the proof does not trust the planner -----------------------------------------


def _lying_planner(monkeypatch):
    """A planner with the 0.2.1 fault: it calls every header cell empty."""
    monkeypatch.setattr(structural, "_header_cell", lambda *a, **k: (None, None))


@pytest.mark.parametrize("c1", [*FORMULAS.values(), *TEXTS.values(), '<c r="C1" t="inlineStr"><is><t/></is></c>'])
def test_proof_refuses_a_header_written_over_a_filled_cell(tmp_path, monkeypatch, c1):
    src, out = _pkg(tmp_path, c1), tmp_path / "out.xlsx"
    _lying_planner(monkeypatch)
    with pytest.raises(SafeXLError, match=r"read-back failed at S!C1: .*was not empty"):
        edit(src, out, _changes(C2=5), extend_tables=True)
    assert not out.exists()


@pytest.mark.parametrize("value", ["=A1", "", "Mine", 7])
def test_proof_refuses_a_header_written_over_a_requested_cell(tmp_path, monkeypatch, value):
    src, out = _pkg(tmp_path), tmp_path / "out.xlsx"
    _lying_planner(monkeypatch)
    with pytest.raises(SafeXLError, match=r"read-back failed at S!C1: .*requested"):
        edit(src, out, _changes(C1=value, C2=5), extend_tables=True)
    assert not out.exists()
