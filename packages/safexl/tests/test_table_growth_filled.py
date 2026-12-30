"""A table grows only into cells that were empty before the edit: rewriting an old cell, or writing into a row
or column that already holds something, leaves the table's range alone and says so."""
from __future__ import annotations

import re

import pytest

from _pkg import NS_MAIN, make_package, read_part, sheet_xml
from safexl_mcp import cli, edit
from safexl_mcp.server import CellChange, http_edit, stdio_edit
from safexl_mcp.structural import plan_table_extensions


def _table(name="T", ref="A1:B3", cols=("Item", "Amt"), tid=1, attrs=""):
    c = "".join(f'<tableColumn id="{i}" name="{n}"/>' for i, n in enumerate(cols, 1))
    return (
        f'<table xmlns="{NS_MAIN}" id="{tid}" name="{name}" displayName="{name}" ref="{ref}"{attrs}>'
        f'<tableColumns count="{len(cols)}">{c}</tableColumns></table>'
    )


def _cell(ref, v):
    if isinstance(v, str) and v.startswith("<c"):
        return v
    if isinstance(v, str) and v.startswith("="):
        return f'<c r="{ref}"><f>{v[1:]}</f></c>'
    if isinstance(v, str):
        return f'<c r="{ref}" t="inlineStr"><is><t>{v}</t></is></c>'
    return f'<c r="{ref}"><v>{v}</v></c>'


BASE = {"A1": "Item", "B1": "Amt", "A2": "a", "B2": 10, "A3": "b", "B3": 20, "D2": "=SUM(T[Amt])"}


def _book(path, cells=None, tables=None, sst=None):
    rows: dict[int, list[str]] = {}
    merged = {**BASE, **(cells or {})}
    for ref in sorted(merged, key=lambda r: (int(re.sub(r"\D", "", r)), len(r), r)):
        rows.setdefault(int(re.sub(r"\D", "", ref)), []).append(_cell(ref, merged[ref]))
    body = "".join(f'<row r="{n}">{"".join(cs)}</row>' for n, cs in rows.items())
    tables = tables or [_table()]
    parts = {f"xl/tables/table{i}.xml": t for i, t in enumerate(tables, 1)}
    if sst is not None:
        parts["xl/sharedStrings.xml"] = f'<sst xmlns="{NS_MAIN}">' + "".join(f"<si><t>{s}</t></si>" for s in sst) + "</sst>"
    return make_package(
        path / "in.xlsx", [("S", sheet_xml(body))], extra_parts=parts,
        sheet_rels={1: [("table", f"../tables/table{i}.xml") for i in range(1, len(tables) + 1)]},
    )  # fmt: skip


def _run(tmp_path, capsys, src, *args):
    """(table refs after, output lines about tables)"""
    out = tmp_path / "out.xlsx"
    assert cli.main(["edit", str(src), str(out), *args]) == 0
    lines = [x for x in capsys.readouterr().out.splitlines() if x.startswith("table ")]
    refs = []
    for i in (1, 2):
        try:
            refs.append(re.search(r'<table\b[^>]*\sref="([^"]+)"', read_part(out, f"xl/tables/table{i}.xml")).group(1))
        except KeyError:
            break
    return refs, lines


def test_rewriting_the_total_under_a_table_does_not_grow_it(tmp_path, capsys):
    src = _book(tmp_path, {"B4": "=SUM(B2:B3)"})
    refs, lines = _run(tmp_path, capsys, src, "--formula", "S!B4=SUM(B2:B3)*1")
    assert refs == ["A1:B3"]
    assert lines == ["table T (A1:B3) not extended: cell B4 already had content, so row 4 was not added to the table"]
    assert read_part(tmp_path / "out.xlsx", "xl/tables/table1.xml") == read_part(src, "xl/tables/table1.xml")


@pytest.mark.parametrize("sheet_cell", ["A4", "B4"])
def test_a_partly_filled_row_is_not_taken_in(tmp_path, capsys, sheet_cell):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"B4": "=SUM(B2:B3)"}), "--set", f"S!{sheet_cell}=5")
    assert refs == ["A1:B3"] and len(lines) == 1 and "cell B4 already had content" in lines[0]


@pytest.mark.parametrize("filled", ["C2", "C3"])
def test_a_partly_filled_column_is_not_taken_in(tmp_path, capsys, filled):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {filled: 7}), "--set", "S!C1=New", "--set", "S!C2=1")
    assert refs == ["A1:B3"]
    assert lines == [f"table T (A1:B3) not extended: cell {filled} already had content, so column C was not added to the table"]
    assert "Column1" not in read_part(tmp_path / "out.xlsx", "xl/worksheets/sheet1.xml")


def test_rewriting_an_old_heading_beside_a_table_does_not_grow_it(tmp_path, capsys):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"C1": "Notes"}), "--set", "S!C1=Remarks")
    assert refs == ["A1:B3"] and len(lines) == 1 and "cell C1 already had content" in lines[0]


def test_new_data_under_an_old_heading_still_grows(tmp_path, capsys):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"C1": "Notes"}), "--set", "S!C2=1")
    assert refs == ["A1:C3"] and "extended A1:B3 -> A1:C3" in lines[0]


def test_a_headerless_table_has_no_heading_exception(tmp_path, capsys):
    src = _book(tmp_path, {"C1": 3}, [_table(attrs=' headerRowCount="0"')])
    refs, lines = _run(tmp_path, capsys, src, "--set", "S!C2=1")
    assert refs == ["A1:B3"] and "cell C1 already had content" in lines[0]


@pytest.mark.parametrize("args, ref", [(["--set", "S!A4=c", "--set", "S!B4=30"], "A1:B4"),
                                       (["--set", "S!C1=New", "--set", "S!C2=1"], "A1:C3"),
                                       (["--set", "S!A4=c", "--set", "S!B5=1", "--set", "S!C5=1"], "A1:C5")])  # fmt: skip
def test_empty_neighbours_still_grow_the_table(tmp_path, capsys, args, ref):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path), *args)
    assert refs == [ref] and len([x for x in lines if "not extended" in x]) == 0


@pytest.mark.parametrize("blank", ['<c r="B4" s="1"/>', '<c r="B4" s="1"></c>', '<c r="B4" s="1"><!-- x --></c>', '<c r="B4"><v></v></c>',
                                   '<c r="B4" t="inlineStr"><is><t></t></is></c>', '<c r="B4" t="s"><v>0</v></c>'])  # fmt: skip
def test_formatting_and_cleared_cells_are_empty(tmp_path, capsys, blank):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"B4": blank}, sst=[""]), "--set", "S!A4=c", "--set", "S!B4=30")
    assert refs == ["A1:B4"] and len(lines) == 1


@pytest.mark.parametrize("full", ['<c r="B4" t="s"><v>1</v></c>', '<c r="B4" t="e"><v>#N/A</v></c>',
                                  '<c r="B4"><v>0</v></c>', '<c r="B4" t="str"><f>""</f><v></v></c>', "<c r='B4' t='b'><v>0</v></c>",
                                  '<c r="B4"><f t="shared" si="0"/></c>', '<c r="B4" t="inlineStr"><is><t><![CDATA[x]]></t></is></c>'])  # fmt: skip
def test_every_kind_of_content_counts(tmp_path, capsys, full):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"B4": full}, sst=["", "x"]), "--set", "S!A4=c")
    assert refs == ["A1:B3"] and "cell B4 already had content" in lines[0]


def test_cells_without_positions_are_counted_where_they_are(tmp_path, capsys):
    src = _book(tmp_path, {"A4": '<c s="0"/>', "B4": "<c><f>SUM(B2:B3)</f></c>"})
    refs, _ = _run(tmp_path, capsys, src, "--set", "S!A4=c")
    assert refs == ["A1:B3"]


def test_new_row_and_an_old_cell_below_it_in_one_call(tmp_path, capsys):
    src = _book(tmp_path, {"B5": "=SUM(B2:B4)"})
    refs, lines = _run(tmp_path, capsys, src, "--set", "S!A4=c", "--set", "S!B4=30", "--formula", "S!B5=SUM(B2:B4)*1")
    assert refs == ["A1:B4"]
    assert lines == [
        "table T extended A1:B3 -> A1:B4",
        "table T (A1:B4) not extended: cell B5 already had content, so row 5 was not added to the table",
    ]


def test_new_row_and_an_old_cell_inside_the_table_in_one_call(tmp_path, capsys):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path), "--set", "S!B2=11", "--set", "S!A4=c")
    assert refs == ["A1:B4"] and lines == ["table T extended A1:B3 -> A1:B4"]


def test_a_new_row_is_checked_over_the_new_columns_too(tmp_path, capsys):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"C4": "old"}), "--set", "S!A4=c", "--set", "S!C2=1")
    assert refs == ["A1:C3"] and "cell C4 already had content, so row 4" in lines[1]


def test_content_outside_the_table_columns_does_not_stop_a_new_row(tmp_path, capsys):
    refs, _ = _run(tmp_path, capsys, _book(tmp_path, {"E4": "note"}), "--set", "S!A4=c")
    assert refs == ["A1:B4"]


def test_totals_row(tmp_path, capsys):
    src = _book(tmp_path, {"A4": "Total", "B4": "=SUBTOTAL(109,T[Amt])"}, [_table(ref="A1:B4", attrs=' totalsRowCount="1"')])
    assert _run(tmp_path, capsys, src, "--formula", "S!B4=SUBTOTAL(109,T[Amt])*1") == (["A1:B4"], [])
    assert _run(tmp_path, capsys, src, "--set", "S!A5=x") == (["A1:B4"], [])
    refs, lines = _run(tmp_path, capsys, src, "--set", "S!C1=New", "--set", "S!C2=1")
    assert refs == ["A1:C4"] and "extended" in lines[0]
    (tmp_path / "b").mkdir()
    src = _book(tmp_path / "b", {"A4": "Total", "C4": "old"}, [_table(ref="A1:B4", attrs=' totalsRowCount="1"')])
    refs, lines = _run(tmp_path, capsys, src, "--set", "S!C2=1")
    assert refs == ["A1:B4"] and "cell C4 already had content" in lines[0]


def test_several_tables_in_one_call_are_judged_one_by_one(tmp_path, capsys):
    cells = {"D2": '<c r="D2" s="0"/>', "F1": "K", "G1": "V", "F2": "k", "G2": 1, "B4": "=SUM(B2:B3)"}
    src = _book(tmp_path, cells, [_table(), _table("U", "F1:G2", ("K", "V"), 2)])
    refs, lines = _run(tmp_path, capsys, src, "--formula", "S!B4=SUM(B2:B3)*1", "--set", "S!F3=l", "--set", "S!G3=2")
    assert refs == ["A1:B3", "F1:G3"]
    assert sorted(x.split(" (")[0] for x in lines) == ["table T", "table U extended F1:G2 -> F1:G3"]


def test_editing_the_table_next_door_neither_grows_nor_fails(tmp_path, capsys):
    cells = {"C1": "K", "D1": "V", "C2": "k", "D2": 1}
    src = _book(tmp_path, cells, [_table(), _table("U", "C1:D3", ("K", "V"), 2)])
    refs, _ = _run(tmp_path, capsys, src, "--set", "S!C2=z")
    assert refs == ["A1:B3", "C1:D3"]


def test_the_server_reports_it_the_same_way(tmp_path):
    import base64

    src = _book(tmp_path, {"B4": "=SUM(B2:B3)"})
    change = [CellChange(sheet="S", cell="B4", formula="=SUM(B2:B3)*1")]
    out = tmp_path / "out.xlsx"
    for body in (
        stdio_edit(str(src), change, output_path=str(out)).structured_content,
        http_edit(base64.b64encode(src.read_bytes()).decode(), change).structured_content,
    ):
        assert [(t["new_ref"], t["skipped_reason"]) for t in body["tables_extended"]] == [
            (None, "cell B4 already had content, so row 4 was not added to the table")
        ]
    assert 'ref="A1:B3"' in read_part(out, "xl/tables/table1.xml")


def test_many_rows_beside_a_filled_column_stay_fast(tmp_path):
    import time

    n = 4000
    src = _book(tmp_path, {f"C{n}": "old", "D2": '<c r="D2"/>'})
    changes = [{"sheet": "S", "cell": f"{c}{r}", "value": r} for r in range(4, n) for c in "ABC"]
    start = time.perf_counter()
    plan = plan_table_extensions(src, changes)
    assert time.perf_counter() - start < 5
    assert plan[0]["new_ref"] == f"A1:C{n - 1}"
    edit(src, tmp_path / "o.xlsx", changes, extend_tables=True)


def test_a_rewritten_heading_does_not_stop_a_column_that_a_new_row_brings_in(tmp_path, capsys):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"C1": "Notes"}), "--set", "S!C1=Remarks", "--set", "S!A4=c", "--set", "S!C4=9")
    assert refs == ["A1:C4"] and lines == ['table T extended A1:B3 -> A1:C4 (new column "Remarks")']


def test_a_rewritten_heading_alone_is_still_reported_after_new_rows(tmp_path, capsys):
    refs, lines = _run(tmp_path, capsys, _book(tmp_path, {"C1": "Notes"}), "--set", "S!C1=Remarks", "--set", "S!A4=c")
    assert refs == ["A1:B4"] and "cell C1 already had content, so column C" in lines[1]


def test_a_single_space_is_content(tmp_path, capsys):
    src = _book(tmp_path, {"B4": '<c r="B4" t="inlineStr"><is><t xml:space="preserve"> </t></is></c>'})
    refs, lines = _run(tmp_path, capsys, src, "--set", "S!A4=c")
    assert refs == ["A1:B3"] and "cell B4 already had content" in lines[0]


# --- formulas never decide about growth; a new total in the table is only pointed out ---

NOTE = (
    "note: B4 is now a row of table T, so formulas that add up T[Amt] now include it; to keep a total outside the table, "
    "start again from the original file and write the total in a separate edit with --no-extend-tables"
)


def _notes(tmp_path, capsys, src, *args):
    out = tmp_path / "out.xlsx"
    assert cli.main(["edit", str(src), str(out), *args]) == 0
    ref = re.search(r'<table\b[^>]*\sref="([^"]+)"', read_part(out, "xl/tables/table1.xml")).group(1)
    return ref, [x for x in capsys.readouterr().out.splitlines() if x.startswith("note: ")]


@pytest.mark.parametrize("formula", [
    "SUM(B2:B3)", "sum( $B$2 : B$3 )", "SUM(B3:B2)", "SUM(S!B2:B3)", "SUBTOTAL(109,B2:B3)", "AVERAGE(B2:B3)", "COUNT(B2:B3)", "COUNTA(B2:B3)",
    "MIN(B2:B3)", "MAX(B2:B3)", "SUM(T[Amt])", "SUBTOTAL(9,t[amt])",
])  # fmt: skip
def test_a_new_total_joins_the_table_and_is_pointed_out(tmp_path, capsys, formula):
    assert _notes(tmp_path, capsys, _book(tmp_path), "--set", "S!A4=Total", "--formula", f"S!B4={formula}") == ("A1:B4", [NOTE])


@pytest.mark.parametrize("formula", [
    "B3*1.1", "SUM(B2:B3)*1.2", "SUM(A2:A3)", "SUM(A2:B3)", "SUM(B3:B3)", "SUM(B1:B3)", "SUM(B2:B4)", "SUM(B:B)", "SUM(Other!B2:B3)", "SUM(U[Amt])",
    "SUM(T[Item])", "SUM(T)", "SUM(T[@])", "T[@Amt]", "PRODUCT(B2:B3)", "MAX(B2:B3)+1", '"SUM(B2:B3)"', "SUM(B2:B3)+SUM(B2:B3)", "SUM(OFFSET(B4,-2,0,2,1))",
])  # fmt: skip
def test_any_other_formula_joins_without_a_note(tmp_path, capsys, formula):
    assert _notes(tmp_path, capsys, _book(tmp_path), "--set", "S!A4=c", "--formula", f"S!B4={formula}") == ("A1:B4", [])


@pytest.mark.parametrize("formula", ["SUM(T)", "SUM(T[@])", "SUM(T[New])", "SUM(B2:B3)", "SUM(OFFSET(T[[#This Row],[New]],-1,0),T[[#This Row],[Amt]])"])
def test_a_formula_column_grows_whatever_it_refers_to(tmp_path, capsys, formula):
    assert _notes(tmp_path, capsys, _book(tmp_path), "--set", "S!C1=New", "--formula", f"S!C2={formula}") == ("A1:C3", [])


def test_a_column_name_with_brackets(tmp_path, capsys):
    src = _book(tmp_path, {"B1": "Amt (USD) [#1]"}, [_table(cols=("Item", "Amt (USD) [#1]"))])
    assert len(_notes(tmp_path, capsys, src, "--formula", "S!B4=SUM(T[Amt (USD) '['#1']])")[1]) == 1
    assert _notes(tmp_path, capsys, src, "--formula", "S!B4=SUM(T[Amt (USD) '['#1']])+SUM(T[Amt (USD) '['#1']])") == ("A1:B4", [])


def test_no_note_without_growth(tmp_path, capsys):
    total = ["--set", "S!A4=Total", "--formula", "S!B4=SUM(B2:B3)"]
    assert _notes(tmp_path, capsys, _book(tmp_path), *total, "--no-extend-tables") == ("A1:B3", [])
    assert _notes(tmp_path, capsys, _book(tmp_path, {"B4": "=SUM(B2:B3)"}), *total) == ("A1:B3", [])
    assert _notes(tmp_path, capsys, _book(tmp_path), "--formula", "S!B3=SUM(B1:B2)", "--formula", "S!B2=SUM(T[Amt])") == ("A1:B3", [])


def test_a_note_for_a_total_after_new_rows_and_in_a_new_column(tmp_path, capsys):
    ref, notes = _notes(tmp_path, capsys, _book(tmp_path), "--set", "S!A4=c", "--set", "S!B4=30", "--set", "S!C1=New", "--set", "S!C2=1",
                        "--formula", "S!B5=SUM(B2:B4)", "--formula", "S!C5=SUM(C2:C4)")  # fmt: skip
    assert ref == "A1:C5" and [n.split(";")[0].split(" ", 2)[1] for n in notes] == ["B5", "C5"] and "T[New]" in notes[1]


def test_the_server_points_it_out_in_a_field_of_its_own(tmp_path):
    import base64

    src, out = _book(tmp_path), tmp_path / "out.xlsx"
    change = [CellChange(sheet="S", cell="B4", formula="=SUM(B2:B3)")]
    data = base64.b64encode(src.read_bytes()).decode()
    for body in (stdio_edit(str(src), change, output_path=str(out)).structured_content, http_edit(data, change).structured_content):
        assert body["table_notes"] == [NOTE.removeprefix("note: ").replace("--no-extend-tables", "extend_tables=false")]
        assert body["tables_extended"] == [{"table": "T", "sheet": "S", "old_ref": "A1:B3", "new_ref": "A1:B4", "new_columns": []}]
    body = stdio_edit(str(src), change, output_path=str(out), overwrite=True, extend_tables=False).structured_content
    assert body["table_notes"] == [] and 'ref="A1:B3"' in read_part(out, "xl/tables/table1.xml")


def test_only_the_cells_that_matter_are_read(tmp_path, monkeypatch):
    """The sheet is not parsed as a whole to decide about a table (it was, and took a third of the time)."""
    from safexl_mcp import structural

    n, seen = 2000, []
    src = _book(tmp_path, {f"A{r}": r for r in range(5, n)})
    real = structural._parsed
    monkeypatch.setattr(structural, "_parsed", lambda xml, part: seen.append(len(xml)) or real(xml, part))
    plan_table_extensions(src, [{"sheet": "S", "cell": "C2", "value": 1}, {"sheet": "S", "cell": "A4", "value": 1}])
    assert sum(seen) < 5000
