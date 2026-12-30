"""Sheet names that begin or end with a space: the name is taken as given; the stripped name is only a
fallback, and only when it leaves one sheet to choose from."""
from __future__ import annotations

import pytest

from _pkg import make_package, read_part, row, sheet_xml
from safexl_mcp import cli
from safexl_mcp.salvage import salvage
from safexl_mcp.server import CellChange, stdio_edit
from safexl_mcp.verify import verify
from safexl_mcp.view import view


def _book(path, *names, formula=None):
    cells = '<c r="A1"><v>1</v></c>' + (f'<c r="B1"><f>{formula}</f></c>' if formula else "")
    return make_package(path / "in.xlsx", [(n, sheet_xml(row(1, cells) + row(2, '<c r="A2"><v>2</v></c>'))) for n in names])


def _edit(tmp_path, src, *args):
    return cli.main(["edit", str(src), str(tmp_path / "out.xlsx"), *args])


def _a1(tmp_path, sheet):
    return view(tmp_path / "out.xlsx", sheet=sheet, cell_range="A1:A1")["cells"][0]


@pytest.mark.parametrize("name", ["Dash ", " Dash", "  My Dash  ", "Dash\u00a0"])
@pytest.mark.parametrize("args, key, want", [(["--set", "{}!A1=5"], "value", 5), (["--text", "{}!A1=007"], "value", "007"),
                                             (["--formula", "{}!A1=1+1"], "formula", "1+1"), (["--sheet", "{}", "--set", "A1=5"], "value", 5)])  # fmt: skip
def test_the_exact_name_works(tmp_path, name, args, key, want):
    src = _book(tmp_path, "Other", name)
    assert _edit(tmp_path, src, *[a.replace("{}", name) for a in args]) == 0
    assert str(_a1(tmp_path, name)[key]).lstrip("=") == str(want)
    assert _a1(tmp_path, "Other")["value"] == 1


@pytest.mark.parametrize("given, hit", [("Dash", "Dash"), ("Dash ", "Dash ")])
def test_two_sheets_that_differ_by_a_space(tmp_path, given, hit):
    src = _book(tmp_path, "Dash", "Dash ")
    assert _edit(tmp_path, src, "--set", f"{given}!A1=5") == 0
    assert {n: _a1(tmp_path, n)["value"] for n in ("Dash", "Dash ")} == {"Dash": 1, "Dash ": 1, hit: 5}


def test_never_guesses_between_two(tmp_path, capsys):
    src = _book(tmp_path, "Dash", "Dash ")
    assert _edit(tmp_path, src, "--set", " Dash!A1=5") == 1
    err = capsys.readouterr().err
    assert "' Dash'" in err and "'Dash'" in err and "'Dash '" in err and not (tmp_path / "out.xlsx").exists()


@pytest.mark.parametrize("sheet, given", [("Dash", " Dash "), ("Dash ", "Dash"), (" Dash", "Dash ")])
def test_the_only_sheet_it_can_mean_is_used(tmp_path, sheet, given):
    src = _book(tmp_path, "Other", sheet)
    assert _edit(tmp_path, src, "--set", f"{given}!A1=5") == 0
    assert _a1(tmp_path, sheet)["value"] == 5


def test_both_spellings_in_one_call_are_the_same_sheet(tmp_path):
    src = _book(tmp_path, "Dash ")
    assert _edit(tmp_path, src, "--set", "Dash !A1=5", "--set", "Dash!A2=6") == 0
    assert [c["value"] for c in view(tmp_path / "out.xlsx", sheet="Dash ")["cells"]] == [5, 6]


def test_inner_spaces_and_case_are_not_ignored(tmp_path, capsys):
    src = _book(tmp_path, "My Dash ")
    for given in ("MyDash", "my dash "):
        assert _edit(tmp_path, src, "--set", f"{given}!A1=5") == 1
        assert f"sheet {given!r} not found" in capsys.readouterr().err


def test_a_missing_or_broken_file_is_reported_as_before(tmp_path, capsys):
    assert _edit(tmp_path, tmp_path / "none.xlsx", "--set", "S !A1=5") == 1
    assert "source file not found" in capsys.readouterr().err


def test_formulas_that_refer_to_such_a_sheet_survive_every_command(tmp_path):
    src = _book(tmp_path, "Dash ", "Dash", formula="SUM('Dash '!A1:A2)+Dash!A2")
    out = tmp_path / "out.xlsx"

    def formula(sheet):
        return view(out, sheet=sheet, cell_range="B1:B1")["cells"][0]["formula"].lstrip("=")

    assert _edit(tmp_path, src, "--formula", "Dash!B1='Dash '!A1*2") == 0
    assert formula("Dash") == "'Dash '!A1*2" and verify(src, out)["verdict"] == "intact"
    assert cli.main(["insert-rows", str(src), str(out), "--sheet", "Dash ", "--row", "2"]) == 0
    assert formula("Dash") == "SUM('Dash '!A1:A3)+Dash!A2"
    assert cli.main(["insert-cells", str(src), str(out), "--sheet", "Dash ", "--range", "A2:A2"]) == 0
    assert formula("Dash") == "SUM('Dash '!A1:A3)+Dash!A2"
    assert cli.main(["rename-sheet", str(src), str(out), "Dash ", "Board "]) == 0
    assert formula("Dash") == "SUM('Board '!A1:A2)+Dash!A2"


def test_the_server_takes_the_exact_name(tmp_path):
    src = _book(tmp_path, "Dash", "Dash ")
    out = tmp_path / "out.xlsx"
    assert not stdio_edit(str(src), [CellChange(sheet="Dash ", cell="A1", value=5)], output_path=str(out)).is_error
    assert _a1(tmp_path, "Dash ")["value"] == 5 and _a1(tmp_path, "Dash")["value"] == 1


def test_salvage_sees_an_edit_that_only_moves_a_formula_to_the_other_sheet(tmp_path):
    src = _book(tmp_path, "Dash", "Dash ", formula="Dash!A2")
    assert _edit(tmp_path, src, "--formula", "Dash!B1='Dash '!A2") == 0
    r = salvage(src, tmp_path / "out.xlsx", tmp_path / "s.xlsx", force=True)
    assert [(a["sheet"], a["ref"]) for a in r["applied"]] == [("Dash", "B1")]
    assert view(tmp_path / "s.xlsx", sheet="Dash", cell_range="B1:B1")["cells"][0]["formula"].lstrip("=") == "'Dash '!A2"
