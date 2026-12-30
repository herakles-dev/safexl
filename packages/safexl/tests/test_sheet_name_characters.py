"""Sheet names with characters that XML escapes (& < > and quotes) work in every command."""
from __future__ import annotations

import re
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import pytest

from _pkg import NS_MAIN, make_package, read_part, sheet_xml
from safexl_mcp import cli
from safexl_mcp.salvage import salvage
from safexl_mcp.server import CellChange, stdio_edit
from safexl_mcp.verify import verify
from safexl_mcp.view import view

NAMES = ["R&D", "a<b", "a>b", 'Q"1', "It's", "P&amp;L", "R&D "]


def _book(path, name, raw_gt=False):
    """The sheet ``name`` (A1:A5) and one, "Other", that refers to it from a cell, a rule, a link and a defined name."""
    q = "'" + name.replace("'", "''") + "'"
    attr = escape(name, {'"': "&quot;"})
    link = escape(f"{q}!A5", {'"': "&quot;"})
    if raw_gt:
        attr, link = attr.replace("&gt;", ">"), link.replace("&gt;", ">")
    body = "".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in range(1, 6))
    other = f'<row r="1"><c r="A1"><f>SUM({escape(q)}!A1:A5)+LEN("{escape(name.replace(chr(34), chr(34) * 2))}!A5")</f></c></row>'
    after = (
        f'<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>{escape(q)}!$A$1:$A$5</formula1></dataValidation>'
        f'</dataValidations><hyperlinks><hyperlink ref="A1" location="{link}"/></hyperlinks>'
    )
    names = f'<definedNames><definedName name="N">{escape(q)}!$A$5</definedName></definedNames>'
    return make_package(path / "in.xlsx", [(attr, sheet_xml(body)), ("Other", sheet_xml(other, after_data=after))], defined_names=names)


def _refs(path):
    """Every reference to the sheet, as text"""
    ns = f"{{{NS_MAIN}}}"
    other = ET.fromstring(read_part(path, "xl/worksheets/sheet2.xml"))
    wb = ET.fromstring(read_part(path, "xl/workbook.xml"))
    return [other.find(f".//{ns}f").text.split("+LEN")[0], other.find(f".//{ns}formula1").text,
            other.find(f".//{ns}hyperlink").get("location"), wb.find(f".//{ns}definedName").text]  # fmt: skip


def _expect(name, last):
    q = name if re.fullmatch(r"\w+", name) else "'" + name.replace("'", "''") + "'"
    return [f"SUM({q}!A1:A{last})", f"{q}!$A$1:$A${last}", f"{q}!A{last}", f"{q}!$A${last}"]


@pytest.mark.parametrize("raw_gt", [False, True])
@pytest.mark.parametrize("name", NAMES)
def test_every_command_takes_the_name(tmp_path, name, raw_gt):
    src, out = _book(tmp_path, name, raw_gt), tmp_path / "out.xlsx"

    def run(cmd, *args):
        assert cli.main([cmd, str(src), str(out), *args]) == 0
        assert verify(src, out)["verdict"] == "intact"

    run("edit", "--set", f"{name}!A1=7")
    assert view(out, sheet=name)["cells"][0]["value"] == 7 and _refs(out) == _expect(name, 5)
    assert not stdio_edit(str(src), [CellChange(sheet=name, cell="A1", value=8)], output_path=str(out), overwrite=True).is_error
    assert view(out, sheet=name)["cells"][0]["value"] == 8
    run("insert-rows", "--sheet", name, "--row", "3")
    assert _refs(out) == _expect(name, 6)
    run("insert-cells", "--sheet", name, "--range", "A3:A4")
    assert _refs(out) == _expect(name, 7)
    run("rename-sheet", name, "Plain")
    assert _refs(out) == _expect("Plain", 5)
    run("rename-sheet", "Other", "S&T")
    run("add-sheet", "Q&A")
    with zipfile.ZipFile(out) as z:
        tags = [el.attrib for el in ET.fromstring(z.read("xl/workbook.xml")).iter(f"{{{NS_MAIN}}}sheet")]
    assert [t["name"] for t in tags] == [name, "Other", "Q&A"] and len({t["sheetId"] for t in tags}) == 3
    assert cli.main(["add-sheet", str(src), str(out), name]) == 1


@pytest.mark.parametrize("name", NAMES)
def test_salvage_takes_the_name(tmp_path, name):
    src, out = _book(tmp_path, name), tmp_path / "out.xlsx"
    assert cli.main(["edit", str(src), str(out), "--set", f"{name}!A1=7"]) == 0
    r = salvage(src, out, tmp_path / "s.xlsx", force=True)
    assert [(a["sheet"], a["ref"]) for a in r["applied"]] == [(name, "A1")]


def test_the_escaped_spelling_is_not_the_name(tmp_path, capsys):
    assert cli.main(["edit", str(_book(tmp_path, "R&D")), str(tmp_path / "o.xlsx"), "--set", "R&amp;D!A1=1"]) == 1
    assert "not found" in capsys.readouterr().err


def test_a_quote_mark_in_the_name_does_not_hide_the_next_reference(tmp_path):
    from safexl_mcp.refs import shift_rows_in_formula

    assert shift_rows_in_formula("'Q\"1'!Rate*'Q\"1'!A5", None, 'Q"1', 3, 1) == "'Q\"1'!Rate*'Q\"1'!A6"
