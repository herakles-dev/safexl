"""Shared formulas: which cell is the first one, and an independent check of every expansion
(openpyxl's Translator, which shares no code with SafeXL)."""
from __future__ import annotations

import itertools
import random
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

import pytest
from openpyxl.formula.translate import Translator

from safexl_mcp import SafeXLError, edit
from _pkg import NS_MAIN, make_package, read_part, sheet_xml

SHEET1 = "xl/worksheets/sheet1.xml"


def _formulas(path):
    root = ET.fromstring(read_part(path, SHEET1))
    return {
        c.get("r"): (f.get("t"), f.text)
        for c in root.iter(f"{{{NS_MAIN}}}c")
        if (f := c.find(f"{{{NS_MAIN}}}f")) is not None
    }


def _group(first, *rest):
    cells = [first, *rest]
    return "".join(f'<row r="{i}"><c r="B{i}">{f}<v>1</v></c></row>' for i, f in enumerate(cells, start=2))


def _edit(tmp_path, rows, **cells):
    src, out = make_package(tmp_path / "in.xlsx", [("S", sheet_xml(rows))]), tmp_path / "out.xlsx"
    edit(src, out, [{"sheet": "S", "cell": r, "value": v} for r, v in cells.items()])
    return _formulas(out)


FIRST = '<f t="shared" ref="B2:B4" si="0">A2</f>'
POINTER = '<f t="shared" si="0"/>'


@pytest.mark.parametrize("dependent", [POINTER, '<f t="shared" si="0"></f>', '<f t="shared" si="0">A3</f>', '<f si="0" t="shared" ></f >'])
def test_a_dependent_in_any_spelling_can_be_overwritten(tmp_path, dependent):
    after = _edit(tmp_path, _group(FIRST, dependent, POINTER), B3=5)
    assert after == {"B2": ("shared", "A2"), "B4": ("shared", None)}


@pytest.mark.parametrize("dependent", ['<f t="shared" si="0"></f>', '<f t="shared" si="0">A3</f>'])
def test_a_dependent_in_any_spelling_is_expanded(tmp_path, dependent):
    assert _edit(tmp_path, _group(FIRST, dependent, POINTER), B2=5) == {"B3": (None, "A3"), "B4": (None, "A4")}


def test_a_group_with_no_ref_is_led_by_the_first_cell_with_text(tmp_path):
    rows = _group('<f t="shared" si="0">A2</f>', POINTER, '<f t="shared" si="0">A4</f>')
    assert _edit(tmp_path, rows, B2=5) == {"B3": (None, "A3"), "B4": (None, "A4")}
    assert _edit(tmp_path, rows, B4=5) == {"B2": ("shared", "A2"), "B3": ("shared", None)}


def test_a_group_defined_twice_is_still_refused_when_a_definition_goes(tmp_path):
    with pytest.raises(SafeXLError, match="ambiguous"):
        _edit(tmp_path, _group(FIRST, POINTER, '<f t="shared" ref="B4:B5" si="0">A4*2</f>', POINTER), B2=5)


# --- expansion against openpyxl ----------------------------------------------------

ATOMS = """A5 $A5 A$5 $A$5 A5:B9 $A$5:B9 A5:B$6 A:A $A:B 5:5 $5:6 C5:C6 B5# @A5 {1,2;3,4} TRUE #N/A #REF! 1E5 1.5E+5 50%
Data!A5 Data!$A5:B9 Data!A:A Data!5:5 Data_1!A5 Data.1!A5 'My_Sheet'!A5 'My_Sheet'!A5:B7 'It''s'!A5 'Q1:Q3'!A5 Jan:Feb!A5
[1]Data!A5 [1]Data!A5:B6 '[1]My_Data'!A5 [1]!Rate Data!Rate 'Q1_A2'!Rate Rate_1 Tax2024 _A5 A5_x A5.B x.A5 AAAA5 XFE5 Größe5
Is?A5 A5?x Is?A5?B6 \\A5 a\\B5 Tbl[Col] Tbl[[#This_Row],[A5]] Tbl[@A5] Tbl[[#All],[A5]:[B6]] Tbl['[A5']] "A5" "say_""A5""" "it's_A5" """"
LOG10(A5) ATAN2(A5,B5) BIN2DEC(A5) _xlfn.XLOOKUP(A5,B:B,C:C) _xlfn.STDEV.S(A5:A9) INDEX(A:A,B5) A5:INDEX(B:B,3) A5:Data!B9
Data!A5:Data!B9 IF(A5="'",B5,"x'A5") HYPERLINK("#A5",A5) INDIRECT("A"&A5) _xlfn.LET(_xlpm.x,A5,_xlpm.x+1) R5 a5 LOG10""".split()
OPS = ["+", "-", "*", "/", "&", "=", "<>", ">=", "^", ","]

# Where openpyxl is the one that is wrong, with the right answers worked out by hand:
# {atom: (one row down, one column right)}
OPENPYXL_WRONG = {
    "B5#": ("B6#", "C5#"),  # openpyxl cannot read the spill operator
    "@A5": ("@A6", "@B5"),  # it takes @A5 for a name
    "[1]!Rate": ("[1]!Rate", "[1]!Rate"),  # it drops the prefix in front of a defined name
    "Data!Rate": ("Data!Rate", "Data!Rate"),
    "'Q1_A2'!Rate": ("'Q1_A2'!Rate", "'Q1_A2'!Rate"),
    "XFE5": ("XFE5", "XFE5"),  # columns end at XFD, so this is a name, which it shifts
    "A5:INDEX(B:B,3)": ("A6:INDEX(B:B,3)", "B5:INDEX(C:C,3)"),  # it leaves the start of a mixed range behind
    "A5:Data!B9": ("A6:Data!B10", "B5:Data!C9"),
    "Data!A5:Data!B9": ("Data!A6:Data!B10", "Data!B5:Data!C9"),
}


def _origin_and_target(i):
    return f"D{10 * i + 1}", [f"D{10 * i + 2}", f"E{10 * i + 1}", f"F{10 * i + 4}"]


def _expand(tmp_path, formulas):
    """[(formula, first cell, dependent, what SafeXL wrote there)] with every group overwritten in one edit."""
    rows, changes, where = {}, [], []
    for i, formula in enumerate(formulas):
        first, deps = _origin_and_target(i)
        for ref in (first, *deps):
            f = f'<f t="shared" ref="{first}:F{10 * i + 4}" si="{i}">{escape(formula)}</f>' if ref == first else f'<f t="shared" si="{i}"/>'
            rows.setdefault(int(ref[1:]), []).append((ref, f'<c r="{ref}">{f}<v>1</v></c>'))
            if ref != first:
                where.append((formula, first, ref))
        changes.append({"sheet": "S", "cell": first, "value": 0})
    body = "".join(f'<row r="{r}">{"".join(c for _, c in sorted(cells))}</row>' for r, cells in sorted(rows.items()))
    src, out = make_package(tmp_path / "in.xlsx", [("S", sheet_xml(body))]), tmp_path / "out.xlsx"
    edit(src, out, changes)
    after = _formulas(out)
    return [(f, first, ref, after[ref][1]) for f, first, ref in where]


def _by_openpyxl(formula, first, ref):
    return Translator("=" + formula, origin=first).translate_formula(ref)[1:]


def test_every_reference_form_against_openpyxl(tmp_path):
    rows = _expand(tmp_path, ATOMS)
    assert {r for r in rows if r[0] not in OPENPYXL_WRONG and r[3] != _by_openpyxl(*r[:3])} == set()
    for formula, (down, right) in OPENPYXL_WRONG.items():
        assert [r[3] for r in rows if r[0] == formula][:2] == [down, right]


def test_generated_formulas_against_openpyxl(tmp_path):
    rng = random.Random(7)
    atoms = [a for a in ATOMS if a not in OPENPYXL_WRONG]
    formulas = []
    for _ in range(3000):
        parts = [rng.choice(atoms) for _ in range(rng.randint(2, 5))]
        parts = [f"SUM({p},{rng.choice(atoms)})" if rng.random() < 0.2 else p for p in parts]
        ops = [rng.choice(OPS[:-1]) for _ in parts[1:]] + [""]
        formulas.append("".join(itertools.chain.from_iterable(zip(parts, ops))))
    bad = [r for r in _expand(tmp_path, formulas) if r[3] != _by_openpyxl(*r[:3])]
    assert not bad, (len(bad), bad[:5])
