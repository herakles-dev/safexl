"""Random sheets that mix every legal cell spelling, random edits, and a checker that shares
nothing with the engine: only the edited cells may differ."""
from __future__ import annotations

import random
import zipfile
from xml.sax import make_parser
from xml.sax.handler import ContentHandler, feature_namespaces
import io

import pytest

from safexl_mcp import edit
from _pkg import make_package, sheet_xml

COLS = ["A", "B", "C", "D", "E", "F", "Z", "AA", "AB"]


class _Grid(ContentHandler):
    """{(row, col): [attributes, [(child element, attributes, text)...]]}, rows and cells numbered by hand."""

    def __init__(self):
        super().__init__()
        self.cells, self.rows, self.row, self.col, self.stack = {}, [], 0, 0, []

    def startElement(self, name, attrs):
        a = dict(attrs)
        if name == "row":
            self.row, self.col = int(a.pop("r", self.row + 1)), 0
            self.rows.append((self.row, tuple(sorted(a.items()))))
        elif name == "c" and not self.stack:
            ref = a.pop("r", None)
            self.col = self.col + 1 if ref is None else COLS.index(ref.rstrip("0123456789")) + 1
            assert ref is None or ref.endswith(str(self.row))
            key = (self.row, self.col)
            assert not self.cells or key > max(self.cells), f"cell {key} is out of order"
            self.cells[key] = [a, []]
            self.stack.append(name)
        elif self.stack:
            self.cells[(self.row, self.col)][1].append([name, a, ""])
            self.stack.append(name)

    def characters(self, text):
        if len(self.stack) > 1:
            self.cells[(self.row, self.col)][1][-1][2] += text

    def endElement(self, name):
        if self.stack:
            self.stack.pop()


def _grid(path) -> _Grid:
    g = _Grid()
    p = make_parser()
    p.setFeature(feature_namespaces, False)
    p.setContentHandler(g)
    with zipfile.ZipFile(path) as z:
        p.parse(io.BytesIO(z.read("xl/worksheets/sheet1.xml")))
    return g


def _tag(rng, name, attrs, body):
    attrs = list(attrs)
    rng.shuffle(attrs)
    out = "<" + name
    for k, v in attrs:
        q = rng.choice("\"\"\"'")
        out += rng.choice([" ", " ", "  ", "\n"]) + k + rng.choice(["=", "=", " = "]) + q + v + q
    if not body and rng.random() < 0.8:
        return out + rng.choice(["/>", " />"])
    return out + rng.choice([">", ">", " >"]) + body + f"</{name}" + rng.choice([">", ">", " >"])


def _random_sheet(rng) -> str:
    rows, prev_row = "", 0
    for r in sorted(rng.sample(range(1, 16), rng.randint(1, 9))):
        cells, prev = "", 0
        for c in sorted(rng.sample(range(1, len(COLS) + 1), rng.randint(0, 6))):
            attrs = [("s", str(rng.randint(1, 9)))] if rng.random() < 0.6 else []
            follows = c == prev + 1 and COLS[c - 1] != "Z"  # COLS has a gap before Z
            if not follows or rng.random() < 0.9:  # else the position is left out, which means "the next one"
                attrs.append(("r", f"{COLS[c - 1]}{r}"))
            if rng.random() < 0.1:
                attrs.append((rng.choice(["cm", "vm"]), "1"))
            if rng.random() < 0.1:
                attrs.append(("xx", "a>b /"))
            kind = rng.random()
            body = ""
            if kind < 0.2:
                body = f"<v>{rng.randint(0, 999)}</v>"
            elif kind < 0.35:
                body = f"<f>{COLS[c - 1]}{r + 1}*2</f><v>{rng.randint(0, 9)}</v>"
            elif kind < 0.5:
                attrs.append(("t", "inlineStr"))
                body = '<is><t xml:space="preserve"> s="4" r="B2" /&gt; &amp; </t></is>'
            if rng.random() < 0.1:
                body = f'<!-- <c r="{COLS[c - 1]}{r}"/></c></row> -->' + body
            cells += _tag(rng, "c", attrs, body) + rng.choice(["", "", "\n"])
            prev = c
        attrs = [("ht", "20")] if rng.random() < 0.3 else []
        if r != prev_row + 1 or rng.random() < 0.9:
            attrs.append(("r", str(r)))
        rows += _tag(rng, "row", attrs, cells) + rng.choice(["", '<!-- <row r="3"/> -->', "\n"])
        prev_row = r
    return rows


@pytest.mark.parametrize("seed", range(150))
def test_random_edits_change_only_their_targets(tmp_path, seed):
    rng = random.Random(seed)
    src = make_package(tmp_path / "in.xlsx", [("S", sheet_xml(_random_sheet(rng)))])
    out = tmp_path / "out.xlsx"
    before = _grid(src)
    # Half of the targets are existing cells, so the spellings above are what gets overwritten.
    targets = set(rng.sample(sorted(before.cells), min(len(before.cells), rng.randint(0, 3))))
    targets |= {(rng.randint(1, 18), rng.randint(1, len(COLS))) for _ in range(rng.randint(1, 3))}
    changes, want = [], dict(before.cells)
    for r, c in rng.sample(sorted(targets), len(targets)):
        change = {"sheet": "S", "cell": f"{COLS[c - 1]}{r}"}
        style = {k: v for k, v in before.cells.get((r, c), [{}])[0].items() if k == "s"}
        kind = rng.choice(["number", "text", "bool", "formula"])
        if kind == "number":
            change["value"], cell = 7, [style, [["v", {}, "7"]]]
        elif kind == "bool":
            change["value"], cell = True, [{**style, "t": "b"}, [["v", {}, "1"]]]
        elif kind == "text":
            change["value"] = "a<b & s=\"3\""
            cell = [{**style, "t": "inlineStr"}, [["is", {}, ""], ["t", {"xml:space": "preserve"}, change["value"]]]]
        else:
            change["formula"], cell = "=A1&\"x\"", [style, [["f", {}, "A1&\"x\""]]]
        want[(r, c)] = cell
        changes.append(change)
    edit(src, out, changes)
    after = _grid(out)
    assert after.cells == want
    old_rows = dict(before.rows)
    assert dict(after.rows) == {**old_rows, **{r: () for r, _ in targets if r not in old_rows}}
    assert [r for r, _ in after.rows] == sorted(r for r, _ in after.rows)
