"""SafeXL engine core: edit .xlsx/.xlsm workbooks in headless environments
by changing only the XML an edit needs, so Excel (or LibreOffice) can open them.

TECHNIQUE
---------
Direct XML injection / "zip surgery": every zip member of the source OOXML
package is copied BYTE-FOR-BYTE into the output, except the worksheet part(s)
actually being edited (and, incidentally, ``xl/workbook.xml``,
``[Content_Types].xml`` and ``xl/calcChain.xml`` -- see "What always changes"
below). Cell writes are surgical insert/replace operations against the text of
``<sheetData>``, not a parse/rebuild round trip.

This is why SafeXL preserves OOXML parts that a load/rebuild/save engine
(openpyxl, most Excel-editing MCP servers) cannot: charts, drawings, media,
pivot tables/caches, data validations, conditional formatting (including
extLst/x14 blocks), and VBA (``xl/vbaProject.bin``) are never touched, never
re-serialized, and are therefore byte-identical to the source. SafeXL NEVER
executes or rewrites VBA -- macro-enabled workbooks (.xlsm) are edited the
same way as .xlsx, with ``xl/vbaProject.bin`` copied byte-for-byte untouched.

This module is the generalization of a prototype that was validated on
real workbooks and then audited adversarially: 7/7 real-world OOXML fixtures
survived with every feature category preserved, all 7 outputs opened cleanly
in LibreOffice headless with the injected formula computing correctly, and a
from-scratch structural audit found zero CRITICAL findings. That audit's one
required fix -- stale ``<dimension ref>`` after injecting a cell beyond the
sheet's original range -- is implemented here (see ``_update_dimension``).

FORMULA CACHING CAVEAT (read this before relying on a formula result)
-----------------------------------------------------------------------
When a change writes a formula, SafeXL emits a bare ``<f>formula</f>`` element
with **no cached ``<v>``** -- it does not evaluate the formula itself (it has
no spreadsheet engine; doing so correctly, including cross-sheet references,
array formulas, and volatile functions, is out of scope for a zip-surgery
writer). Instead it sets ``<calcPr fullCalcOnLoad="1"/>`` on
``xl/workbook.xml``, which tells Excel/LibreOffice/any other calculating
application to recompute every formula the moment the file is opened.

Practical implication, confirmed in the adversarial verification: **a
downstream consumer that reads a SafeXL-edited file with a library (openpyxl,
pandas, etc.) and never opens it in a calculating application first will see
the formula cell's value as blank/None**, not the computed result. If a
caller needs the cached value immediately without a human or agent opening
the file first, it must shell out to a recalculating application itself (e.g.
``soffice --headless --convert-to xlsx``) as a post-write step -- SafeXL does
not do this automatically, to keep the core engine dependency-free and fast.

What always changes (and why byte-identity still mostly holds)
----------------------------------------------------------------
- The edited worksheet part(s) -- obviously; that is the edit.
- ``xl/workbook.xml`` -- only if ``fullCalcOnLoad="1"`` was not already set
  (if it was, the bytes read from the source are written back unchanged and
  the part comes out byte-identical automatically).
- ``[Content_Types].xml`` -- only if it declared an Override for
  ``xl/calcChain.xml`` that must now be stripped (same "no-op if not present"
  property as above).
- ``xl/_rels/workbook.xml.rels`` -- only if it has a Relationship to
  ``calcChain.xml``, which is removed along with the part (a relationship to a
  missing part is itself a repair trigger).
- ``xl/calcChain.xml`` -- always dropped if present. A calc chain that is
  stale after *any* edit (not just a formula edit -- e.g. editing a plain
  value that an untouched formula elsewhere depends on) is a documented
  repair trigger; dropping the whole part and relying on
  ``fullCalcOnLoad="1"`` to force a full rebuild is the safe route explicitly
  validated by an adversarial verification (WARNING-only,
  zero CRITICAL findings across 7/7 fixtures). This is a superset of "remove
  just the edited formula cells' calc-chain entries" and was chosen because
  it is simpler and already proven safe, at the cost of calcChain.xml never
  being byte-identical across any edit that touches at least one cell.

Every other part -- xl/charts/*, xl/drawings/*, xl/media/*, xl/pivotTables/*,
xl/pivotCache/*, xl/vbaProject.bin, dataValidations, conditionalFormatting,
extLst blocks, printerSettings, ctrlProps, custom XML, sharedStrings, styles,
theme, etc. -- is untouched and byte-identical to the source.

ROLLBACK PROMISE
-----------------
``edit()`` never writes directly to ``dst``. It writes to a private temp file,
proves with a real XML parser that only the requested cells differ from the
source (see "Post-write proof" below for the rule and the allowed side effects),
runs the structural validator (``safexl_mcp.validate.validate_workbook``)
against that temp file, and only moves it into place at ``dst`` if the
validator reports zero CRITICAL findings. On any failure -- a bad change
spec, an unresolvable sheet/cell, a write error, a failed proof, or a validator
CRITICAL finding -- ``dst`` is left completely untouched (never created, never
partially written) and a ``SafeXLError`` is raised describing exactly what
went wrong.
"""
from __future__ import annotations

import math
import operator
import os
import re
import shutil
import tempfile
import zipfile
from bisect import bisect_left
from pathlib import Path
from typing import Any, Iterator, Mapping, NamedTuple, Sequence
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as _xml_escape

from .refs import MAX_COL, MAX_ROW, translate_formula, xml_escape, xml_unescape
from .validate import validate_workbook

__all__ = ["edit", "SafeXLError", "Change"]

Change = Mapping[str, Any]

_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")
_DIMENSION_RE = re.compile(r"""<dimension\s+ref\s*=\s*["']([^"']*)["']\s*(?:/>|>\s*</dimension\s*>)""")


class SafeXLError(Exception):
    """Raised when a change set cannot be safely applied.

    Whenever this is raised by ``edit()``, ``dst`` has NOT been written or
    modified -- the source file and any pre-existing dst are exactly as they
    were before the call.
    """


# ---------------------------------------------------------------------------
# Decoy-proof text handling (S3)
# ---------------------------------------------------------------------------
#
# Every locator in this package finds cells, rows, <sheetData>, merges and
# tables by regex on raw XML text. A comment, CDATA section or processing
# instruction can contain text that looks like any of those. MECHANISM: every
# part is decoded through ``_dec``, which replaces each comment / CDATA / PI
# span with an opaque placeholder ``\x00<hex of the span's UTF-8 bytes>\x00``
# (NUL is illegal in XML, so it never occurs in a real part, and the
# placeholder holds no ``<``, ``>``, quote or letter a locator could match).
# Regex edits then run on the masked text, and ``_enc`` turns placeholders back
# into the original bytes, so spans outside an overwritten cell are preserved
# byte for byte. The placeholder carries its own content, so no state is shared.

_PROTECTED_SPAN_RE = re.compile(r"<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>", re.DOTALL)
_PLACEHOLDER_RE = re.compile("\x00([0-9a-f]*)\x00")


def _has_spans(xml: str) -> bool:
    """Cheap C-speed pre-check, so a part with no comment, CDATA or PI (the usual case) is one
    substring scan instead of a regex attempt at every '<'. The XML declaration is not a span."""
    start = xml.find("?>") + 2 if xml.startswith("<?xml") else 0
    return "<!--" in xml or "<![CDATA[" in xml or xml.find("<?", start) != -1


def mask_spans_same_length(xml: str) -> str:
    """Comments, CDATA and PIs overwritten with spaces, so offsets in the result are offsets in ``xml``."""
    if not _has_spans(xml):
        return xml
    return _PROTECTED_SPAN_RE.sub(lambda m: " " * len(m.group(0)), xml)


def protect_spans(xml: str) -> str:
    if not _has_spans(xml):
        return xml
    return _PROTECTED_SPAN_RE.sub(
        lambda m: "\x00" + m.group(0).encode("utf-8", "surrogateescape").hex() + "\x00", xml
    )


def restore_spans(xml: str) -> str:
    if "\x00" not in xml:
        return xml
    return _PLACEHOLDER_RE.sub(lambda m: bytes.fromhex(m.group(1)).decode("utf-8", "surrogateescape"), xml)


def _dec(data: bytes) -> str:
    """Decode a part and mask its comments, CDATA sections and PIs. Bytes that are not UTF-8 (a part
    declared as ISO-8859-1, say) are carried through ``_enc`` unchanged instead of being replaced."""
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        raise SafeXLError("the workbook stores its XML as UTF-16, which is not supported yet")
    return protect_spans(data.decode("utf-8", errors="surrogateescape"))


def _enc(text: str) -> bytes:
    """Inverse of ``_dec``: restore the masked spans and encode."""
    return restore_spans(text).encode("utf-8", errors="surrogateescape")


_PREFIXED_SHEET_RE = re.compile(r"<[A-Za-z_][\w.-]*:(?:worksheet|sheetData)\b")
_PLAIN_SHEETDATA_RE = re.compile(r"<sheetData\b")


def _refuse_prefixed_worksheet(sheet_xml: str, where: str = "") -> None:
    """The regex locators assume unprefixed elements. A worksheet written with a
    namespace prefix on every element (the .NET OpenXML SDK does this) would
    otherwise fail deep inside, or silently match nothing."""
    if _PREFIXED_SHEET_RE.search(sheet_xml) and not _PLAIN_SHEETDATA_RE.search(sheet_xml):
        raise SafeXLError(
            "worksheet uses a namespace prefix (written by the OpenXML SDK); not supported yet"
            + (f" [{where}]" if where else "")
        )


# ---------------------------------------------------------------------------
# Element scanner
# ---------------------------------------------------------------------------
#
# One way to find an element, used by every cell write. It accepts any legal
# spelling: attributes in any order, either quote, any whitespace, '>' or '/'
# inside a value, self-closing or not. It runs on text masked by ``_dec``, so
# comments, CDATA and PIs are already out of the way.

_ATTRS = r"""[^<>"']*(?:"[^"<]*"[^<>"']*|'[^'<]*'[^<>"']*)*"""
_ATTR_RE = re.compile(r"""([^\s=/"'<>]+)\s*=\s*("[^"]*"|'[^']*')""")
_OPEN_RE = {n: re.compile(rf"<{n}(?=[\s/>])({_ATTRS})>") for n in ("sheetData", "row", "c", "f")}
_SHEET_TAG_RE = re.compile(rf"<sheet(?=[\s/>])({_ATTRS})>")
_CLOSE_RE = {n: re.compile(rf"</{n}\s*>") for n in _OPEN_RE}


class _El(NamedTuple):
    """Where one element sits in the text. ``body`` == ``body_end`` == ``end`` when it is self-closing."""

    start: int
    body: int
    body_end: int
    end: int
    attrs: str  # raw text between the name and the closing '>', without a trailing '/'

    @property
    def self_closing(self) -> bool:
        return self.body == self.end


def _elements(xml: str, name: str, lo: int, hi: int) -> Iterator[_El]:
    """Every <name> element in ``xml[lo:hi]``, in document order (none of the scanned names nest)."""
    while m := _OPEN_RE[name].search(xml, lo, hi):
        if m.group(1).endswith("/"):
            el = _El(m.start(), m.end(), m.end(), m.end(), m.group(1)[:-1])
        else:
            close = _CLOSE_RE[name].search(xml, m.end(), hi)
            if not close:
                raise SafeXLError(f"the sheet XML is malformed: a <{name}> element is never closed")
            el = _El(m.start(), m.end(), close.start(), close.end(), m.group(1))
        yield el
        lo = el.end


def _attributes(raw: str) -> dict[str, str]:
    return {m.group(1): xml_unescape(m.group(2)[1:-1]) for m in _ATTR_RE.finditer(raw)}


def _element_text(masked: str) -> str:
    """Character data of an element body on masked text: CDATA is literal, comments and PIs are nothing."""

    def literal(m: "re.Match[str]") -> str:
        span = bytes.fromhex(m.group(1)).decode("utf-8", "surrogateescape")
        return _xml_escape(span[9:-3]) if span.startswith("<![CDATA[") else ""

    return xml_unescape(_PLACEHOLDER_RE.sub(literal, masked))


def _numbered_rows(xml: str, lo: int, hi: int) -> Iterator[tuple[int, _El]]:
    """(row number, element). A <row> without ``r`` is the one after its predecessor, as the format defines."""
    n = 0
    for el in _elements(xml, "row", lo, hi):
        r = _attributes(el.attrs).get("r")
        if r is not None and not r.isdigit():
            raise SafeXLError(f"the sheet XML is malformed: {r!r} is not a row number")
        n = n + 1 if r is None else int(r)
        yield n, el


def _numbered_cells(xml: str, row: _El) -> Iterator[tuple[int, _El]]:
    """(column number, element) for the cells of a row; a <c> without ``r`` follows its predecessor."""
    n = 0
    for el in _elements(xml, "c", row.body, row.body_end):
        r = _attributes(el.attrs).get("r")
        n = n + 1 if r is None else _col_to_num(_split_ref(r)[0])
        yield n, el


# ---------------------------------------------------------------------------
# Cell-reference helpers
# ---------------------------------------------------------------------------


def _split_ref(ref: str) -> tuple[str, int]:
    m = _CELL_REF_RE.match(ref.strip())
    if not m:
        raise SafeXLError(f"invalid cell reference: {ref!r}")
    return m.group(1).upper(), int(m.group(2))


def _col_to_num(col_letters: str) -> int:
    n = 0
    for ch in col_letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def _num_to_col(n: int) -> str:
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _col_sort_key(ref: str) -> int:
    letters, _ = _split_ref(ref)
    return _col_to_num(letters)


def _row_num(ref: str) -> int:
    _, row = _split_ref(ref)
    return row


def _normalize_ref(ref: str) -> str:
    letters, row = _split_ref(ref)
    return f"{letters}{row}"


def _normalize_formula(formula: str) -> str:
    """Strip a single leading '=' if present. The <f> element must never
    contain a leading '=' -- Excel prepends that only for display in the
    formula bar; storing it is what causes negokaz/excel-mcp-server's
    documented formula-corruption bug."""
    f = formula.strip()
    if f.startswith("="):
        f = f[1:]
    return f.strip()


# ---------------------------------------------------------------------------
# Change validation
# ---------------------------------------------------------------------------


def _is_finite(value: int | float) -> bool:
    try:
        return math.isfinite(value)
    except OverflowError:  # an int too large for a double
        return False


# What a formula can hold that hides brackets, quotes and operators from the checks below.
_STRING_RE = re.compile(r'"(?:[^"]|"")*"')
_QUOTED_NAME_RE = re.compile(r"'(?:[^']|'')*'")
_BINARY_OPS = "+-*/^&=<>"


def _bracket_end(formula: str, i: int) -> int | None:
    """Index just past the ``[...]`` that starts at ``i`` (structured reference or workbook index),
    None if it is never closed. Inside it, ' escapes the next character and quotes are plain text."""
    depth = 0
    while i < len(formula):
        ch = formula[i]
        if ch == "'":
            i += 1
        elif ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return None


def _formula_problem(formula: str) -> str | None:
    """Why ``formula`` cannot be parsed by any spreadsheet, or None. Only certain errors are reported
    (unbalanced brackets or quotes, an operator with nothing after it); everything else passes."""
    closers = {"(": ")", "{": "}"}
    expected: list[str] = []
    last = ""  # last significant character
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch in "\"'":
            m = (_STRING_RE if ch == '"' else _QUOTED_NAME_RE).match(formula, i)
            if not m:
                return "a text string is missing its closing \"" if ch == '"' else "a sheet name is missing its closing '"
            i, last = m.end(), ch
            continue
        if ch == "[":
            end = _bracket_end(formula, i)
            if end is None:
                return "a '[' is never closed"
            i, last = end, "]"
            continue
        if ch in ")},]" and last and last in _BINARY_OPS:
            return f"the operator {last!r} has nothing after it"
        if ch in closers:
            expected.append(closers[ch])
        elif ch in ")}]":
            if not expected or expected.pop() != ch:
                return f"unexpected {ch!r}"
        if not ch.isspace():
            last = ch
        i += 1
    if expected:
        return f"a {expected[-1]!r} is missing"
    if last and last in _BINARY_OPS:
        return f"the operator {last!r} has nothing after it"
    return None


def _validate_change(change: Change, index: int) -> tuple[str, str, Change]:
    if not isinstance(change, Mapping):
        raise SafeXLError(f"changes[{index}]: expected a dict/mapping, got {type(change).__name__}")
    sheet = change.get("sheet")
    cell = change.get("cell")
    if not sheet or not isinstance(sheet, str):
        raise SafeXLError(f"changes[{index}]: missing/invalid 'sheet'")
    if not cell or not isinstance(cell, str):
        raise SafeXLError(f"changes[{index}]: missing/invalid 'cell'")
    letters, row = _split_ref(cell)  # raises SafeXLError if malformed
    if _col_to_num(letters) > MAX_COL or not 1 <= row <= MAX_ROW:
        raise SafeXLError(f"changes[{index}] ({sheet}!{cell}): the cell is outside the sheet; cells run A1:XFD1048576")

    has_value = "value" in change
    has_formula = "formula" in change
    if has_value and has_formula:
        raise SafeXLError(f"changes[{index}] ({sheet}!{cell}): specify 'value' or 'formula', not both")
    if not has_value and not has_formula:
        raise SafeXLError(f"changes[{index}] ({sheet}!{cell}): must specify 'value' or 'formula'")

    if has_value:
        value = change["value"]
        if not isinstance(value, (bool, int, float, str)):
            raise SafeXLError(
                f"changes[{index}] ({sheet}!{cell}): unsupported value type "
                f"{type(value).__name__} (supported: bool, int, float, str)"
            )
        if isinstance(value, (int, float)) and not _is_finite(value):
            raise SafeXLError(
                f"changes[{index}] ({sheet}!{cell}): a cell cannot store {str(value)[:20]} as a number"
                " (to write the word itself, pass it as text; on the command line, --text)"
            )
    else:
        formula = change["formula"]
        if not isinstance(formula, str) or not _normalize_formula(formula):
            raise SafeXLError(f"changes[{index}] ({sheet}!{cell}): 'formula' must be a non-empty string")
        problem = _formula_problem(_normalize_formula(formula))
        if problem:
            raise SafeXLError(f"changes[{index}] ({sheet}!{cell}): the formula {formula!r} is broken: {problem}")

    return sheet, _normalize_ref(cell), change


def _group_changes(changes: Sequence[Change]) -> dict[str, dict[str, Change]]:
    """Validate and group changes by sheet -> {normalized cell ref: change}.
    A later change for the same (sheet, cell) overwrites an earlier one,
    same as assigning into a dict twice -- deterministic, last write wins."""
    grouped: dict[str, dict[str, Change]] = {}
    for i, change in enumerate(changes):
        sheet, ref, validated = _validate_change(change, i)
        grouped.setdefault(sheet, {})[ref] = validated
    return grouped


# ---------------------------------------------------------------------------
# Cell XML construction
# ---------------------------------------------------------------------------


def _make_cell_xml(ref: str, change: Change, style: str = "") -> str:
    s_attr = f' s="{style}"' if style else ""
    if "formula" in change:
        formula = _xml_escape(_normalize_formula(change["formula"]))
        return f'<c r="{ref}"{s_attr}><f>{formula}</f></c>'

    value = change["value"]
    if isinstance(value, bool):
        # Must be checked before (int, float): bool is an int subclass.
        return f'<c r="{ref}"{s_attr} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'
    escaped = _xml_escape(str(value))
    return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{escaped}</t></is></c>'


# ---------------------------------------------------------------------------
# Sheet resolution
# ---------------------------------------------------------------------------


_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _rel_prefix_alt(xml: str) -> str:
    """Regex alternation of every prefix bound to the relationships namespace
    anywhere in ``xml`` (openpyxl declares it on each <sheet>, others on the
    root, a few under a prefix other than ``r``). Falls back to ``r``."""
    prefixes = re.findall(rf'xmlns:([A-Za-z_][\w.-]*)="{re.escape(_REL_NS)}"', xml)
    return "|".join(re.escape(p) for p in dict.fromkeys(prefixes or ["r"]))


def _sheet_tags(wb_xml: str) -> Iterator[tuple["re.Match[str]", dict[str, str]]]:
    """(match, attributes) of every <sheet> in the workbook part; the attribute values are unescaped."""
    for m in _SHEET_TAG_RE.finditer(wb_xml):
        yield m, _attributes(m.group(1))


def _resolve_sheet_zip_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    wb_xml = _dec(zf.read("xl/workbook.xml"))
    rels_xml = _dec(zf.read("xl/_rels/workbook.xml.rels"))
    tag = next((m.group(0) for m, attrs in _sheet_tags(wb_xml) if attrs.get("name") == sheet_name), None)
    if tag is None:
        raise SafeXLError(f"sheet {sheet_name!r} not found in workbook")
    rid_m = re.search(rf'\b(?:{_rel_prefix_alt(wb_xml)}):id="([^"]+)"', tag)
    if not rid_m:
        raise SafeXLError(f"sheet {sheet_name!r}: no r:id attribute in xl/workbook.xml")
    rid = rid_m.group(1)
    rel_m = re.search(rf'<Relationship\b[^>]*\bId="{rid}"[^>]*/>', rels_xml)
    if not rel_m:
        raise SafeXLError(f"sheet {sheet_name!r}: no relationship for {rid} in workbook.xml.rels")
    target_m = re.search(r'Target="([^"]+)"', rel_m.group(0))
    target = target_m.group(1).lstrip("/")
    if not target.startswith("xl/"):
        target = "xl/" + target
    return target


# ---------------------------------------------------------------------------
# Row/cell injection (order-preserving)
# ---------------------------------------------------------------------------


def _normalize_self_closing(sheet_xml: str) -> str:
    """Rewrite a self-closing <sheetData/> and every self-closing <row/> as an open/close pair, for the
    structural edits, whose patterns look for the pair."""
    for name in ("sheetData", "row"):
        sheet_xml = _OPEN_RE[name].sub(
            lambda m, n=name: f"<{n}{m.group(1)[:-1]}></{n}>" if m.group(1).endswith("/") else m.group(0), sheet_xml
        )
    return sheet_xml


class _Block(NamedTuple):
    """A multi-cell array formula or data table; Excel only lets it be changed as a whole."""

    kind: str
    ref: str
    c1: int
    r1: int
    c2: int
    r2: int


def _block(t: str | None, ref: str | None) -> _Block | None:
    if t not in ("array", "dataTable") or not ref or ":" not in ref:
        return None
    (ca, ra), (cb, rb) = (_split_ref(p) for p in ref.replace("$", "").split(":", 1))
    na, nb = _col_to_num(ca), _col_to_num(cb)
    if (na, ra) == (nb, rb):
        return None
    return _Block("array formula" if t == "array" else "data table", ref, min(na, nb), min(ra, rb), max(na, nb), max(ra, rb))


def _target_index(refs) -> tuple[list[int], dict[int, list[int]]]:
    """The requested cells by row, both sorted, so a range can be looked up without visiting them all."""
    by_row: dict[int, list[int]] = {}
    for ref in refs:
        by_row.setdefault(_row_num(ref), []).append(_col_sort_key(ref))
    for cols in by_row.values():
        cols.sort()
    return sorted(by_row), by_row


def _refuse_block_write(sheet: str, block: _Block, index: tuple[list[int], dict[int, list[int]]]) -> None:
    rows, by_row = index
    for i in range(bisect_left(rows, block.r1), len(rows)):
        if rows[i] > block.r2:
            return
        cols = by_row[rows[i]]
        j = bisect_left(cols, block.c1)
        if j < len(cols) and cols[j] <= block.c2:
            raise SafeXLError(
                f"cannot write {sheet}!{_num_to_col(cols[j])}{rows[i]}: it is part of the {block.kind} that fills "
                f"{block.ref}, and part of one cannot be changed on its own"
            )


_FORMULA_PREFIX_RE = re.compile(
    r"(?:\[[^\[\]]*\])?(?![A-Za-z]{1,3}[0-9]+:)"  # A5:Data!B5 is a range that starts at A5, not a sheet span
    r"[^\W\d][\w.]*(?::[^\W\d][\w.]*)?!|'(?:[^']|'')+'!?"
)


# A defined name with a character that only names can hold, such as Is?A5: no part of it is a reference.
_ODD_NAME_RE = re.compile(r"(?=[\w.]*[?\\])(?:[^\W\d]|\\)[\w.?\\]*")


def _shift_shared_formula(formula: str, dr: int, dc: int) -> str | None:
    """The formula a shared-formula dependent stands for, ``dr`` rows and ``dc`` columns from the first
    cell; None when it cannot be worked out exactly (a reference would leave the sheet).

    ``translate_formula`` moves the references. It copies ``[1]Data!A5`` unshifted and can mistake
    words inside ``'Plan A2'!Rate`` or a name like ``Is?A5`` for a reference, so every sheet prefix and such
    name is first swapped for a plain stand-in name, and swapped back afterwards."""
    swapped: list[str] = []
    out: list[str] = []
    i = 0
    while i < len(formula):
        m = _STRING_RE.match(formula, i)
        if not m and (i == 0 or not (formula[i - 1].isalnum() or formula[i - 1] in "_.\\]#")):
            prefix = _FORMULA_PREFIX_RE.match(formula, i)
            m = prefix or _ODD_NAME_RE.match(formula, i)
            if m:
                out.append(f"_SafeXL{len(swapped)}_" + ("!" if prefix else ""))
                swapped.append(m.group(0))
                i = m.end()
                continue
        end = m.end() if m else (_bracket_end(formula, i) if formula[i] == "[" else i + 1)
        if end is None:
            return None
        out.append(formula[i:end])
        i = end
    plain = "".join(out)
    moved = translate_formula(plain, dr, dc)
    if moved.count("#REF!") != plain.count("#REF!"):
        return None
    return re.sub(r"_SafeXL(\d+)_!?", lambda m: swapped[int(m.group(1))], moved)


def _shared_refusal(sheet: str, ref: str, why: str) -> SafeXLError:
    return SafeXLError(f"cannot write {sheet}!{ref}: it holds the shared formula other cells are computed from, and {why}")


def _first_formula(xml: str, cell: _El) -> tuple[_El, dict[str, str]] | None:
    f = next(_elements(xml, "f", cell.body, cell.body_end), None)
    return None if f is None else (f, _attributes(f.attrs))


def _unshare_dependents(xml: str, lo: int, hi: int, masters: dict[str, str], updates: Mapping[str, Change]) -> list:
    """Splices that give every dependent of an overwritten shared formula its own explicit formula.
    ``masters`` is {shared index: ref of an overwritten cell that has a ``ref`` or a text}. The first cell of
    a group is the one with a ``ref``, or, when a writer left that out, the first with a text; a text
    elsewhere just repeats what that cell already means. Cached values and styles stay."""
    group: dict[str, list[tuple[int, int, _El, dict[str, str]]]] = {si: [] for si in masters}
    for row, row_el in _numbered_rows(xml, lo, hi):
        if "shared" not in xml[row_el.body : row_el.body_end]:
            continue
        for col, cell in _numbered_cells(xml, row_el):
            found = _first_formula(xml, cell)
            if found and found[1].get("t") == "shared" and found[1].get("si") in group:
                group[found[1]["si"]].append((row, col, *found))

    splices = []
    for si, master_ref in masters.items():
        sheet = updates[master_ref]["sheet"]
        letters, mrow = _split_ref(master_ref)
        mcol = _col_to_num(letters)
        texts = {(r, c): _element_text(xml[f.body : f.body_end]) for r, c, f, _ in group[si]}
        leaders = [(r, c) for r, c, _, attrs in group[si] if "ref" in attrs] or [k for k, text in texts.items() if text][:1]
        if (mrow, mcol) not in leaders:
            continue
        dependents = [x for x in group[si] if (x[0], x[1]) != (mrow, mcol)]
        for row, col, f, attrs in dependents:
            ref = f"{_num_to_col(col)}{row}"
            formula = _shift_shared_formula(texts[mrow, mcol], row - mrow, col - mcol)
            if "ref" in attrs or texts[row, col] not in ("", formula):
                raise _shared_refusal(sheet, master_ref, f"{ref} defines the same group again, so what they hold is ambiguous")
            if not formula:
                raise _shared_refusal(sheet, master_ref, f"the formula {ref} takes from it cannot be written out exactly")
            if ref not in updates:
                kept = "".join(f" {m.group(0)}" for m in _ATTR_RE.finditer(f.attrs) if m.group(1) not in ("t", "ref", "si"))
                splices.append((f.start, f.end, f"<f{kept}>{xml_escape(formula)}</f>"))
    return splices


def _inject_cells(sheet_xml: str, cell_updates: dict[str, Change]) -> tuple[str, bool]:
    """Update or insert every (ref -> change) into sheetData, keeping rows and cells in ascending
    order. Everything else is copied as it is, except the dependents of an overwritten shared
    formula (see ``_unshare_dependents``). Returns (new_sheet_xml, formula_touched) where
    formula_touched is True if any injected cell writes a formula OR overwrites a cell that used to
    contain one (both make an existing calcChain.xml potentially stale)."""
    _refuse_prefixed_worksheet(sheet_xml)
    grid = next(_elements(sheet_xml, "sheetData", 0, len(sheet_xml)), None)
    if grid is None:
        raise SafeXLError("the sheet has no cell grid (<sheetData>); chart and dialog sheets cannot be edited")

    if "array" in sheet_xml or "dataTable" in sheet_xml:
        index = _target_index(cell_updates)
        for m in _OPEN_RE["f"].finditer(sheet_xml, grid.body, grid.body_end):
            attrs = _attributes(m.group(1))
            block = _block(attrs.get("t"), attrs.get("ref"))
            if block:
                _refuse_block_write(next(iter(cell_updates.values()))["sheet"], block, index)

    formula_touched = any("formula" in change for change in cell_updates.values())
    by_row: dict[int, dict[int, str]] = {}
    for ref in sorted(cell_updates, key=_col_sort_key):
        by_row.setdefault(_row_num(ref), {})[_col_sort_key(ref)] = ref
    pending = sorted(by_row, reverse=True)  # the next row to write is last
    masters: dict[str, str] = {}
    splices: list[tuple[int, int, str]] = []  # (start, end, replacement), never overlapping

    def cell_xml(ref: str) -> str:
        return _make_cell_xml(ref, cell_updates[ref])

    def new_row(row: int) -> str:
        return f'<row r="{row}">{"".join(map(cell_xml, by_row[row].values()))}</row>'

    for row, el in _numbered_rows(sheet_xml, grid.body, grid.body_end):
        while pending and pending[-1] < row:
            splices.append((el.start, el.start, new_row(pending.pop())))
        if not pending:
            break
        if pending[-1] != row:
            continue
        todo = by_row[pending.pop()]
        if el.self_closing:
            splices.append((el.start, el.end, f"<row{el.attrs}>{''.join(map(cell_xml, todo.values()))}</row>"))
            continue
        for col, cell in _numbered_cells(sheet_xml, el):
            while todo and (c := next(iter(todo))) < col:
                splices.append((cell.start, cell.start, cell_xml(todo.pop(c))))
            if not todo:
                break
            if col not in todo:
                continue
            ref = todo.pop(col)
            style = _attributes(cell.attrs).get("s", "")
            splices.append((cell.start, cell.end, _make_cell_xml(ref, cell_updates[ref], style if style.isdigit() else "")))
            found = _first_formula(sheet_xml, cell)
            if found:
                formula_touched = True
                f, attrs = found
                if attrs.get("t") == "shared" and ("ref" in attrs or not f.self_closing):
                    masters[attrs.get("si", "")] = ref
        splices.extend((el.body_end, el.body_end, cell_xml(ref)) for ref in todo.values())

    tail = "".join(new_row(row) for row in reversed(pending))
    if grid.self_closing:
        splices.append((grid.start, grid.end, f"<sheetData{grid.attrs}>{tail}</sheetData>"))
    elif tail:
        splices.append((grid.body_end, grid.body_end, tail))
    if masters:
        splices += _unshare_dependents(sheet_xml, grid.body, grid.body_end, masters, cell_updates)

    out, pos = [], 0
    for start, end, text in sorted(splices, key=lambda x: x[0]):  # stable: same-place inserts keep their order
        out += [sheet_xml[pos:start], text]
        pos = end
    out.append(sheet_xml[pos:])
    return "".join(out), formula_touched


# ---------------------------------------------------------------------------
# Cell reader for the structural edits' read-back (real XML parser, streamed)
# ---------------------------------------------------------------------------
#
# Elements are released as each row closes, so memory is bounded by one row
# plus the checked cells.


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


_ROOT_OPEN_RE = re.compile(r"<worksheet\b[^>]*>")


def _cell_tuple(el, row_r):
    f_el = next((c for c in el if _local(c.tag) == "f"), None)
    v_el = next((c for c in el if _local(c.tag) == "v"), None)
    is_el = next((c for c in el if _local(c.tag) == "is"), None)
    inline = None
    if is_el is not None:
        inline = "".join(t.text or "" for t in is_el.iter() if _local(t.tag) == "t")
    return (row_r, el.get("r"), el.get("t"), None if f_el is None else (f_el.text or ""),
            None if v_el is None else (v_el.text or ""), inline, True)


def _iter_wanted_rows(zf: zipfile.ZipFile, part: str, wanted):
    """Cells of the rows for which ``wanted(row_number)`` is true. The rows are LOCATED with one C-speed
    regex pass over the part with comments/CDATA/PIs blanked (offsets preserved), then only those
    rows are cut out and handed to a real XML parser, so the cost is one scan plus a parse of the
    wanted rows, not of the whole sheet. Memory is the part text plus the wanted rows."""
    text = zf.read(part).decode("utf-8", errors="replace")
    masked = mask_spans_same_length(text)
    root = _ROOT_OPEN_RE.search(masked)
    if not root:
        raise SafeXLError(f"read-back failed on {part}: no <worksheet> root found")
    slices = [text[el.start : el.end] for n, el in _numbered_rows(masked, root.end(), len(masked)) if wanted(n)]
    if not slices:
        return
    doc = text[root.start():root.end()] + "".join(slices) + "</worksheet>"
    for row in ET.fromstring(doc):
        r = row.get("r")
        for c in row:
            if _local(c.tag) == "c":
                yield _cell_tuple(c, r)


def _iter_cells(zf: zipfile.ZipFile, part: str, wanted=None):
    """Yield ``(row_r, cell_r, t, formula, v, inline_text, in_sheetdata_row)`` for every
    <c> of a worksheet part (or only of rows where ``wanted(row)``), from a real XML parse."""
    if wanted is not None:
        yield from _iter_wanted_rows(zf, part, wanted)
        return
    row_r: str | None = None
    depth_row = False
    with zf.open(part) as fh:
        for event, el in ET.iterparse(fh, events=("start", "end")):
            name = _local(el.tag)
            if event == "start":
                if name == "row":
                    row_r, depth_row = el.get("r"), True
                continue
            if name == "c":
                yield _cell_tuple(el, row_r)[:6] + (depth_row,)
            elif name == "row":
                el.clear()
                row_r, depth_row = None, False


# ---------------------------------------------------------------------------
# Post-write proof: only the requested cells differ from the source
# ---------------------------------------------------------------------------
#
# RULE. For every sheet an edit writes to, source and output are both parsed in
# full by ElementTree and compared, row by row as they stream in, so neither is
# held in memory. Nothing here uses the scanner that located the
# cells, so a cell it missed, swallowed or duplicated shows up. The output is
# refused unless:
#   1. rows and cells are in strictly ascending order (so nothing is there twice),
#      inside A1:XFD1048576, and each cell sits in the row its reference names;
#   2. every requested cell holds exactly the requested value or formula, with the
#      style it had in the source (none if it did not exist);
#   3. every other cell is there with the same attributes (style, type, ...) and the
#      same content, no other cell was added, and every row keeps its attributes;
#   4. everything on the sheet outside <sheetData> is the same.
# ALLOWED SIDE EFFECTS, complete list:
#   a. header cells named by table auto-extension, checked like requested cells by
#      rule 2, and only where the source cell has no content and the caller did not
#      write that cell;
#   b. a new <row r="N"> with no other attributes, holding only requested cells;
#   c. dependents of an overwritten shared formula hold their own formula instead of
#      a pointer to it: that exact formula, and the same cached value and style;
#   d. <dimension ref> widened to take in the requested cells.
# Outside the edited sheets, ``_prove_other_parts_unchanged`` lists the parts that
# may differ and requires all others to be the same bytes.


_CONTENT = operator.attrgetter("tag", "attrib", "text", "tail")


def _same(a: ET.Element, b: ET.Element) -> bool:
    """Same element, content and order all the way down (no recursion, so any depth is fine)."""
    els_a, els_b = list(a.iter()), list(b.iter())
    return list(map(_CONTENT, els_a)) == list(map(_CONTENT, els_b)) and list(map(len, els_a)) == list(map(len, els_b))


class _SheetStream:
    """One sheet, parsed as it is read. ``rows`` yields the children of <sheetData> and drops each one
    after use; when it is exhausted ``root`` holds everything else, with <sheetData> left empty."""

    def __init__(self, zf: zipfile.ZipFile, part: str):
        self.zf, self.part = zf, part
        self.root: ET.Element | None = None
        self.grid: ET.Element | None = None

    def rows(self) -> Iterator[ET.Element]:
        # The document is built inside an element of ours, which makes its root reachable while it is
        # being read, without an event for every element.
        builder = ET.TreeBuilder()
        holder = builder.start("holder", {})
        parser = ET.XMLParser(target=builder)
        with self.zf.open(self.part) as fh:
            while chunk := fh.read(1 << 18):
                parser.feed(chunk)
                if self.root is None and len(holder):
                    self.root = holder[0]
                if self.grid is None and self.root is not None:
                    self.grid = self.root.find(self.ns + "sheetData")
                if self.grid is not None and len(self.grid) > 1:
                    complete = self.grid[:-1]  # the last one may still be open
                    del self.grid[:-1]
                    yield from complete
        parser.close()
        if self.grid is not None:
            complete = self.grid[:]
            del self.grid[:]
            yield from complete

    @property
    def ns(self) -> str:
        return self.root.tag[: -len(_local(self.root.tag))]  # type: ignore[union-attr]


def _sheet_rows(elements, sheet: str) -> Iterator[tuple[int, ET.Element]]:
    """(row number, element), refusing anything that is not a row in ascending order."""
    last = 0
    for el in elements:
        if _local(el.tag) != "row":
            raise SafeXLError(f"read-back failed at {sheet}: unexpected <{_local(el.tag)}> between the rows")
        r = el.get("r")
        n = last + 1 if r is None else int(r)
        if not last < n <= MAX_ROW:
            raise SafeXLError(f"read-back failed at {sheet}!{n}:{n}: row {n} follows row {last}, so the rows are not in order")
        yield n, el
        last = n


_DIGITS = "0123456789"


def _row_cells(row: ET.Element, n: int, ns: str, sheet: str) -> dict[int, ET.Element]:
    cells: dict[int, ET.Element] = {}
    last, tag, number = 0, ns + "c", str(n)
    for el in row:
        if el.tag != tag:
            continue
        ref = el.get("r")
        if ref is None:
            col = last + 1
        else:
            letters = ref.rstrip(_DIGITS)
            col = _col_to_num(letters.upper())
            if ref[len(letters):] != number:
                raise SafeXLError(f"read-back failed at {sheet}!{ref}: the cell sits in row {n}")
        if not last < col <= MAX_COL:
            raise SafeXLError(
                f"read-back failed at {sheet}!{_num_to_col(col)}{n}: the cells of row {n} are not in order, or one is there twice"
            )
        cells[col] = el
        last = col
    return cells


def _target_problem(el: ET.Element, before: ET.Element | None, change: Change, ns: str) -> str | None:
    """None when the output cell is exactly what ``change`` asked for, else a reason."""
    style = None if before is None else before.get("s")
    if el.get("s") != style:
        return f"its style is {el.get('s')!r}, it was {style!r}"
    if not set(el.keys()) <= {"r", "s", "t"}:
        return f"it has unexpected attributes {sorted(el.keys())}"
    t, content = el.get("t"), [(c.tag[len(ns):], c.attrib, c.text or "") for c in el]
    if "formula" in change:
        want = (None, [("f", {}, _normalize_formula(change["formula"]))])
    elif isinstance(change["value"], bool):
        want = ("b", [("v", {}, "1" if change["value"] else "0")])
    elif isinstance(change["value"], (int, float)):
        want = (None, [("v", {}, str(change["value"]))])
    else:
        want = ("inlineStr", [("is", {}, "")])
        texts = [(c.tag[len(ns):], c.text or "") for i in el for c in i]
        if (t, content) == want and texts != [("t", change["value"])]:
            return f"text reads back as {texts!r}, expected {change['value']!r}"
    return None if (t, content) == want else f"it reads back as type {t!r}, content {content!r}, expected {want!r}"


def _has_ordered_cells(row: ET.Element, n: int, ns: str, seen: set) -> bool:
    """Quick form of ``_row_cells`` for a row spelled the usual way; False means "look closely". ``seen``
    remembers the column patterns already found to be in order."""
    refs = [c.get("r") for c in row]
    number = str(n)
    if None in refs or any(not ref.endswith(number) for ref in refs):
        return False
    letters = tuple([ref[: -len(number)] for ref in refs])
    if letters not in seen:
        if any(c.tag != ns + "c" for c in row) or not all(x.isascii() and x.isalpha() for x in letters):
            return False
        cols = [_col_to_num(x.upper()) for x in letters]
        if cols != sorted(set(cols)) or (cols and cols[-1] > MAX_COL):
            return False
        if len(seen) < 10_000:
            seen.add(letters)
    return True


class _SharedGroups:
    """What the source says about shared formulas, gathered while it streams by, so that dependents can be
    judged once their first cell is known (it need not come first)."""

    def __init__(self, targets):
        self.targets = targets
        self.leaders: dict[str, list[tuple[int, int, str]]] = {}  # si -> cells with a ref
        self.texts: dict[str, tuple[int, int, str]] = {}  # si -> the first cell with a text
        self.pointers: dict[str, tuple[int, int]] = {}  # si -> a cell that still points to the group
        self.expanded: list[tuple[str, int, int, str]] = []  # (si, row, col, its formula in the output)

    def note(self, n: int, col: int, f: ET.Element) -> None:
        si = f.get("si", "")
        if f.get("ref"):
            self.leaders.setdefault(si, []).append((n, col, f.text or ""))
        if f.text:
            self.texts.setdefault(si, (n, col, f.text))
        if (n, col) not in self.targets:
            self.pointers.setdefault(si, (n, col))

    def problem(self) -> tuple[int, int, str] | None:
        """(row, col, reason) of the first dependent whose formula was lost or altered."""
        lost = {}
        for si in self.leaders.keys() | self.texts.keys():
            for n, col, text in self.leaders.get(si) or [self.texts[si]]:
                if (n, col) in self.targets:
                    lost[si] = (n, col, text)
        for si, n, col, got in self.expanded:
            if si not in lost:
                return n, col, "this cell was not part of the edit and changed"
            mrow, mcol, text = lost[si]
            if got != _shift_shared_formula(text, n - mrow, col - mcol):
                return n, col, "the formula it shared with the overwritten cell was not written out exactly"
        for si in lost.keys() & self.pointers.keys():
            return *self.pointers[si], "it shares the formula of a cell this edit overwrites and lost it"
        return None


def _is_unshared(before: ET.Element, after: ET.Element, ns: str) -> bool:
    """True when ``after`` is ``before`` with its shared-formula pointer replaced by a formula of its own."""
    f, own = before.find(ns + "f"), after.find(ns + "f")
    if f is None or own is None or f.get("t") != "shared" or not own.text or own.get("t") is not None:
        return False
    for name in ("t", "ref", "si"):
        f.attrib.pop(name, None)
    f.text = own.text
    return _same(before, after)


def _prove_only_targets_changed(
    zs: zipfile.ZipFile,
    zo: zipfile.ZipFile,
    part: str,
    sheet: str,
    requested: Mapping[str, Change],
    named: Mapping[str, Change],
) -> None:
    """Raise SafeXLError naming the first cell that breaks the rule above. ``requested`` is what the caller
    asked for ({ref: change}); ``named`` the header cells table auto-extension wants to fill in."""

    def fail(where: str, why: str) -> SafeXLError:
        return SafeXLError(f"read-back failed at {sheet}{where}: {why}. No output was written")

    for ref in named:
        if ref in requested:
            raise fail(f"!{ref}", "a table header was about to replace what was requested for this cell")
    expected = {**requested, **named}
    index = _target_index(expected)
    targets: dict[int, dict[int, str]] = {}
    for ref in expected:
        targets.setdefault(_row_num(ref), {})[_col_sort_key(ref)] = ref
    groups = _SharedGroups({(n, col) for n, cols in targets.items() for col in cols})
    before, after = _SheetStream(zs, part), _SheetStream(zo, part)
    seen: set = set()

    def compare_row(n: int, row_b: ET.Element | None, row_a: ET.Element | None) -> None:
        ns, wanted = before.ns, targets.pop(n, {})
        if row_b is not None:
            for f in row_b.iter(ns + "f"):
                block = _block(f.get("t"), f.get("ref"))
                if block:
                    _refuse_block_write(sheet, block, index)
        same = not wanted and row_b is not None and row_a is not None and _same(row_b, row_a)
        shares = row_b is not None and any(f.get("t") == "shared" for f in row_b.iter(ns + "f"))
        if same and not shares and _has_ordered_cells(row_a, n, ns, seen):
            return
        cells_a = {} if row_a is None else _row_cells(row_a, n, ns, sheet)
        cells_b = {} if row_b is None else _row_cells(row_b, n, ns, sheet)
        for col in sorted(cells_b.keys() | cells_a.keys() | wanted.keys()):
            where = f"!{_num_to_col(col)}{n}"
            b, a = cells_b.get(col), cells_a.get(col)
            f = b.find(ns + "f") if shares and b is not None else None
            shared = f is not None and f.get("t") == "shared"
            if shared and (col in wanted or same):
                groups.note(n, col, f)
            if same:
                continue
            if col in wanted:  # 2.
                ref = wanted[col]
                if ref in named and b is not None and len(b):
                    raise fail(where, "a table header was about to be written here, but the cell was not empty")
                if a is None:
                    raise fail(where, "the cell is not present in the written sheet")
                problem = _target_problem(a, b, expected[ref], ns)
                if problem:
                    raise fail(where, problem)
            elif a is None:  # 3.
                raise fail(where, "this cell was not part of the edit and is gone from the output")
            elif b is None:
                raise fail(where, "this cell is new in the output but was not requested")
            elif _same(b, a):
                if shared:
                    groups.note(n, col, f)
            else:
                si = f.get("si", "") if shared else ""
                if shared and f.text:
                    groups.texts.setdefault(si, (n, col, f.text))
                if not shared or f.get("ref") or not _is_unshared(b, a, ns):
                    raise fail(where, "this cell was not part of the edit and changed")
                groups.expanded.append((si, n, col, a.find(ns + "f").text))
        if same:
            return
        where = f"!{next((_num_to_col(c) for c in cells_b or wanted), 'A')}{n}"
        if row_a is None:
            raise fail(where, f"row {n} is gone from the output")
        if (row_a.tag, row_a.attrib) != ((ns + "row", {"r": str(n)}) if row_b is None else (row_b.tag, row_b.attrib)):
            raise fail(where, f"the settings of row {n} changed")
        others_b, others_a = ([el for el in row or () if el.tag != ns + "c"] for row in (list(row_b or ()), list(row_a)))
        if len(others_b) != len(others_a) or not all(map(_same, others_b, others_a)):
            raise fail(where, f"something in row {n} other than its cells changed")

    try:
        rows_b = _sheet_rows(before.rows(), sheet)
        rows_a = _sheet_rows(after.rows(), sheet)
        b, a = next(rows_b, None), next(rows_a, None)
        while b or a:
            n = min(x[0] for x in (b, a) if x)
            row_b, row_a = b[1] if b and b[0] == n else None, a[1] if a and a[0] == n else None
            compare_row(n, row_b, row_a)
            if row_b is not None:
                b = next(rows_b, None)
            if row_a is not None:
                a = next(rows_a, None)
    except ET.ParseError as exc:
        raise fail("", f"the sheet is not parseable ({exc})") from exc
    for cols in targets.values():
        raise fail(f"!{next(iter(cols.values()))}", "the cell is not present in the written sheet")
    problem = groups.problem()
    if problem:
        raise fail(f"!{_num_to_col(problem[1])}{problem[0]}", problem[2])

    # 4. outside the cells (both <sheetData> are empty by now)
    root_b, root_a = before.root, after.root
    if before.grid is None or after.grid is None:
        raise fail("", "the sheet has no <sheetData>")
    for el in root_b:
        if el.tag == before.ns + "dimension":
            el.set("ref", _widened_ref(el.get("ref", ""), expected))
    if (
        (root_b.tag, root_b.attrib, before.grid.attrib) != (root_a.tag, root_a.attrib, after.grid.attrib)
        or [el.tag for el in root_b] != [el.tag for el in root_a]
        or not all(_same(x, y) for x, y in zip(root_b, root_a) if x is not before.grid)
    ):
        raise fail("", "something outside the cells changed")


def _prove_other_parts_unchanged(zs: zipfile.ZipFile, zo: zipfile.ZipFile, edited: set[str]) -> None:
    """Every part outside ``edited`` (the sheets written to and the table parts grown by auto-extension)
    is the same bytes, by the checksums the two archives already hold. The workbook part, its
    relationships and the content types may differ (recalculation flag, calc chain removal), and the
    calc chain is dropped."""
    may_differ = edited | {"xl/workbook.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"}
    before = {i.filename: (i.CRC, i.file_size) for i in zs.infolist() if i.filename != "xl/calcChain.xml"}
    after = {i.filename: (i.CRC, i.file_size) for i in zo.infolist()}
    for name in sorted(before.keys() | after.keys()):
        if (name in before) != (name in after) or (name not in may_differ and before[name] != after[name]):
            raise SafeXLError(f"read-back failed: part {name!r} was not part of the edit and changed. No output was written")


# ---------------------------------------------------------------------------
# <dimension> update (a fix required by the adversarial verification)
# ---------------------------------------------------------------------------


def _widened_ref(existing_ref: str, touched_refs) -> str:
    """The union of a <dimension> range and the touched cells; an unreadable range is returned as it is."""
    parts = existing_ref.split(":")
    try:
        if len(parts) > 2:
            raise SafeXLError("unparseable")
        corners = [_split_ref(p) for p in parts]
    except SafeXLError:
        # Existing dimension isn't parseable -- don't guess, leave as-is.
        return existing_ref
    corners += [_split_ref(ref) for ref in touched_refs]
    cols, rows = [_col_to_num(letters) for letters, _ in corners], [row for _, row in corners]
    first, last = f"{_num_to_col(min(cols))}{min(rows)}", f"{_num_to_col(max(cols))}{max(rows)}"
    return first if first == last else f"{first}:{last}"


def _update_dimension(sheet_xml: str, touched_refs: Sequence[str]) -> str:
    """Recompute <dimension ref="..."> as the union of the sheet's existing
    declared dimension and every cell ref touched by this edit. Cheap,
    surgical fix for the stale-dimension defect confirmed in 7/7 outputs by
    the adversarial verification. Excel/LibreOffice compute the real used
    range from <sheetData> regardless (dimension is a non-authoritative hint),
    so this is a best-effort widen, not a full sheetData rescan."""
    m = _DIMENSION_RE.search(sheet_xml)
    if not m:
        return sheet_xml  # no <dimension> element present -- nothing to widen
    new_ref = _widened_ref(m.group(1), touched_refs)
    if new_ref == m.group(1):
        return sheet_xml  # no-op -- keeps the part byte-identical if nothing grew
    return sheet_xml[: m.start()] + f'<dimension ref="{new_ref}"/>' + sheet_xml[m.end():]


# ---------------------------------------------------------------------------
# calcChain.xml / workbook.xml / Content_Types plumbing
# ---------------------------------------------------------------------------


def _force_full_calc_on_load(workbook_xml_text: str) -> str:
    if "fullCalcOnLoad" in workbook_xml_text:
        return workbook_xml_text
    if "<calcPr " in workbook_xml_text:
        return re.sub(r"<calcPr ", '<calcPr fullCalcOnLoad="1" ', workbook_xml_text, count=1)
    if "<calcPr/>" in workbook_xml_text:
        return workbook_xml_text.replace("<calcPr/>", '<calcPr fullCalcOnLoad="1"/>')
    return workbook_xml_text.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')


def _strip_calc_chain_override(content_types_text: str) -> str:
    return re.sub(
        r'<Override[^>]*PartName="/xl/calcChain\.xml"[^>]*/>\s*',
        "",
        content_types_text,
    )


def _strip_calc_chain_relationship(workbook_rels_text: str) -> str:
    """Drop workbook.xml.rels' Relationship to calcChain.xml. Dropping the part
    but keeping this relationship leaves a dangling reference, which is an
    Excel repair trigger (caught on a recorded benchmark run, 2026-09-26)."""
    return re.sub(
        r'<Relationship\b[^>]*Target="(?:/xl/)?calcChain\.xml"[^>]*/>\s*',
        "",
        workbook_rels_text,
    )


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------


def edit(
    src: str | Path,
    dst: str | Path,
    changes: Sequence[Change],
    *,
    extend_tables: bool = False,
) -> None:
    """Apply ``changes`` to the workbook at ``src`` and write the result to
    ``dst``, preserving every untouched OOXML part byte-for-byte.

    Parameters
    ----------
    src : path to the source .xlsx/.xlsm to read (never modified).
    dst : path to write the edited workbook to. Only written on success --
        see the module docstring's "ROLLBACK PROMISE". May equal ``src``
        (edit-in-place) since the write goes through a temp file first.
    changes : a sequence of dicts, each either
        ``{"sheet": str, "cell": "A1", "value": <bool|int|float|str>}`` or
        ``{"sheet": str, "cell": "A1", "formula": "A1*2"}`` (leading "=" on
        the formula is accepted and stripped; it is never stored inside the
        written ``<f>`` element -- see ``_normalize_formula``). A later
        change for the same (sheet, cell) overwrites an earlier one.
    extend_tables : opt-in. When True, a written cell directly adjacent to an
        Excel table (the next column within its row span, or the next row
        within its column span) grows that table to include it, in the same
        write, if that column or row had no content before, the way Excel does when you type next to a table. A new column
        is named from its header cell; an empty header cell gets Excel's
        ``Column{n}`` name, written into the cell too. When that cell holds or gets
        anything but plain text the table is left alone. ``structural.plan_table_extensions``
        previews this without writing.
        Default False leaves every table part byte-identical.

    Raises
    ------
    SafeXLError on any invalid change, unresolvable sheet/cell, a write into
    part of a multi-cell array formula or data table, a failed post-write proof
    that only the requested cells changed, or a post-write structural
    validation failure. ``dst`` is left untouched in every failure case.
    """
    src = Path(src)
    dst = Path(dst)
    if not src.is_file():
        raise SafeXLError(f"source file not found: {src}")
    if not changes:
        raise SafeXLError("changes must be a non-empty sequence")

    grouped = _group_changes(changes)  # validates everything up front

    with zipfile.ZipFile(src, "r") as zs:
        sheet_targets: dict[str, str] = {}
        for sheet_name in grouped:
            sheet_targets[sheet_name] = _resolve_sheet_zip_path(zs, sheet_name)

    target_to_sheet = {v: k for k, v in sheet_targets.items()}

    requested = {sheet_name: dict(cells) for sheet_name, cells in grouped.items()}
    named: dict[str, dict[str, Change]] = {sheet_name: {} for sheet_name in grouped}
    table_patches: dict[str, str] = {}
    if extend_tables:
        from .structural import _plan_table_extensions  # lazy: structural imports this module

        for plan in _plan_table_extensions(src, grouped, sheet_targets):
            table_patches[plan["part"]] = plan["xml"]
            for col in plan["new_columns"]:
                if col["auto_named"] and col["header_cell"]:
                    # Excel writes the generated name into the header cell too.
                    named[plan["grouped_sheet"]][col["header_cell"]] = {
                        "sheet": plan["grouped_sheet"],
                        "cell": col["header_cell"],
                        "value": col["name"],
                    }

        for sheet_name, cells in named.items():
            grouped[sheet_name].update(cells)

    tmp_dir = dst.parent if dst.parent.exists() else Path(tempfile.gettempdir())
    tmp_fd, tmp_path_str = tempfile.mkstemp(suffix=dst.suffix or ".xlsx", dir=tmp_dir)
    os.close(tmp_fd)
    tmp_path = Path(tmp_path_str)

    try:
        with zipfile.ZipFile(src, "r") as zs, zipfile.ZipFile(
            tmp_path, "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zs.infolist():
                if item.filename == "xl/calcChain.xml":
                    continue  # dropped unconditionally; see module docstring

                data = zs.read(item.filename)

                if item.filename in target_to_sheet:
                    text = _dec(data)
                    cell_updates = grouped[target_to_sheet[item.filename]]
                    text, _formula_touched = _inject_cells(text, cell_updates)
                    text = _update_dimension(text, list(cell_updates.keys()))
                    data = _enc(text)

                elif item.filename in table_patches:
                    data = _enc(table_patches[item.filename])

                elif item.filename == "xl/workbook.xml":
                    text = _dec(data)
                    text = _force_full_calc_on_load(text)
                    data = _enc(text)

                elif item.filename == "[Content_Types].xml":
                    text = _dec(data)
                    text = _strip_calc_chain_override(text)
                    data = _enc(text)

                elif item.filename == "xl/_rels/workbook.xml.rels":
                    text = _dec(data)
                    stripped = _strip_calc_chain_relationship(text)
                    if stripped != text:  # untouched (byte-identical) when there's no calc chain
                        data = _enc(stripped)

                zout.writestr(item, data)

        with zipfile.ZipFile(src, "r") as zs, zipfile.ZipFile(tmp_path, "r") as zchk:
            for sheet_name, part in sheet_targets.items():
                _prove_only_targets_changed(zs, zchk, part, sheet_name, requested[sheet_name], named[sheet_name])
            _prove_other_parts_unchanged(zs, zchk, set(target_to_sheet) | set(table_patches))

        report = validate_workbook(tmp_path)
        if report.critical_count:
            details = "; ".join(report.critical_details())
            raise SafeXLError(
                f"edit produced an invalid workbook, dst NOT written "
                f"({report.critical_count} critical structural finding(s)): {details}"
            )

        shutil.move(str(tmp_path), str(dst))
    except SafeXLError:
        raise
    except Exception as exc:  # noqa: BLE001 - re-raise everything as SafeXLError
        raise SafeXLError(f"failed to write edited workbook: {exc}") from exc
    finally:
        tmp_path.unlink(missing_ok=True)
